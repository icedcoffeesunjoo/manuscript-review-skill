# -*- coding: utf-8 -*-
"""원고 docx를 리뷰어가 읽을 텍스트로 뽑는다(읽기 전용).

사용: python extract_docx.py <원고.docx> <출력.txt>
필요: python-docx  (pip install python-docx)

남기는 표시
  ⟦빨강:…⟧        빨간 글씨
  ⟦형광:…⟧        형광펜
  ⟦빨강+형광:…⟧   둘 다
  ⟦삽입:…⟧        변경 추적으로 삽입된 글(삭제된 글은 뽑지 않는다)
  <<표>> … <<표 끝>>   표. 행마다 ' | '로 잇는다. 가로로 병합된 칸은 첫 칸에만
                  글을 적고 나머지는 〃로 적는다.
  <<문서 구성>>    맨 끝에 그림 수, 본문에 쓰이지 않은 그림 파일, 머리글·바닥글,
                  문서 속성(작성자) 유무를 적는다.
  <<각주>>, <<미주>>, <<메모>>   문서 끝에 붙인다.
  ⟦기호⟧          기호 삽입으로 넣은 글자(글꼴에 따라 무엇인지 알 수 없음)

서식이 같은 이웃 글자만 하나로 합친다. 서식이 다른 글자를 합치면 형광 메모가
빨간 본문처럼 보여 리뷰어가 잘못 지적한다.

글상자의 글은 그 글상자가 걸린 문단 자리에 이어 붙는다. Word 수식의 글자는
그대로 이어 붙는다(위첨자·분수 모양은 사라진다).

뽑지 않는 것: 머리글·바닥글, 그림 속 글자, 빨강 말고 다른 색 글씨, 음영으로
칠한 강조.
"""
import io
import re
import sys
import zipfile

try:
    import docx
    from docx.table import Table
except ImportError:
    sys.exit("python-docx가 없습니다. 먼저 설치하세요: pip install python-docx")

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
RED = {"FF0000", "C00000", "EE0000", "E60000", "FF0101", "D00000"}


def run_mark(r):
    """w:r 요소의 표시 종류를 '+'로 이어 돌려준다."""
    marks = []
    for anc in r.iterancestors():
        if anc.tag == W + "ins":
            marks.append("삽입")
            break
        if anc.tag == W + "p":
            break
    rpr = r.find(W + "rPr")
    if rpr is not None:
        color = rpr.find(W + "color")
        if color is not None and (color.get(W + "val") or "").upper() in RED:
            marks.append("빨강")
        hl = rpr.find(W + "highlight")
        if hl is not None and hl.get(W + "val") not in (None, "none"):
            marks.append("형광")
    return "+".join(marks)


def run_text(r):
    out = []
    for ch in r:
        if ch.tag == W + "t":
            out.append(ch.text or "")
        elif ch.tag == W + "tab":
            out.append("\t")
        elif ch.tag in (W + "br", W + "cr"):
            out.append(" ")
        elif ch.tag == W + "noBreakHyphen":
            out.append("-")
        elif ch.tag == W + "sym":
            out.append("⟦기호⟧")
    return "".join(out)


def skip_run(r):
    """삭제된 글, 옮겨 간 원래 자리, 글상자의 대체 표현(중복)은 건너뛴다."""
    for a in r.iterancestors():
        if a.tag in (W + "del", W + "moveFrom", MC + "Fallback"):
            return True
    return False


def para_text(p):
    """문단(w:p)의 글자를 표시와 함께 돌려준다. 삭제된 글(w:del)은 뺀다."""
    out, cur, buf = [], None, ""

    def flush():
        if buf:
            out.append("⟦%s:%s⟧" % (cur, buf) if cur else buf)

    for r in p.iter(W + "r", M + "r"):
        if skip_run(r):
            continue
        if r.tag == M + "r":
            text = "".join(t.text or "" for t in r.iter(M + "t"))
        else:
            text = run_text(r)
        if not text:
            continue
        mark = run_mark(r) if text.strip() else cur
        if mark != cur:
            flush()
            cur, buf = mark, ""
        buf += text
    flush()
    return "".join(out)


def cell_text(tc):
    parts = [para_text(p) for p in tc.iter(W + "p")]
    return " / ".join(t for t in parts if t.strip())


def extra_parts(src):
    """각주, 미주, 메모는 본문 밖 XML에 있다."""
    from lxml import etree

    lines = []
    with zipfile.ZipFile(src) as z:
        for name, unit, label in (
            ("word/footnotes.xml", "footnote", "각주"),
            ("word/endnotes.xml", "endnote", "미주"),
            ("word/comments.xml", "comment", "메모"),
        ):
            if name not in z.namelist():
                continue
            root = etree.fromstring(z.read(name))
            for node in root.iter(W + unit):
                if node.get(W + "type") in ("separator", "continuationSeparator"):
                    continue
                text = " ".join(
                    t for t in (para_text(p) for p in node.iter(W + "p")) if t.strip()
                )
                if text.strip():
                    lines.append("<<%s>> %s" % (label, text.strip()))
    return lines


def structure_note(src, doc):
    """그림이 없는 것과 못 뽑은 것을 구분할 수 있게 문서 구성을 요약한다."""
    import re as _re

    with zipfile.ZipFile(src) as z:
        names = z.namelist()
        body = z.read("word/document.xml").decode("utf-8", "replace")
        media = [n for n in names if n.startswith("word/media/")]
        used = set(_re.findall(r'r:(?:embed|id|link)="(rId\d+)"', body))
        rels = ""
        if "word/_rels/document.xml.rels" in names:
            rels = z.read("word/_rels/document.xml.rels").decode("utf-8", "replace")
        placed = set()
        for rid, target in _re.findall(
            r'Id="(rId\d+)"[^>]*Target="(media/[^"]+)"', rels
        ) + [(b, a) for a, b in _re.findall(
            r'Target="(media/[^"]+)"[^>]*Id="(rId\d+)"', rels
        )]:
            if rid in used:
                placed.add("word/" + target)
        unused = [m for m in media if m not in placed]
        hf_text = ""
        for n in names:
            if _re.match(r"word/(header|footer)\d*\.xml$", n):
                xml = z.read(n).decode("utf-8", "replace")
                hf_text += "".join(_re.findall(r"<w:t[^>]*>([^<]*)</w:t>", xml))
    drawings = len(_re.findall(r"<w:drawing[ >]|<w:pict[ >]", body))
    cp = doc.core_properties
    who = [x for x in (cp.author, cp.last_modified_by) if x]
    parts = [
        "본문에 놓인 그림·도형 %d개" % drawings,
        "그림 파일 %d개" % len(media),
    ]
    if unused:
        parts.append("본문에 쓰이지 않고 파일 안에 남은 그림 %d개" % len(unused))
    parts.append("머리글·바닥글 글자 %s" % ("있음" if hf_text.strip() else "없음"))
    parts.append("문서 속성의 작성자 정보 %s" % ("있음" if who else "없음"))
    return "<<문서 구성>> " + ", ".join(parts)


def main(src, dst):
    try:
        doc = docx.Document(src)
    except Exception as err:  # 없는 파일, .doc, 깨진 파일
        sys.exit(
            "파일을 열 수 없습니다: %s\n.docx 파일인지 확인하세요. "
            ".doc나 .hwp는 Word나 한글에서 .docx로 저장한 뒤 쓰세요.\n(%s)"
            % (src, type(err).__name__)
        )

    def blocks(parent):
        """본문 블록을 순서대로. 콘텐츠 컨트롤(w:sdt) 안도 들어간다.
        Word의 참고문헌·목차, 문헌 관리 프로그램의 목록이 이 안에 있다."""
        for child in parent.iterchildren():
            if child.tag in (W + "p", W + "tbl"):
                yield child
            elif child.tag == W + "sdt":
                content = child.find(W + "sdtContent")
                if content is not None:
                    for inner in blocks(content):
                        yield inner

    lines = []
    for el in blocks(doc.element.body):
        if el.tag == W + "p":
            text = para_text(el)
            if text.strip():
                ppr = el.find(W + "pPr")
                style = ""
                if ppr is not None and ppr.find(W + "pStyle") is not None:
                    style = ppr.find(W + "pStyle").get(W + "val") or ""
                head = re.match(r"(?i)(heading|title|제목)", style) is not None
                lines.append(("[%s] " % style if head else "") + text)
        elif el.tag == W + "tbl":
            lines.append("<<표>>")
            for row in Table(el, doc).rows:
                cells, prev = [], None
                for c in row.cells:
                    cells.append("〃" if c._tc is prev else cell_text(c._tc))
                    prev = c._tc
                lines.append(" | ".join(cells))
            lines.append("<<표 끝>>")
    lines.extend(extra_parts(src))
    lines.append(structure_note(src, doc))

    try:
        with io.open(dst, "w", encoding="utf-8") as f:
            f.write("\n\n".join(lines))
    except OSError as err:
        sys.exit("출력 파일을 쓸 수 없습니다: %s (%s)" % (dst, err))

    marks = sum(line.count("⟦") for line in lines)
    print("blocks=%d chars=%d marks=%d" % (len(lines), sum(map(len, lines)), marks))


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit("사용: python extract_docx.py <원고.docx> <출력.txt>")
    main(sys.argv[1], sys.argv[2])
