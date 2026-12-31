#!/usr/bin/env python3
"""
Claude가 쓴 제안서초안.md를 한글 문서(hwpx)로 바꾼다 (ROUTINE_PROMPT.md 2-c절, proposal_prep.py 다음).

  python proposal_build.py                       # out/proposal_todo.json의 공고 전부
  python proposal_build.py --md 초안.md --hwpx 초안.hwpx   # 파일 하나만 (테스트, --docx로 주면 Word)

- hwpx는 proposal_hwpx.py가 만든다. 실패한 공고만 이 파일의 docx 변환으로 대신 만든다(초안 없이 나가지 않도록).
- 아래는 예비 docx의 서식. markdown 해석(proposal_hwpx.parse_md)은 둘이 같다.
- 지원하는 markdown: # ~ #### 제목, 문단, - / * 글머리표(들여쓰기 2칸마다 한 단계), 1. 번호, | 표 |, > 인용, **굵게**
- 서식: 맑은 고딕, 본문 10.5pt·표 10pt, 줄 간격 1.3, 표 칸 너비는 글자 양에 비례, 인용(>)은 회색 바른 글씨(기울임 없음)
- 개조식 기호 체계(PROPOSAL_GUIDE.md 2절): 줄 머리 □ / ○ / ☐ / - / ※ 는 Word 글머리표 대신 기호를 그대로 둔 들여쓰기 문단으로 (□ 굵게).
  초안에 줄 머리 □·○가 하나라도 있으면 이 방식으로 읽는다 — 그때 "- "는 맨 아래 단계 설명. 없으면 예전처럼 - / * 를 글머리표로
- [담당자 기재·확인·작성·판단 …] / [확인 필요 …] 자리는 노란 형광으로 칠해 빈칸이 눈에 띄게 한다
- 결과: <공고 폴더>/제안서초안_<사업명 앞부분>.hwpx — discord_post.py가 카드에, sheet_export.py가 드라이브 공고 폴더에 붙인다
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path

from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor

import proposal_hwpx
from proposal_hwpx import BR, HEADER_TEXT, INLINE, PLACEHOLDER, SYM_INDENT, col_widths, parse_md

FONT = "Malgun Gothic"
BODY_PT, TABLE_PT, LINE = 10.5, 10, 1.3   # 본문·표 글자 크기와 줄 간격(배수) — 쪽마다 밀도가 달라 보이지 않게 거의 같게
TEXT_W = Mm(170)                         # A4 좌우 여백 20mm 뺀 본문 폭 — 표 칸 너비를 글자 양에 맞춰 나눈다


def set_font(style_or_run, size: float | None = None) -> None:
    f = style_or_run.font
    f.name = FONT
    if size:
        f.size = Pt(size)
    el = style_or_run.element if hasattr(style_or_run, "element") else style_or_run._element
    rpr = el.get_or_add_rPr()
    fonts = rpr.find(qn("w:rFonts"))
    if fonts is None:
        fonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(fonts)
    for k in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        fonts.set(qn(k), FONT)


def add_runs(par, text: str, bold: bool = False) -> None:
    for tok in INLINE.split(text):
        if not tok:
            continue
        if tok.startswith("**") and tok.endswith("**"):
            run = par.add_run(tok[2:-2])
            run.bold = True
        else:
            run = par.add_run(tok)
            run.bold = bold or None
            if PLACEHOLDER.fullmatch(tok):
                run.font.highlight_color = WD_COLOR_INDEX.YELLOW
        set_font(run)


def add_table(doc, data: list[list[str]]) -> None:
    ncol = max(len(r) for r in data)
    t = doc.add_table(rows=len(data), cols=ncol)
    t.style = "Table Grid"
    t.autofit = False
    widths = [int(w * Pt(1)) for w in col_widths(data, ncol, TEXT_W / Pt(1), TABLE_PT, Mm(4) / Pt(1))]
    for j, wd in enumerate(widths):
        t.columns[j].width = wd
    for i, row in enumerate(data):
        for j in range(ncol):
            c = t.cell(i, j)
            c.text = ""
            c.width = widths[j]
            add_runs(c.paragraphs[0], BR.sub("\n", row[j]) if j < len(row) else "", bold=(i == 0))
            for p in c.paragraphs:
                p.paragraph_format.space_after = Pt(0)
                p.paragraph_format.line_spacing = 1.1
                for run in p.runs:
                    run.font.size = Pt(TABLE_PT)
            if i == 0:
                shd = c._tc.get_or_add_tcPr().makeelement(qn("w:shd"), {qn("w:val"): "clear", qn("w:color"): "auto", qn("w:fill"): "D9E1F2"})
                c._tc.get_or_add_tcPr().append(shd)
    doc.add_paragraph()


def build(md: str, dest: Path) -> dict:
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)
    sec.left_margin = sec.right_margin = Mm(20)
    sec.top_margin = sec.bottom_margin = Mm(20)
    set_font(doc.styles["Normal"], BODY_PT)
    npf = doc.styles["Normal"].paragraph_format
    npf.line_spacing, npf.space_after = LINE, Pt(2)
    for name, size in (("Title", 20), ("Heading 1", 15), ("Heading 2", 13), ("Heading 3", 11.5), ("Heading 4", 10.5)):
        set_font(doc.styles[name], size)
        doc.styles[name].font.color.rgb = RGBColor(0x1F, 0x2A, 0x44)
    head = sec.header.paragraphs[0]
    add_runs(head, HEADER_TEXT)
    for run in head.runs:
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

    for kind, *v in parse_md(md):
        if kind == "table":
            add_table(doc, v[0])
        elif kind == "head":
            add_runs(doc.add_paragraph(style=f"Heading {v[0]}" if v[0] else "Title"), v[1])
        elif kind == "sym":
            sym, text = v
            p = doc.add_paragraph()
            pf = p.paragraph_format
            pf.left_indent = Pt(SYM_INDENT[sym] + 11)
            pf.first_line_indent = Pt(-11)
            pf.space_before = Pt(6 if sym == "□" else 1)
            pf.space_after = Pt(1)
            add_runs(p, f"{sym} {text}", bold=(sym == "□"))
        elif kind == "list":
            depth, mark, text = v
            style = ("List Number" if mark[0].isdigit() else "List Bullet") + (f" {min(depth + 1, 3)}" if depth else "")
            add_runs(doc.add_paragraph(style=style), text)
        elif kind == "quote":
            p = doc.add_paragraph()
            add_runs(p, v[0])
            for run in p.runs:   # 안내문: 회색 바른 글씨 (한글 기울임은 억지로 기울여 다른 글꼴처럼 보인다)
                run.font.size = Pt(BODY_PT - 1)
                run.font.color.rgb = RGBColor(0x66, 0x66, 0x66)
        else:
            add_runs(doc.add_paragraph(), v[0])
    dest.parent.mkdir(parents=True, exist_ok=True)
    doc.save(dest)
    return {"chars": len(md), "placeholders": len(PLACEHOLDER.findall(md))}


def short(title: str, n: int = 30) -> str:
    return re.sub(r"\s+", " ", re.sub(r'[\\/:*?"<>|\[\]()\r\n\t]+', " ", title)).strip()[:n].strip()


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--todo", default="out/proposal_todo.json")
    ap.add_argument("--md")
    ap.add_argument("--hwpx")
    ap.add_argument("--docx")
    a = ap.parse_args()
    if a.md:
        md = Path(a.md).read_text("utf-8")
        dest = Path(a.docx or a.hwpx or Path(a.md).with_suffix(".hwpx"))
        info = (build if a.docx else proposal_hwpx.build)(md, dest)
        print(f"만듦: {dest} ({info['chars']:,}자, 담당자 기재 {info['placeholders']}곳)")
        return 0
    if not Path(a.todo).is_file():
        print("제안서 초안: 할 일 목록 없음 (proposal_prep.py를 먼저 실행)")
        return 0
    todo = json.loads(Path(a.todo).read_text("utf-8"))
    made = missing = 0
    for t in todo:
        src = Path(t["draft"])
        if not src.is_file() or len(src.read_text("utf-8").strip()) < 200:
            print(f"  ! 초안 없음: {t['title'][:50]} ({src.as_posix()})")
            missing += 1
            continue
        for old in [*src.parent.glob("제안서초안*.hwpx"), *src.parent.glob("제안서초안*.docx")]:
            old.unlink()
        md = src.read_text("utf-8")
        dest = src.parent / f"제안서초안_{short(t['title'])}.hwpx"
        try:
            info = proposal_hwpx.build(md, dest)
        except Exception as e:  # noqa: BLE001 — 한글 변환이 안 되면 Word로라도 내보낸다
            print(f"  ! hwpx 변환 실패, docx로 대신 만듦: {t['title'][:50]} ({str(e)[:150]})")
            dest.unlink(missing_ok=True)
            dest = dest.with_suffix(".docx")
            info = build(md, dest)
        t.pop("docx", None)   # 예전 형식의 항목
        t.update(file=dest.as_posix(), **info)
        made += 1
        print(f"  만듦: {dest.as_posix()} ({info['chars']:,}자, 담당자 기재 {info['placeholders']}곳)")
    Path(a.todo).write_text(json.dumps(todo, ensure_ascii=False, indent=1), "utf-8")
    print(f"제안서 초안: {made}건 만듦" + (f", {missing}건 초안 없음" if missing else ""))
    return 1 if missing and not made else 0


if __name__ == "__main__":
    sys.exit(main())
