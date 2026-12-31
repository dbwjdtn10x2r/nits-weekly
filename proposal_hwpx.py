#!/usr/bin/env python3
"""
제안서초안.md → 한글 문서(hwpx). 표준 라이브러리만 쓴다 (proposal_build.py가 부른다).

  python proposal_hwpx.py 초안.md 초안.hwpx      # 파일 하나만 (테스트)

- parse_md(): 초안 markdown을 블록으로 나눈다 — docx 변환(proposal_build.py)도 같은 것을 쓴다.
- 서식은 회사 사업계획서(hwpx)와 맞춘다: 맑은 고딕, 본문 11pt·줄 간격 150%, 표 10pt, 표 머리 연한 파랑(#DFE6F7), 쪽 아래 가운데 쪽번호
- 표는 쪽 경계에서 나뉘고 머리행이 반복된다. 표 칸 안의 <br>은 줄바꿈(칸 안 새 문단)
- [담당자 기재·확인·작성·판단·작업 …] / [확인 필요 …] 자리는 노란 음영
"""
from __future__ import annotations

import re
import sys
import zipfile
from pathlib import Path
from typing import Iterator
from xml.sax.saxutils import escape, quoteattr

PLACEHOLDER = re.compile(r"\[(?:담당자 (?:기재|확인|작성|판단|작업)|확인 필요)[^\]]*\]")
INLINE = re.compile(rf"(\*\*[^*]+\*\*|{PLACEHOLDER.pattern})")
SYM = re.compile(r"(\s*)([□○☐※]|-(?=\s))\s+(.*)")   # 개조식 기호 줄
SYM_INDENT = {"□": 0, "○": 10, "☐": 10, "-": 22, "※": 22}   # 왼쪽 들여쓰기(pt), 둘째 줄부터는 기호 뒤에 맞춤
BR = re.compile(r"\s*<br\s*/?>\s*", re.I)
HEADER_TEXT = "제안서 초안 — 자동 생성, 제출 전 담당자 검토 필수"


# ── markdown 읽기 (docx·hwpx 공용) ─────────────────────────────────────────

def cells(line: str) -> list[str]:
    return [c.strip() for c in line.strip().strip("|").split("|")]


def parse_md(md: str) -> Iterator[tuple]:
    """("head", 단계 0~4, 글) · ("table", 행들) · ("sym", 기호, 글) · ("list", 깊이, 머리표, 글) · ("quote", 글) · ("para", 글)
    단계 0은 문서 제목(첫 #)."""
    lines = md.replace("\r\n", "\n").split("\n")
    sym_mode = any(re.match(r"\s*[□○]\s", ln) for ln in lines)
    titled = False
    i = 0
    while i < len(lines):
        ln = lines[i]
        s = ln.strip()
        if not s or re.fullmatch(r"-{3,}|\*{3,}", s):
            i += 1
            continue
        if s.startswith("|"):
            block = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                block.append(lines[i])
                i += 1
            data = [cells(r) for r in block if not re.fullmatch(r"\|?\s*:?-{2,}:?\s*(\|\s*:?-{2,}:?\s*)*\|?", r.strip())]
            if data:
                yield "table", data
            continue
        i += 1
        if m := re.match(r"(#{1,4})\s+(.*)", s):
            level = len(m.group(1))
            if level == 1 and not titled:
                level, titled = 0, True
            yield "head", level, m.group(2).strip()
        elif sym_mode and (m := SYM.match(ln)):
            yield "sym", m.group(2), m.group(3)
        elif m := re.match(r"(\s*)([-*•]|\d+[.)])\s+(.*)", ln):
            yield "list", len(m.group(1).replace("\t", "  ")) // 2, m.group(2), m.group(3)
        elif s.startswith(">"):
            yield "quote", s.lstrip("> ").strip()
        else:
            para = [s]   # 이어지는 줄은 한 문단으로
            while i < len(lines) and lines[i].strip() and not re.match(r"\s*(#{1,4}\s|[-*•]\s|\d+[.)]\s|\||>)", lines[i]) \
                    and not (sym_mode and SYM.match(lines[i])):
                para.append(lines[i].strip())
                i += 1
            yield "para", " ".join(para)


def disp_len(s: str) -> float:
    """화면 폭 어림: 한글·전각 1, 영문·숫자 0.55."""
    return sum(1 if ord(ch) > 0x2E80 else 0.55 for ch in s.replace("**", ""))


def col_widths(data: list[list[str]], ncol: int, total: float, font: float, pad: float) -> list[float]:
    """칸 너비(pt). 가장 긴 글과 평균 글 길이로 비율을 정한다 — 같은 너비로 나누면 짧은 칸은 비고 긴 칸은 여러 줄로 접힌다."""
    cols = [[p for r in data if j < len(r) for p in BR.split(r[j])] or [""] for j in range(ncol)]
    w = []
    for col in cols:
        lens = [disp_len(x) for x in col]
        w.append(max(4, min(max(lens), 28)) * 0.5 + max(4, min(sum(lens) / len(lens), 40)) * 0.5 + 1.5)   # +1.5: 칸 안 여백
    # 칸이 가장 긴 낱말(띄어쓰기 단위)보다 좁으면 "태블/릿"처럼 낱말이 끊긴다 — 그만큼은 보장하고 나머지 칸에서 덜어낸다
    need = [max((disp_len(word) for x in col for word in x.split()), default=1) * (font + 0.5) + pad for col in cols]
    width = [total * x / sum(w) for x in w]
    for _ in range(3):
        short = sum(max(0, need[j] - width[j]) for j in range(ncol))
        spare = sum(max(0, width[j] - need[j]) for j in range(ncol))
        if not short or spare <= short:
            break
        width = [need[j] if width[j] < need[j] else width[j] - (width[j] - need[j]) * short / spare for j in range(ncol)]
    return width


# ── hwpx 쓰기 ──────────────────────────────────────────────────────────────

NS = " ".join(f'xmlns:{k}="{v}"' for k, v in {
    "ha": "http://www.hancom.co.kr/hwpml/2011/app", "hp": "http://www.hancom.co.kr/hwpml/2011/paragraph",
    "hs": "http://www.hancom.co.kr/hwpml/2011/section", "hc": "http://www.hancom.co.kr/hwpml/2011/core",
    "hh": "http://www.hancom.co.kr/hwpml/2011/head", "hpf": "http://www.hancom.co.kr/schema/2011/hpf",
    "opf": "http://www.idpf.org/2007/opf/"}.items())
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?>'
LANGS = ("HANGUL", "LATIN", "HANJA", "JAPANESE", "OTHER", "SYMBOL", "USER")
UNIT = "http://www.hancom.co.kr/hwpml/2016/HwpUnitChar"

# 길이 단위 HWPUNIT = 1/100 pt. A4, 좌우·위 여백은 회사 사업계획서와 같다 (좌우 20mm)
PAGE_W, PAGE_H, MARGIN_X = 59528, 84186, 5669
TEXT_W = PAGE_W - 2 * MARGIN_X
TABLE_W = TEXT_W - 300
PAD_X, PAD_Y = 510, 170   # 표 칸 안 여백
TABLE_PT = 10
NAVY, GRAY, BLACK = "#1F2A44", "#666666", "#000000"

# 이름: (크기 pt, 굵게, 색). 노란 음영은 이름 뒤에 "!"를 붙인 짝으로 자동 생성
CHARS = {"body": (11, 0, BLACK), "bold": (11, 1, BLACK), "title": (20, 1, NAVY), "h1": (16, 1, NAVY), "h2": (14, 1, NAVY),
         "h3": (12, 1, NAVY), "h4": (11, 1, NAVY), "cell": (TABLE_PT, 0, BLACK), "cellb": (TABLE_PT, 1, BLACK),
         "quote": (10, 0, GRAY), "quoteb": (10, 1, GRAY), "small": (8, 0, "#808080"), "gap": (4, 0, BLACK)}
BOLD_OF = {"body": "bold", "cell": "cellb", "quote": "quoteb"}
# 이름: (정렬, 왼쪽 여백 pt, 첫 줄 들여쓰기 pt, 문단 위, 문단 아래, 줄 간격 %, 다음 문단과 함께)
PARAS = {"body": ("JUSTIFY", 0, 0, 0, 3, 150, 0), "title": ("CENTER", 0, 0, 0, 10, 130, 0),
         "h1": ("LEFT", 0, 0, 18, 6, 130, 1), "h2": ("LEFT", 0, 0, 14, 5, 130, 1), "h3": ("LEFT", 0, 0, 10, 3, 130, 1),
         "h4": ("LEFT", 0, 0, 8, 2, 130, 1), "cell": ("LEFT", 0, 0, 0, 0, 130, 0), "cellc": ("CENTER", 0, 0, 0, 0, 130, 0),
         "quote": ("LEFT", 0, 0, 0, 3, 140, 0), "small": ("RIGHT", 0, 0, 0, 0, 100, 0), "gap": ("LEFT", 0, 0, 0, 0, 100, 0),
         **{f"sym{s}": ("JUSTIFY", ind + 14, -14, 6 if s == "□" else 1, 1, 150, int(s == "□")) for s, ind in SYM_INDENT.items()},
         **{f"list{d}": ("JUSTIFY", 14 * d + 16, -14, 0, 2, 150, 0) for d in range(3)}}
CHAR_ID = {n: i for i, n in enumerate([k + m for k in CHARS for m in ("", "!")])}
PARA_ID = {n: i for i, n in enumerate(PARAS)}
STYLES = [("바탕글", "Normal", "body", "body"), ("본문", "Body", "body", "body"), ("제목", "Title", "title", "title"),
          *[(f"개요 {n}", f"Outline {n}", f"h{n}", f"h{n}") for n in range(1, 5)]]
STYLE_ID = {p: i for i, (_, _, p, _) in enumerate(STYLES) if i}


def header_xml() -> str:
    per = lambda v: " ".join(f'{x.lower()}="{v}"' for x in LANGS)  # noqa: E731
    fonts = "".join(f'<hh:fontface lang="{x}" fontCnt="1"><hh:font id="0" face="맑은 고딕" type="TTF" isEmbedded="0"/></hh:fontface>' for x in LANGS)

    def border(i: int, kind: str, fill: str = "") -> str:
        side = "".join(f'<hh:{s}Border type="{kind}" width="0.12 mm" color="#000000"/>' for s in ("left", "right", "top", "bottom"))
        brush = f'<hc:fillBrush><hc:winBrush faceColor="{fill}" hatchColor="#000000" alpha="0"/></hc:fillBrush>' if fill else ""
        return (f'<hh:borderFill id="{i}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
                '<hh:slash type="NONE" Crooked="0" isCounter="0"/><hh:backSlash type="NONE" Crooked="0" isCounter="0"/>'
                f'{side}<hh:diagonal type="SOLID" width="0.1 mm" color="#000000"/>{brush}</hh:borderFill>')
    borders = border(1, "NONE") + border(2, "SOLID") + border(3, "SOLID", "#DFE6F7")

    chars = ""
    for name, i in CHAR_ID.items():
        size, bold, color = CHARS[name.rstrip("!")]
        shade = "#FFFF00" if name.endswith("!") else "none"
        chars += (f'<hh:charPr id="{i}" height="{size * 100}" textColor="{color}" shadeColor="{shade}" useFontSpace="0" useKerning="0" '
                  f'symMark="NONE" borderFillIDRef="1"><hh:fontRef {per(0)}/><hh:ratio {per(100)}/><hh:spacing {per(0)}/>'
                  f'<hh:relSz {per(100)}/><hh:offset {per(0)}/>{"<hh:bold/>" if bold else ""}'
                  '<hh:underline type="NONE" shape="SOLID" color="#000000"/><hh:strikeout shape="NONE" color="#000000"/>'
                  '<hh:outline type="NONE"/><hh:shadow type="NONE" color="#B2B2B2" offsetX="10" offsetY="10"/></hh:charPr>')

    paras = ""
    for name, i in PARA_ID.items():
        align, left, indent, before, after, line, keep = PARAS[name]
        wrap = "BREAK_WORD" if name.startswith("cell") else "KEEP_WORD"   # 회사 사업계획서의 표 칸·본문 설정과 같다

        def spacing(k: int) -> str:   # 한글은 문단 여백을 두 벌로 적는다: HwpUnitChar는 실제 값, 옛 방식(default)은 2배
            m = "".join(f'<hc:{t} value="{int(v * 100 * k)}" unit="HWPUNIT"/>' for t, v in
                        (("intent", indent), ("left", left), ("right", 0), ("prev", before), ("next", after)))
            return f'<hh:margin>{m}</hh:margin><hh:lineSpacing type="PERCENT" value="{line}" unit="HWPUNIT"/>'
        paras += (f'<hh:paraPr id="{i}" tabPrIDRef="0" condense="0" fontLineHeight="0" snapToGrid="0" suppressLineNumbers="0" checked="0">'
                  f'<hh:align horizontal="{align}" vertical="BASELINE"/><hh:heading type="NONE" idRef="0" level="0"/>'
                  f'<hh:breakSetting breakLatinWord="KEEP_WORD" breakNonLatinWord="{wrap}" widowOrphan="0" keepWithNext="{keep}" '
                  'keepLines="0" pageBreakBefore="0" lineWrap="BREAK"/><hh:autoSpacing eAsianEng="0" eAsianNum="0"/>'
                  f'<hp:switch><hp:case hp:required-namespace="{UNIT}">{spacing(1)}</hp:case><hp:default>{spacing(2)}</hp:default></hp:switch>'
                  '<hh:border borderFillIDRef="1" offsetLeft="0" offsetRight="0" offsetTop="0" offsetBottom="0" connect="0" ignoreMargin="0"/>'
                  '</hh:paraPr>')
    heads = "".join(f'<hh:paraHead start="1" level="{n}" align="LEFT" useInstWidth="1" autoIndent="1" widthAdjust="0" textOffsetType="PERCENT" '
                    f'textOffset="50" numFormat="DIGIT" charPrIDRef="4294967295" checkable="0">^{n}.</hh:paraHead>' for n in range(1, 8))
    styles = "".join(f'<hh:style id="{i}" type="PARA" name="{ko}" engName="{en}" paraPrIDRef="{PARA_ID[p]}" charPrIDRef="{CHAR_ID[c]}" '
                     f'nextStyleIDRef="0" langID="1042" lockForm="0"/>' for i, (ko, en, p, c) in enumerate(STYLES))
    return (f'{XML}<hh:head {NS} version="1.5" secCnt="1"><hh:beginNum page="1" footnote="1" endnote="1" pic="1" tbl="1" equation="1"/><hh:refList>'
            f'<hh:fontfaces itemCnt="7">{fonts}</hh:fontfaces><hh:borderFills itemCnt="3">{borders}</hh:borderFills>'
            f'<hh:charProperties itemCnt="{len(CHAR_ID)}">{chars}</hh:charProperties>'
            '<hh:tabProperties itemCnt="1"><hh:tabPr id="0" autoTabLeft="0" autoTabRight="0"/></hh:tabProperties>'
            f'<hh:numberings itemCnt="1"><hh:numbering id="1" start="0">{heads}</hh:numbering></hh:numberings>'
            f'<hh:paraProperties itemCnt="{len(PARA_ID)}">{paras}</hh:paraProperties><hh:styles itemCnt="{len(STYLES)}">{styles}</hh:styles>'
            '</hh:refList><hh:compatibleDocument targetProgram="HWP201X"><hh:layoutCompatibility/></hh:compatibleDocument>'
            '<hh:docOption><hh:linkinfo path="" pageInherit="0" footnoteInherit="0"/></hh:docOption><hh:trackchageConfig flags="56"/></hh:head>')


def clean(s: str) -> str:
    """XML에 쓸 수 없는 제어문자를 뺀다 (공고문에서 옮겨 온 글에 섞일 수 있고, 하나라도 있으면 한글이 파일을 열지 못한다)."""
    return re.sub(r"[^\t\n\r\u0020-\uD7FF\uE000-\uFFFD\U00010000-\U0010FFFF]", "", s)


def runs(text: str, char: str) -> str:
    out = ""
    for tok in INLINE.split(text):
        if not tok:
            continue
        c = char
        if tok.startswith("**") and tok.endswith("**") and len(tok) > 4:
            tok, c = tok[2:-2], BOLD_OF.get(char, char)
        if PLACEHOLDER.search(tok):   # 굵은 글 안에 든 빈칸도 노랗게
            for part in re.split(f"({PLACEHOLDER.pattern})", tok):
                if part:
                    out += run(part, c + "!" if PLACEHOLDER.fullmatch(part) else c)
        else:
            out += run(tok, c)
    return out or f'<hp:run charPrIDRef="{CHAR_ID[char]}"/>'


def run(text: str, char: str) -> str:
    return f'<hp:run charPrIDRef="{CHAR_ID[char]}"><hp:t>{escape(text)}</hp:t></hp:run>'


def para(inner: str, kind: str) -> str:
    return (f'<hp:p id="0" paraPrIDRef="{PARA_ID[kind]}" styleIDRef="{STYLE_ID.get(kind, 0)}" pageBreak="0" columnBreak="0" merged="0">'
            f'{inner}</hp:p>')


def sublist(inner: str, extra: str = 'vertAlign="CENTER"') -> str:
    return (f'<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" {extra} linkListIDRef="0" linkListNextIDRef="0" '
            f'textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">{inner}</hp:subList>')


def table_xml(data: list[list[str]], tid: int) -> str:
    ncol = max(map(len, data))
    pad = 2 * PAD_X / 100
    widths = [int(w * 100) for w in col_widths(data, ncol, TABLE_W / 100, TABLE_PT, pad)]
    widths[-1] += TABLE_W - sum(widths)
    rows, total = "", 0
    for i, row in enumerate(data):
        row = row + [""] * (ncol - len(row))
        parts = [BR.split(c) for c in row]
        # 행 높이는 어림값 — 한글이 열 때 글에 맞춰 다시 늘린다
        n = max(sum(max(1, -int(-disp_len(p) * TABLE_PT * 100 // (widths[j] - 2 * PAD_X))) for p in ps) for j, ps in enumerate(parts))
        h = int(n * TABLE_PT * 130) + 2 * PAD_Y
        total += h
        rows += "<hp:tr>"
        for j, ps in enumerate(parts):
            head = i == 0
            body = "".join(para(runs(p, "cellb" if head else "cell"), "cellc" if head else "cell") for p in ps)
            rows += (f'<hp:tc name="" header="{int(head)}" hasMargin="0" protect="0" editable="0" dirty="0" borderFillIDRef="{3 if head else 2}">'
                     f'{sublist(body)}<hp:cellAddr colAddr="{j}" rowAddr="{i}"/><hp:cellSpan colSpan="1" rowSpan="1"/>'
                     f'<hp:cellSz width="{widths[j]}" height="{h}"/><hp:cellMargin left="{PAD_X}" right="{PAD_X}" top="{PAD_Y}" bottom="{PAD_Y}"/></hp:tc>')
        rows += "</hp:tr>"
    tbl = (f'<hp:tbl id="{tid}" zOrder="{tid}" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" dropcapstyle="None" '
           f'pageBreak="CELL" repeatHeader="1" rowCnt="{len(data)}" colCnt="{ncol}" cellSpacing="0" borderFillIDRef="2" noAdjust="0">'
           f'<hp:sz width="{TABLE_W}" widthRelTo="ABSOLUTE" height="{total}" heightRelTo="ABSOLUTE" protect="0"/>'
           '<hp:pos treatAsChar="0" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" '
           'vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0"/><hp:outMargin left="0" right="0" top="283" bottom="283"/>'
           f'<hp:inMargin left="{PAD_X}" right="{PAD_X}" top="{PAD_Y}" bottom="{PAD_Y}"/>{rows}</hp:tbl>')
    return para(f'<hp:run charPrIDRef="{CHAR_ID["gap"]}">{tbl}<hp:t/></hp:run>', "gap") + para(runs("", "gap"), "gap")   # 빈 줄: 다음 제목이 표에 붙지 않게


def section_setup() -> str:
    """첫 문단에 들어가는 구역 설정: 용지·여백·머리말·쪽번호."""
    note = ('<hp:autoNumFormat type="DIGIT" userChar="" prefixChar="" suffixChar=")" supscript="0"/>'
            '<hp:noteLine length="-1" type="SOLID" width="0.12 mm" color="#000000"/>'
            '<hp:noteSpacing betweenNotes="283" belowLine="567" aboveLine="850"/><hp:numbering type="CONTINUOUS" newNum="1"/>')
    fills = "".join(f'<hp:pageBorderFill type="{t}" borderFillIDRef="1" textBorder="PAPER" headerInside="0" footerInside="0" fillArea="PAPER">'
                    '<hp:offset left="1417" right="1417" top="1417" bottom="1417"/></hp:pageBorderFill>' for t in ("BOTH", "EVEN", "ODD"))
    head = sublist(para(run(HEADER_TEXT, "small"), "small"), 'vertAlign="TOP"').replace('textWidth="0" textHeight="0"', f'textWidth="{TEXT_W}" textHeight="2834"')
    r = f'<hp:run charPrIDRef="{CHAR_ID["body"]}">'
    return (f'{r}<hp:secPr id="" textDirection="HORIZONTAL" spaceColumns="1134" tabStop="8000" tabStopVal="4000" tabStopUnit="HWPUNIT" '
            'outlineShapeIDRef="1" memoShapeIDRef="0" textVerticalWidthHead="0" masterPageCnt="0"><hp:grid lineGrid="0" charGrid="0" wonggojiFormat="0"/>'
            '<hp:startNum pageStartsOn="BOTH" page="0" pic="0" tbl="0" equation="0"/>'
            '<hp:visibility hideFirstHeader="0" hideFirstFooter="0" hideFirstMasterPage="0" border="SHOW_ALL" fill="SHOW_ALL" hideFirstPageNum="0" '
            'hideFirstEmptyLine="0" showLineNumber="0"/><hp:lineNumberShape restartType="0" countBy="0" distance="0" startNumber="0"/>'
            f'<hp:pagePr landscape="WIDELY" width="{PAGE_W}" height="{PAGE_H}" gutterType="LEFT_ONLY">'
            f'<hp:margin header="2834" footer="2834" gutter="0" left="{MARGIN_X}" right="{MARGIN_X}" top="2834" bottom="2834"/></hp:pagePr>'
            f'<hp:footNotePr>{note}<hp:placement place="EACH_COLUMN" beneathText="0"/></hp:footNotePr>'
            f'<hp:endNotePr>{note}<hp:placement place="END_OF_DOCUMENT" beneathText="0"/></hp:endNotePr>{fills}</hp:secPr>'
            '<hp:ctrl><hp:colPr id="" type="NEWSPAPER" layout="LEFT" colCount="1" sameSz="1" sameGap="0"/></hp:ctrl></hp:run>'
            f'{r}<hp:ctrl><hp:header id="1" applyPageType="BOTH">{head}</hp:header></hp:ctrl>'
            '<hp:ctrl><hp:pageNum pos="BOTTOM_CENTER" formatType="DIGIT" sideChar="-"/></hp:ctrl></hp:run>')


def section_xml(md: str) -> str:
    out: list[str] = []
    tid = 0
    for kind, *v in parse_md(clean(md)):
        if kind == "table":
            tid += 1
            out.append(table_xml(v[0], tid))
        elif kind == "head":
            name = f"h{v[0]}" if v[0] else "title"
            out.append(para(runs(v[1], name), name))
        elif kind == "sym":
            out.append(para(runs(f"{v[0]} {v[1]}", "bold" if v[0] == "□" else "body"), f"sym{v[0]}"))
        elif kind == "list":
            mark = v[1] if v[1][0].isdigit() else "•"
            out.append(para(runs(f"{mark} {v[2]}", "body"), f"list{min(v[0], 2)}"))
        else:
            name = "quote" if kind == "quote" else "body"
            out.append(para(runs(v[0], name), name))
    first = out[0] if out else para("", "body")
    out[:1] = [first.replace(">", ">" + section_setup(), 1)]   # 구역 설정은 첫 문단 맨 앞에
    return f'{XML}<hs:sec {NS}>{"".join(out)}</hs:sec>'


def build(md: str, dest: Path) -> dict:
    md = clean(md)
    title = next((v[1] for k, *v in parse_md(md) if k == "head"), "제안서 초안")
    preview = re.sub(r"\*\*|<br\s*/?>", "", md)[:1000]
    media = "application/hwpml-package+xml"
    pkg = "http://www.hancom.co.kr/hwpml/2016/meta/pkg#"
    part = lambda f, t: (f'<rdf:Description rdf:about=""><p:hasPart xmlns:p="{pkg}" rdf:resource="{f}"/></rdf:Description>'  # noqa: E731
                         f'<rdf:Description rdf:about="{f}"><rdf:type rdf:resource="{pkg}{t}"/></rdf:Description>')
    files = {
        "mimetype": "application/hwp+zip",   # 반드시 맨 앞, 압축 없이
        "version.xml": f'{XML}<hv:HCFVersion xmlns:hv="http://www.hancom.co.kr/hwpml/2011/version" tagetApplication="WORDPROCESSOR" major="5" minor="1" '
                       'micro="1" buildNumber="0" os="1" xmlVersion="1.5" application="Hancom Office Hangul" appVersion="13, 0, 0, 0 WIN32LEWindows_10"/>',
        "Contents/header.xml": header_xml(),
        "Contents/section0.xml": section_xml(md),
        "Preview/PrvText.txt": preview,
        "settings.xml": f'{XML}<ha:HWPApplicationSetting xmlns:ha="http://www.hancom.co.kr/hwpml/2011/app"><ha:CaretPosition listIDRef="0" paraIDRef="0" pos="0"/>'
                        '</ha:HWPApplicationSetting>',
        "META-INF/container.rdf": f'{XML}<rdf:RDF xmlns:rdf="http://www.w3.org/1999/02/22-rdf-syntax-ns#">{part("Contents/header.xml", "HeaderFile")}'
                                  f'{part("Contents/section0.xml", "SectionFile")}<rdf:Description rdf:about=""><rdf:type rdf:resource="{pkg}Document"/>'
                                  '</rdf:Description></rdf:RDF>',
        "Contents/content.hpf": f'{XML}<opf:package {NS} version="" unique-identifier="" id=""><opf:metadata><opf:title>{escape(title)}</opf:title>'
                                '<opf:language>ko</opf:language></opf:metadata><opf:manifest>'
                                '<opf:item id="header" href="Contents/header.xml" media-type="application/xml"/>'
                                '<opf:item id="section0" href="Contents/section0.xml" media-type="application/xml"/>'
                                '<opf:item id="settings" href="settings.xml" media-type="application/xml"/></opf:manifest>'
                                '<opf:spine><opf:itemref idref="header" linear="yes"/><opf:itemref idref="section0" linear="yes"/></opf:spine></opf:package>',
        "META-INF/container.xml": f'{XML}<ocf:container xmlns:ocf="urn:oasis:names:tc:opendocument:xmlns:container"><ocf:rootfiles>'
                                  f'<ocf:rootfile full-path="Contents/content.hpf" media-type={quoteattr(media)}/>'
                                  '<ocf:rootfile full-path="Preview/PrvText.txt" media-type="text/plain"/>'
                                  '<ocf:rootfile full-path="META-INF/container.rdf" media-type="application/rdf+xml"/></ocf:rootfiles></ocf:container>',
        "META-INF/manifest.xml": f'{XML}<odf:manifest xmlns:odf="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"/>',
    }
    dest.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(dest, "w") as z:
        for name, text in files.items():
            z.writestr(name, text.encode("utf-8"), zipfile.ZIP_STORED if name == "mimetype" else zipfile.ZIP_DEFLATED)
    return {"chars": len(md), "placeholders": len(PLACEHOLDER.findall(md))}


if __name__ == "__main__":
    src, dst = map(Path, sys.argv[1:3])
    print(dst, build(src.read_text("utf-8"), dst))
