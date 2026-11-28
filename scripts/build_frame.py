#!/usr/bin/env python3
"""Build the fixed frame of a presentation deck from deck.json.

The frame holds every element whose geometry the design system fixes:
slide master, layouts (cover, content, contest, closing), the cover slide
(title + table of contents, no images), body slides with section title,
subheadings, body paragraphs, footnotes, reference line and page number,
an optional table-of-contents slide (only when deck.json asks for it),
and the closing THANK / YOU slide.

Only the Python standard library is used. Visual blocks (tables, charts,
code blocks, native-shape diagrams, external pictures) are added afterwards
on top of the frame, inside the visual areas this script reports.

Usage:
    python3 scripts/build_frame.py deck.json --out deck.pptx [--report frame_report.json]
"""

# ---------------------------------------------------------------- imports
import argparse
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

# ---------------------------------------------------------------- globals
EMU_PER_PT = 12700
SLIDE_W, SLIDE_H = 960.0, 540.0
SKILL_DIR = Path(__file__).resolve().parent.parent
TOKENS_PATH = SKILL_DIR / "tokens" / "tokens.json"

# Fixed geometry (pt). Values come from tokens.json spacing and the component specs.
G = {
    "band_top_h": 62.0,
    "band_bottom_y": 511.2,
    "x_title": 15.1, "y_title": 7.9,
    "x_sub": 18.2, "y_sub": 70.8, "sub_to_body": 42.7,
    "x_body": 41.2, "y_body": 113.5,
    "x_right_edge": 942.0,
    "gap_block": 20.0,
    "foot_x": 60.0, "foot_w": 824.0, "foot_bottom": 510.0,
    "page_box": (744.3, 511.2, 216.0, 28.8),
    "cover_panel_w": 480.0,
    "sidebar_w": 145.4,
}

# Body text box and visual area per layout archetype (content layout).
ARCHETYPE_BODY = {
    "R1": (41.2, 900.8), "R2": (41.2, 428.8), "R3": (550.5, 391.5),
    "R4": (41.2, 494.0), "R5": (41.2, 900.8), "R6": (41.2, 900.8), "R7": (41.2, 900.8),
}
INDENT = {1: 27.0, 2: 63.0, 3: 94.5}
HANGING = 27.0
WRAP_SAFETY = 0.96          # leave 4% of box width free (references/qa.md fallback-font rule)

NS = ('xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"')
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT = "application/vnd.openxmlformats-officedocument.presentationml"


# ---------------------------------------------------------------- file load
def load_tokens(path):
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    colors = {}
    for tok in data["color"]["tokens"]:
        colors[tok["name"]] = tok["value"]
    families = {}
    for key, value in data["type"]["families"].items():
        first = re.findall(r'"([^"]+)"', value)
        families[key] = first[0] if first else value.split(",")[0].strip()
    styles = {}
    for group in data["type"]["groups"]:
        for st in group["styles"]:
            styles[st["name"]] = {
                "size": float(st["fontSize"].replace("px", "")),
                "lh": float(st.get("lineHeight", 1.2)),
                "family": st.get("family", group["family"]),
            }
    themes = [t["id"] for t in data["color"]["themes"]]
    return {"colors": colors, "families": families, "styles": styles, "themes": themes}


# ---------------------------------------------------------------- functions: tokens
def theme_colors(tokens, theme):
    out = {}
    for name, value in tokens["colors"].items():
        if isinstance(value, dict):
            value = value.get(theme)
        if isinstance(value, str) and value.startswith("#"):
            out[name] = value[1:].upper()
    return out


def face(tokens, style_name):
    return tokens["families"][tokens["styles"][style_name]["family"]]


# ---------------------------------------------------------------- functions: text measurement
def char_width(ch, size):
    o = ord(ch)
    if (0xAC00 <= o <= 0xD7A3 or 0x1100 <= o <= 0x11FF or 0x3130 <= o <= 0x318F
            or 0x4E00 <= o <= 0x9FFF or 0xFF00 <= o <= 0xFFEF or 0x2460 <= o <= 0x27BF):
        return 0.95 * size
    if ch == " ":
        return 0.28 * size
    if ch in "il.,:;'|!()[]":
        return 0.32 * size
    if ch.isdigit() or ch.isupper():
        return 0.62 * size
    if ch.isascii() and ch.isalpha():
        return 0.53 * size
    return 0.62 * size


def text_width(text, size):
    return sum(char_width(c, size) for c in text)


def count_lines(text, size, width):
    usable = max(width * WRAP_SAFETY, size)
    lines, cur = 1, 0.0
    for word in re.split(r"(\s+)", text):
        if not word:
            continue
        w = text_width(word, size)
        if word.isspace():
            cur += w
            continue
        if cur + w <= usable:
            cur += w
            continue
        if cur > 0:
            lines += 1
            cur = 0.0
        while w > usable:            # a single token longer than the box breaks by character
            lines += 1
            w -= usable
        cur = w
    return lines


def line_height(size, lh):
    return size * 1.2 * lh


def strip_markup(text):
    return text.replace("[[", "").replace("]]", "")


# ---------------------------------------------------------------- functions: xml primitives
def emu(pt):
    return int(round(pt * EMU_PER_PT))


def xfrm(x, y, w, h):
    return (f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/>'
            f'<a:ext cx="{emu(max(w, 0.1))}" cy="{emu(max(h, 0.1))}"/></a:xfrm>')


def solid(hex6):
    return f'<a:solidFill><a:srgbClr val="{hex6}"/></a:solidFill>'


def run_props(size, color, typeface, bold=False):
    return (f'<a:rPr lang="ko-KR" altLang="en-US" sz="{int(round(size * 100))}" b="{1 if bold else 0}" '
            f'i="0" spc="0" dirty="0">{solid(color)}'
            f'<a:latin typeface="{escape(typeface)}"/><a:ea typeface="{escape(typeface)}"/>'
            f'<a:cs typeface="{escape(typeface)}"/></a:rPr>')


def runs_xml(text, size, color, typeface, accent=None):
    """[[...]] marks an emphasis span painted with the theme accent."""
    parts = re.split(r"(\[\[.*?\]\])", text)
    out = []
    for part in parts:
        if not part:
            continue
        col = color
        if part.startswith("[[") and part.endswith("]]"):
            part, col = part[2:-2], (accent or color)
        out.append(f"<a:r>{run_props(size, col, typeface)}<a:t>{escape(part)}</a:t></a:r>")
    return "".join(out)


def para_xml(inner, size, color, typeface, algn="l", lh=None, marL=0.0, indent=0.0, bullet=None):
    attrs = f'algn="{algn}"'
    if marL or indent:
        attrs += f' marL="{emu(marL)}" indent="{emu(indent)}"'
    ppr = f"<a:pPr {attrs}>"
    if lh:
        ppr += f'<a:lnSpc><a:spcPct val="{int(lh * 100000)}"/></a:lnSpc>'
    ppr += '<a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft>'
    if bullet is None:
        ppr += "<a:buNone/>"
    elif bullet[0] == "char":
        ppr += f'<a:buFontTx/><a:buChar char="{escape(bullet[1])}"/>'
    elif bullet[0] == "auto":
        ppr += f'<a:buFontTx/><a:buAutoNum type="arabicPeriod" startAt="{int(bullet[1])}"/>'
    ppr += "</a:pPr>"
    end = run_props(size, color, typeface).replace("a:rPr", "a:endParaRPr")
    return f"<a:p>{ppr}{inner}{end}</a:p>"


def body_pr(anchor="t", wrap=True):
    return (f'<a:bodyPr wrap="{"square" if wrap else "none"}" lIns="0" tIns="0" rIns="0" bIns="0" '
            f'anchor="{anchor}" rtlCol="0"><a:noAutofit/></a:bodyPr>')


class Shapes:
    """Collects shapes of one spTree with unique ids."""

    def __init__(self):
        self.items = []
        self.next_id = 2

    def _id(self):
        self.next_id += 1
        return self.next_id - 1

    def rect(self, name, x, y, w, h, fill, geom="rect"):
        sid = self._id()
        self.items.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr>{xfrm(x, y, w, h)}<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>{solid(fill)}<a:ln><a:noFill/></a:ln></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>')

    def triangle_left(self, name, x, y, w, h, fill):
        sid = self._id()
        W, H = emu(w), emu(h)
        path = (f'<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
                f'<a:pathLst><a:path w="{W}" h="{H}"><a:moveTo><a:pt x="{W}" y="0"/></a:moveTo>'
                f'<a:lnTo><a:pt x="0" y="{H // 2}"/></a:lnTo><a:lnTo><a:pt x="{W}" y="{H}"/></a:lnTo>'
                f'<a:close/></a:path></a:pathLst></a:custGeom>')
        self.items.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr>'
            f'<p:spPr>{xfrm(x, y, w, h)}{path}{solid(fill)}<a:ln><a:noFill/></a:ln></p:spPr>'
            f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="ko-KR"/></a:p></p:txBody></p:sp>')

    def line(self, name, x, y, w, color, width_pt=1.0):
        sid = self._id()
        self.items.append(
            f'<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvCxnSpPr/><p:nvPr userDrawn="1"/></p:nvCxnSpPr>'
            f'<p:spPr>{xfrm(x, y, w, 0)}<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
            f'<a:ln w="{emu(width_pt)}">{solid(color)}</a:ln></p:spPr></p:cxnSp>')

    def text(self, name, x, y, w, h, paras, anchor="t", wrap=True):
        sid = self._id()
        self.items.append(
            f'<p:sp><p:nvSpPr><p:cNvPr id="{sid}" name="{escape(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            f'<p:spPr>{xfrm(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            f'<p:txBody>{body_pr(anchor, wrap)}<a:lstStyle/>{"".join(paras)}</p:txBody></p:sp>')

    def raw(self, xml):
        self.items.append(xml)

    def tree(self):
        return ('<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>'
                '<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/>'
                '<a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>' + "".join(self.items) + "</p:spTree>")


# ---------------------------------------------------------------- functions: styled text helpers
def styled_para(tokens, c, style, text, algn="l", accent=True, **kw):
    st = tokens["styles"][style]
    color = kw.pop("color", c["ink"])
    tf = kw.pop("typeface", face(tokens, style))
    inner = runs_xml(text, st["size"], color, tf, c["accent"] if accent else None)
    return para_xml(inner, st["size"], color, tf, algn=algn, lh=kw.pop("lh", st["lh"]), **kw)


def body_paragraphs(tokens, c, paragraphs, width):
    """Return (xml list, height) for ▪ / 1. / - body paragraphs."""
    st = tokens["styles"]["body"]
    tf = face(tokens, "body")
    xmls, lines = [], 0
    for p in paragraphs:
        if isinstance(p, str):
            p = {"text": p}
        level = int(p.get("level", 1))
        text = p["text"]
        if level == 1:
            bullet = ("char", "▪")
        elif level == 2:
            bullet = ("auto", p.get("start_at", 1)) if p.get("start_at") is not None else ("auto", 1)
        else:
            bullet = ("char", "-")
        marl = INDENT.get(level, INDENT[3])
        inner = runs_xml(text, st["size"], c["ink"], tf, c["accent"])
        xmls.append(para_xml(inner, st["size"], c["ink"], tf, lh=st["lh"],
                             marL=marl, indent=-HANGING, bullet=bullet))
        lines += count_lines(strip_markup(text), st["size"], width - marl)
    return xmls, lines * line_height(st["size"], st["lh"])


def bottom_zone(shapes, tokens, c, footnotes, ref, x, w, bottom, ref_x=None, ref_w=None):
    """Place footnotes (bottom-anchored) and the reference line; return the zone top."""
    top = bottom
    if footnotes:
        st = tokens["styles"]["footnote"]
        lines = sum(count_lines(f, st["size"], w) for f in footnotes)
        h = lines * line_height(st["size"], st["lh"])
        top = bottom - h
        paras = [styled_para(tokens, c, "footnote", f, accent=False) for f in footnotes]
        shapes.text("ds:footnote", x, top, w, h, paras, anchor="b")
    if ref:
        st = tokens["styles"]["ref"]
        rx, rw = (ref_x if ref_x is not None else x), (ref_w if ref_w is not None else w)
        h = count_lines(ref, st["size"], rw) * line_height(st["size"], st["lh"])
        if footnotes or ref_x is None:
            ry = top - h
            top = ry
        else:
            ry = bottom
        shapes.text("ds:ref", rx, ry, rw, h, [styled_para(tokens, c, "ref", ref, accent=False)])
    return top


def page_number(shapes, tokens, c, index, total, contest=False):
    st = tokens["styles"]["page-number"]
    tf = face(tokens, "page-number")
    if contest:
        size = 12.0
        tf = tokens["families"]["light"]
        x, y, w, h = 842.0, SLIDE_H - 18.0 - 14.4, 100.0, 14.4
        color = c["ink"]
    else:
        size = st["size"]
        x, y, w, h = G["page_box"]
        color = c["on-band"]
    # Literal "n / N": body pages only (cover, toc and closing excluded). firstSlideNum fields are
    # ignored by LibreOffice, so a field would disagree between the render check and PowerPoint.
    rp = run_props(size, color, tf)
    inner = f"<a:r>{rp}<a:t>{index} / {total}</a:t></a:r>"
    para = para_xml(inner, size, color, tf, algn="r", lh=1.2 if not contest else None)
    if not contest:
        w = G["x_right_edge"] - x          # text ends at the right content edge x 942
    shapes.text("ds:page-number", x, y, w, h, [para], anchor="ctr" if not contest else "b")


# ---------------------------------------------------------------- functions: slides
def build_layouts(c):
    """Bands, panels and sidebar background live in layouts, never on slides."""
    def bands():
        s = Shapes()
        s.rect("ds:band-top", 0, 0, SLIDE_W, G["band_top_h"], c["band"])
        s.rect("ds:band-bottom", 0, G["band_bottom_y"], SLIDE_W, SLIDE_H - G["band_bottom_y"], c["band"])
        return s
    cover = Shapes()
    cover.rect("ds:cover-panel", 0, 0, G["cover_panel_w"], SLIDE_H, c["band"])
    contest = Shapes()
    contest.rect("ds:sidebar", 0, 0, G["sidebar_w"], SLIDE_H, c["sidebar-bg"])
    return [("Cover", cover), ("Content", bands()), ("Contest", contest), ("Closing", bands())]


def build_cover(tokens, c, cover):
    s = Shapes()
    tw = G["cover_panel_w"] - 64.5 - 30.0
    st = tokens["styles"]
    s.text("ds:cover-chapter", 64.5, 114.5, tw, line_height(st["cover-chapter"]["size"], st["cover-chapter"]["lh"]),
           [styled_para(tokens, c, "cover-chapter", cover.get("chapter", ""), accent=False, color=c["on-band"])])
    title = cover.get("title", "")
    tl = count_lines(title, st["cover-title"]["size"], tw)
    s.text("ds:cover-title", 64.5, 222.0, tw, tl * line_height(st["cover-title"]["size"], st["cover-title"]["lh"]),
           [styled_para(tokens, c, "cover-title", title, accent=False, color=c["on-band"])])
    toc = cover.get("toc", [])
    toc_lines = sum(count_lines(t, st["cover-toc"]["size"], tw) for t in toc)
    toc_h = toc_lines * line_height(st["cover-toc"]["size"], st["cover-toc"]["lh"])
    if toc:
        s.text("ds:cover-toc", 64.5, 310.7, tw, toc_h,
               [styled_para(tokens, c, "cover-toc", t, accent=False, color=c["on-band"]) for t in toc])
    for name, y, h, key in (("ds:cover-date", 204.2, 24.0, "date"), ("ds:cover-name", 249.6, 48.0, "name"),
                            ("ds:cover-lab", 319.0, 16.8, "lab")):
        if cover.get(key):
            style = name.replace("ds:", "")
            s.text(name, 520.0, y, 400.0, h,
                   [styled_para(tokens, c, style, cover[key], algn="ctr", accent=False)], anchor="t")
    warnings = []
    if tl > 2:
        warnings.append(f"cover title wraps to {tl} lines (limit 2): shorten the title")
    if len(toc) > 5 and not cover.get("allow_toc_over_5"):
        warnings.append(f"cover toc has {len(toc)} items (default limit 5)")
    if 310.7 + toc_h > SLIDE_H - 30:
        warnings.append(f"cover toc bottom {310.7 + toc_h:.1f} exceeds 510: merge or shorten items")
    return s, warnings


def build_closing(tokens, c):
    s = Shapes()
    st = tokens["styles"]["closing"]
    h = 2 * line_height(st["size"], st["lh"])
    s.text("ds:closing", 18.0, 169.4, SLIDE_W - 36.0, h,
           [styled_para(tokens, c, "closing", "THANK", algn="ctr", accent=False),
            styled_para(tokens, c, "closing", "YOU", algn="ctr", accent=False)])
    return s


def table_cell(tokens, c, text, fill, left_line, right_line):
    st = tokens["styles"]["table-cell"]
    tf = face(tokens, "table-cell")
    inner = runs_xml(text, st["size"], c["ink"], tf)
    p = para_xml(inner, st["size"], c["ink"], tf, algn="ctr", lh=st["lh"])
    rule = f'<a:solidFill><a:srgbClr val="{c["table-rule"]}"/></a:solidFill>'
    ln = lambda tag, on: (f'<a:{tag} w="{emu(1.0)}">{rule}</a:{tag}>' if on
                          else f'<a:{tag} w="0"><a:noFill/></a:{tag}>')
    return (f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{p}</a:txBody>'
            f'<a:tcPr marL="{emu(7.2)}" marR="{emu(7.2)}" marT="{emu(3.6)}" marB="{emu(3.6)}" anchor="ctr">'
            f'{ln("lnL", left_line)}{ln("lnR", right_line)}{ln("lnT", True)}{ln("lnB", True)}{solid(fill)}</a:tcPr></a:tc>')


def build_toc_slide(tokens, c, toc_rows):
    s = Shapes()
    st = tokens["styles"]["section-title"]
    s.text("ds:section-title", G["x_title"], G["y_title"], G["x_right_edge"] - G["x_title"],
           line_height(st["size"], st["lh"]),
           [styled_para(tokens, c, "section-title", "목차", accent=False, color=c["on-band"])])
    header = ["절 번호", "절 이름", "주요 내용", "쪽 범위"]
    x, w = 68.0, 824.0
    first = 105.0
    cols = [first] + [(w - first) / 3.0] * 3
    head_h, row_h = 25.0, 45.0
    rows_xml = []
    for r, row in enumerate([header] + toc_rows):
        fill = c["table-head"] if r == 0 else c["surface"]
        cells = "".join(table_cell(tokens, c, str(v), fill, i > 0, i < 3) for i, v in enumerate(row))
        rows_xml.append(f'<a:tr h="{emu(head_h if r == 0 else row_h)}">{cells}</a:tr>')
    total_h = head_h + row_h * len(toc_rows)
    grid = "".join(f'<a:gridCol w="{emu(cw)}"/>' for cw in cols)
    y = G["y_sub"]
    s.raw(f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{s._id()}" name="ds:toc-table"/>'
          f'<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
          f'<p:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/><a:ext cx="{emu(w)}" cy="{emu(total_h)}"/></p:xfrm>'
          f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
          f'<a:tbl><a:tblPr firstRow="1"/><a:tblGrid>{grid}</a:tblGrid>{"".join(rows_xml)}</a:tbl>'
          f'</a:graphicData></a:graphic></p:graphicFrame>')
    warnings = []
    if y + total_h > G["foot_bottom"]:
        warnings.append("toc table exceeds y 510: shorten rows or merge sections")
    return s, warnings


def visual_area(arch, body_bottom, body_y, zone_top):
    lim = zone_top - G["gap_block"]
    if arch in ("R1", "R5"):
        top = body_bottom + G["gap_block"]
        return {"x": 41.2, "y": round(top, 1), "w": 900.8, "h": round(lim - top, 1),
                "rule": "table x 68~100 w 733~824 / figure centre x 470~490, centred vertically in this area"}
    if arch == "R2":
        return {"x": 480.0, "y": 108.6, "w": 462.0, "h": round(lim - 108.6, 1), "rule": "code block w 454~462"}
    if arch == "R3":
        return {"x": 44.4, "y": 124.6, "w": 495.0, "h": round(lim - 124.6, 1),
                "rule": "code block w 482~507; small table/figure under the description at x 580"}
    if arch == "R4":
        return {"x": 548.0, "y": round(body_y, 1), "w": 394.0, "h": round(lim - body_y, 1),
                "rule": "figure w 160~380, top aligned with body top"}
    if arch == "R6":
        return {"x": 30.0, "y": 109.0, "w": 912.0, "h": round(lim - 109.0, 1),
                "rule": "one output or 2~4 captures of height 352"}
    return None


def build_content(tokens, c, sd, index, total):
    s = Shapes()
    arch = sd.get("archetype", "R1").upper()
    bx, bw = ARCHETYPE_BODY.get(arch, ARCHETYPE_BODY["R1"])
    st = tokens["styles"]
    s.text("ds:section-title", G["x_title"], G["y_title"], G["x_right_edge"] - G["x_title"],
           line_height(st["section-title"]["size"], st["section-title"]["lh"]),
           [styled_para(tokens, c, "section-title", sd.get("section", ""), accent=False, color=c["on-band"])])
    zone_top = bottom_zone(s, tokens, c, sd.get("footnotes", []), sd.get("ref"),
                           G["foot_x"], G["foot_w"], G["foot_bottom"])
    warnings, areas = [], []
    y = G["y_sub"]
    body_y = G["y_body"]
    bottom = y
    blocks = sd.get("blocks", [])
    for bi, blk in enumerate(blocks):
        width = float(blk.get("width", bw))
        if arch == "R4":
            width = min(max(width, 494.0), 645.0)
        if blk.get("subheading"):
            sh = line_height(st["subheading"]["size"], st["subheading"]["lh"])
            sub_right = 470.0 if arch == "R2" else G["x_right_edge"]   # R2: code column starts at x 480
            s.text(f"ds:subheading-{bi + 1}", G["x_sub"], y, sub_right - G["x_sub"], sh,
                   [styled_para(tokens, c, "subheading", "❖ " + blk["subheading"], accent=False)])
            body_y = y + G["sub_to_body"]
            bottom = y + sh
        else:
            body_y = y if bi > 0 else G["y_body"]
        if arch == "R3" and bi == 0:
            body_y = max(body_y, 124.6)
        paras = blk.get("paragraphs", [])
        if paras:
            xmls, h = body_paragraphs(tokens, c, paras, width)
            s.text(f"ds:body-{bi + 1}", bx, body_y, width, h, xmls)
            bottom = body_y + h
        if blk.get("reserve_h"):
            top = bottom + G["gap_block"]
            areas.append({"block": bi + 1, "x": 41.2, "y": round(top, 1), "w": 900.8, "h": float(blk["reserve_h"])})
            bottom = top + float(blk["reserve_h"])
        y = bottom + G["gap_block"]
    if bottom > zone_top - G["gap_block"]:
        warnings.append(f"text bottom {bottom:.1f} > footnote zone top {zone_top:.1f} - 20: compress sentences or split the slide")
    if arch not in ("R5",) or not areas:
        va = visual_area(arch, bottom, G["y_body"], zone_top)
        if va:
            areas.append(va)
    for a in areas:
        if a.get("h", 0) < 40:
            warnings.append(f"visual area height {a.get('h')} pt is too small: shorten text or split")
    page_number(s, tokens, c, index, total)
    return s, {"text_bottom": round(bottom, 1), "zone_top": round(zone_top, 1), "visual_areas": areas}, warnings


def build_contest(tokens, c, sd, index, total):
    s = Shapes()
    st = tokens["styles"]
    sw = G["sidebar_w"]
    if sd.get("logo_text"):
        s.text("ds:sidebar-logo", 0, 28.8, sw, 28.8,
               [para_xml(runs_xml(sd["logo_text"], 24, c["band"], face(tokens, "body")), 24, c["band"],
                         face(tokens, "body"), algn="ctr")])
    menu = sd.get("menu", [])
    current = int(sd.get("current", 1))
    warnings = []
    if len(menu) > 7:
        warnings.append(f"sidebar menu has {len(menu)} items (max 7)")
    for i, item in enumerate(menu[:7]):
        y = 70.0 + 58.0 * i
        on = (i + 1 == current)
        if on:
            s.rect("ds:sidebar-current", 0, y, sw, 58.0, c["band"])
            s.triangle_left("ds:sidebar-pointer", 124.2, y + (58.0 - 24.1) / 2, 25.3, 24.1, c["surface"])
        color = c["on-band"] if on else c["ink"]
        s.text(f"ds:sidebar-item-{i + 1}", 0, y, 124.2, 58.0,
               [para_xml(runs_xml(item, 14, color, face(tokens, "body")), 14, color, face(tokens, "body"), algn="ctr")],
               anchor="ctr")
        if len(strip_markup(item).replace(" ", "")) > 8:
            warnings.append(f"menu item '{item}' is long: keep '번호. 절 이름' within 6 Hangul characters")
    s.text("ds:contest-title", 180.0, 41.2, 762.0, 43.2,
           [para_xml(runs_xml(sd.get("title", ""), 36, c["ink"], face(tokens, "body")), 36, c["ink"],
                     face(tokens, "body"), lh=1.2)])
    s.line("ds:contest-rule", 180.0, 102.9, 765.4, c["ink"], 1.0)
    zone_top = bottom_zone(s, tokens, c, sd.get("footnotes", []), sd.get("ref"), 180.0, 762.0, 500.0,
                           ref_x=145.4, ref_w=684.0)
    if sd.get("ref") and not sd.get("footnotes"):
        zone_top = 500.0
    y, bottom = G["y_body"], G["y_body"]
    areas = []
    for bi, blk in enumerate(sd.get("blocks", [])):
        if blk.get("subheading"):
            sh = line_height(st["subheading"]["size"], st["subheading"]["lh"])
            s.text(f"ds:subheading-{bi + 1}", 180.0, y, 762.0, sh,
                   [styled_para(tokens, c, "subheading", "❖ " + blk["subheading"], accent=False)])
            body_y = y + G["sub_to_body"]
            bottom = y + sh
        else:
            body_y = y
        if blk.get("paragraphs"):
            xmls, h = body_paragraphs(tokens, c, blk["paragraphs"], float(blk.get("width", 762.0)))
            s.text(f"ds:body-{bi + 1}", 180.0, body_y, float(blk.get("width", 762.0)), h, xmls)
            bottom = body_y + h
        if blk.get("reserve_h"):
            top = bottom + G["gap_block"]
            areas.append({"block": bi + 1, "x": 180.0, "y": round(top, 1), "w": 762.0, "h": float(blk["reserve_h"])})
            bottom = top + float(blk["reserve_h"])
        y = bottom + G["gap_block"]
    if not areas:
        top = bottom + G["gap_block"]
        areas.append({"x": 180.0, "y": round(top, 1), "w": 762.0, "h": round(zone_top - G["gap_block"] - top, 1)})
    if bottom > zone_top - G["gap_block"]:
        warnings.append(f"text bottom {bottom:.1f} > zone top {zone_top:.1f} - 20: compress or split")
    page_number(s, tokens, c, index, total, contest=True)
    return s, {"text_bottom": round(bottom, 1), "zone_top": round(zone_top, 1), "visual_areas": areas}, warnings


# ---------------------------------------------------------------- functions: package parts
def slide_xml(shapes):
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld {NS}><p:cSld>{shapes.tree()}</p:cSld>'
            '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>')


def layout_xml(name, shapes):
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout {NS} preserve="1" userDrawn="1">'
            f'<p:cSld name="{escape(name)}">{shapes.tree()}</p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>')


def master_xml(n_layouts, body_face, size_title=3200, size_body=1400):
    ids = "".join(f'<p:sldLayoutId id="{2147483649 + i}" r:id="rId{i + 1}"/>' for i in range(n_layouts))
    lvl = lambda sz: (f'<a:lvl1pPr><a:defRPr sz="{sz}"><a:latin typeface="{escape(body_face)}"/>'
                      f'<a:ea typeface="{escape(body_face)}"/></a:defRPr></a:lvl1pPr>')
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster {NS}><p:cSld>'
            '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            f'{Shapes().tree()}</p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" '
            'accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            f'<p:sldLayoutIdLst>{ids}</p:sldLayoutIdLst>'
            f'<p:txStyles><p:titleStyle>{lvl(size_title)}</p:titleStyle><p:bodyStyle>{lvl(size_body)}</p:bodyStyle>'
            f'<p:otherStyle>{lvl(size_body)}</p:otherStyle></p:txStyles></p:sldMaster>')


def theme_xml(c, body_face, light_face):
    clr = lambda tag, v: f"<a:{tag}><a:srgbClr val=\"{v}\"/></a:{tag}>"
    scheme = (clr("dk1", "000000") + clr("lt1", "FFFFFF") + clr("dk2", c["band"]) + clr("lt2", c["band-tint"])
              + clr("accent1", c["accent"]) + clr("accent2", c["chart-1"]) + clr("accent3", c["chart-2"])
              + clr("accent4", c["chart-3"]) + clr("accent5", c["chart-4"]) + clr("accent6", c["chart-neutral"])
              + clr("hlink", c["chart-1"]) + clr("folHlink", c["chart-4"]))
    font = lambda tag, f: (f'<a:{tag}><a:latin typeface="{escape(f)}"/><a:ea typeface="{escape(f)}"/>'
                           f'<a:cs typeface="{escape(f)}"/></a:{tag}>')
    fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
    ln = '<a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln>'
    eff = "<a:effectStyle><a:effectLst/></a:effectStyle>"
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="design-system">'
            f'<a:themeElements><a:clrScheme name="design-system">{scheme}</a:clrScheme>'
            f'<a:fontScheme name="design-system">{font("majorFont", body_face)}{font("minorFont", body_face)}</a:fontScheme>'
            f'<a:fmtScheme name="design-system"><a:fillStyleLst>{fill * 3}</a:fillStyleLst>'
            f'<a:lnStyleLst>{ln * 3}</a:lnStyleLst><a:effectStyleLst>{eff * 3}</a:effectStyleLst>'
            f'<a:bgFillStyleLst>{fill * 3}</a:bgFillStyleLst></a:fmtScheme></a:themeElements>'
            '<a:objectDefaults/><a:extraClrSchemeLst/></a:theme>')


def rels_xml(items):
    body = "".join(f'<Relationship Id="{rid}" Type="{REL_NS}/{typ}" Target="{tgt}"/>' for rid, typ, tgt in items)
    return f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{PKG_REL_NS}">{body}</Relationships>'


def write_package(out, c, tokens, layouts, slides):
    body_face = tokens["families"]["body"]
    files = {}
    n_l, n_s = len(layouts), len(slides)
    ov = [("/ppt/presentation.xml", f"{CT}.presentation.main+xml"),
          ("/ppt/slideMasters/slideMaster1.xml", f"{CT}.slideMaster+xml"),
          ("/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"),
          ("/ppt/presProps.xml", f"{CT}.presProps+xml"), ("/ppt/viewProps.xml", f"{CT}.viewProps+xml"),
          ("/ppt/tableStyles.xml", f"{CT}.tableStyles+xml"),
          ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
          ("/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml")]
    ov += [(f"/ppt/slideLayouts/slideLayout{i + 1}.xml", f"{CT}.slideLayout+xml") for i in range(n_l)]
    ov += [(f"/ppt/slides/slide{i + 1}.xml", f"{CT}.slide+xml") for i in range(n_s)]
    files["[Content_Types].xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Default Extension="png" ContentType="image/png"/><Default Extension="jpeg" ContentType="image/jpeg"/>'
        + "".join(f'<Override PartName="{p}" ContentType="{t}"/>' for p, t in ov) + "</Types>")
    files["_rels/.rels"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="{PKG_REL_NS}">'
        f'<Relationship Id="rId1" Type="{REL_NS}/officeDocument" Target="ppt/presentation.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        f'<Relationship Id="rId3" Type="{REL_NS}/extended-properties" Target="docProps/app.xml"/></Relationships>')
    files["docProps/core.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties '
        'xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title>presentation</dc:title></cp:coreProperties>')
    files["docProps/app.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties '
        'xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        f'<Application>design-system-skill</Application><Slides>{n_s}</Slides></Properties>')
    pres_rels = [("rId1", "slideMaster", "slideMasters/slideMaster1.xml")]
    pres_rels += [(f"rId{i + 2}", "slide", f"slides/slide{i + 1}.xml") for i in range(n_s)]
    k = n_s + 2
    pres_rels += [(f"rId{k}", "presProps", "presProps.xml"), (f"rId{k + 1}", "viewProps", "viewProps.xml"),
                  (f"rId{k + 2}", "theme", "theme/theme1.xml"), (f"rId{k + 3}", "tableStyles", "tableStyles.xml")]
    files["ppt/_rels/presentation.xml.rels"] = rels_xml(pres_rels)
    sld_ids = "".join(f'<p:sldId id="{256 + i}" r:id="rId{i + 2}"/>' for i in range(n_s))
    files["ppt/presentation.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation {NS} '
        'saveSubsetFonts="1">'
        '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
        f'<p:sldIdLst>{sld_ids}</p:sldIdLst><p:sldSz cx="{emu(SLIDE_W)}" cy="{emu(SLIDE_H)}"/>'
        '<p:notesSz cx="6858000" cy="9144000"/></p:presentation>')
    files["ppt/presProps.xml"] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr {NS}/>'
    files["ppt/viewProps.xml"] = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr {NS}>'
                                  '<p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr>'
                                  '<p:gridSpacing cx="76200" cy="76200"/></p:viewPr>')
    files["ppt/tableStyles.xml"] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst '
                                    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
                                    'def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>')
    files["ppt/theme/theme1.xml"] = theme_xml(c, body_face, tokens["families"]["light"])
    files["ppt/slideMasters/slideMaster1.xml"] = master_xml(n_l, body_face)
    files["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = rels_xml(
        [(f"rId{i + 1}", "slideLayout", f"../slideLayouts/slideLayout{i + 1}.xml") for i in range(n_l)]
        + [(f"rId{n_l + 1}", "theme", "../theme/theme1.xml")])
    for i, (name, shapes) in enumerate(layouts):
        files[f"ppt/slideLayouts/slideLayout{i + 1}.xml"] = layout_xml(name, shapes)
        files[f"ppt/slideLayouts/_rels/slideLayout{i + 1}.xml.rels"] = rels_xml(
            [("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")])
    for i, (layout_idx, shapes) in enumerate(slides):
        files[f"ppt/slides/slide{i + 1}.xml"] = slide_xml(shapes)
        files[f"ppt/slides/_rels/slide{i + 1}.xml.rels"] = rels_xml(
            [("rId1", "slideLayout", f"../slideLayouts/slideLayout{layout_idx + 1}.xml")])
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", files.pop("[Content_Types].xml"))
        for name, data in files.items():
            z.writestr(name, data)


def build(deck, tokens):
    theme = deck.get("theme", "purple")
    if theme not in tokens["themes"]:
        raise SystemExit(f"unknown theme '{theme}'. choose one of {tokens['themes']}")
    c = theme_colors(tokens, theme)
    body_slides = deck.get("slides", [])
    n_body = len(body_slides)
    toc_rows = deck.get("toc_slide")
    layouts = build_layouts(c)
    slides, report, warnings = [], [], []
    cover, w = build_cover(tokens, c, deck.get("cover", {}))
    slides.append((0, cover))
    report.append({"slide": 1, "kind": "cover"})
    warnings += [f"slide 1: {m}" for m in w]
    if toc_rows:
        toc, w = build_toc_slide(tokens, c, toc_rows)
        slides.append((1, toc))
        report.append({"slide": 2, "kind": "toc"})
        warnings += [f"slide 2: {m}" for m in w]
    for i, sd in enumerate(body_slides):
        num = len(slides) + 1
        if sd.get("layout", "content") == "contest":
            sh, info, w = build_contest(tokens, c, sd, i + 1, n_body)
            slides.append((2, sh))
        else:
            sh, info, w = build_content(tokens, c, sd, i + 1, n_body)
            slides.append((1, sh))
        report.append({"slide": num, "kind": sd.get("layout", "content"), "page": f"{i + 1} / {n_body}",
                       "archetype": sd.get("archetype", "R1") if sd.get("layout", "content") != "contest" else "contest",
                       **info})
        warnings += [f"slide {num}: {m}" for m in w]
    closing = build_closing(tokens, c)
    slides.append((3, closing))
    report.append({"slide": len(slides), "kind": "closing"})
    target = deck.get("target_body_slides")
    if target is not None and int(target) != n_body:
        warnings.append(f"deck has {n_body} body slides but target_body_slides is {target}")
    return c, layouts, slides, report, warnings


# ---------------------------------------------------------------- execution variables
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parser.add_argument("deck", help="deck.json path")
    parser.add_argument("--out", required=True, help="output .pptx path")
    parser.add_argument("--report", help="optional report JSON path (visual areas per slide)")
    parser.add_argument("--tokens", default=str(TOKENS_PATH))
    args = parser.parse_args()

    # ------------------------------------------------------------ execution
    tokens = load_tokens(args.tokens)
    deck = json.loads(Path(args.deck).read_text(encoding="utf-8"))
    c, layouts, slides, report, warnings = build(deck, tokens)
    write_package(args.out, c, tokens, layouts, slides)
    summary = {"out": args.out, "slides": len(slides), "warnings": warnings, "slides_info": report}
    if args.report:
        Path(args.report).write_text(json.dumps(summary, ensure_ascii=False, indent=1), encoding="utf-8")
    print(json.dumps({"out": args.out, "slides": len(slides), "warnings": warnings}, ensure_ascii=False))
    for r in report:
        if r.get("visual_areas"):
            print(f"slide {r['slide']} ({r['page']}, {r['archetype']}): visual areas "
                  + "; ".join(f"x {a['x']} y {a['y']} w {a['w']} h {a['h']}" for a in r["visual_areas"]))
    sys.exit(0)
