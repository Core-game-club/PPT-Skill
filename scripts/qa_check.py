#!/usr/bin/env python3
"""Check a finished deck against the computable rules of the design system.

Only failures are printed, one line each, so the agent reads a few lines
instead of slide XML. Rules that need eyes (focal point, balance, wrapping
with the real font) stay with the rendered review (references/qa.md).

Usage:
    python3 scripts/qa_check.py deck.pptx [--render OUTDIR]

--render converts the deck with LibreOffice (soffice) and pdftoppm into
OUTDIR/slide-N.png for visual review. Those PNGs are review material only
and never go into the deck.
"""

# ---------------------------------------------------------------- imports
import argparse
import re
import shutil
import subprocess
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

# ---------------------------------------------------------------- globals
EMU_PER_PT = 12700
SLIDE_W, SLIDE_H = 960.0, 540.0
RIGHT_EDGE = 942.0
BAND_BOTTOM_Y = 511.2
GAP_BLOCK = 20.0
NSMAP = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
A = "{%s}" % NSMAP["a"]
P = "{%s}" % NSMAP["p"]
R = "{%s}" % NSMAP["r"]
FRAME_FIXED = ("ds:band", "ds:cover-panel", "ds:sidebar", "ds:page-number", "ds:contest-rule")
BODY_FACE_HINT = "Bold"
LIGHT_FACE_HINT = "Light"
CODE_FACES = ("Consolas", "D2Coding")
FIGURE_FACES = ("Times New Roman", "Times", "Cambria Math", "Cambria")
STARTER_WORDS = ("따라서", "결과적으로", "그러나", "다만", "반면", "한편")
BANNED = ("이를 ", "이러한", "이와 같은", "해당 ", "위의 ", "아래 표", "다음과 같이", "아래와 같이", "오른쪽 그림",
          "왼쪽 그림", "볼 수 있음", "확인할 수 있음", "이번 장에서는", "살펴봄", "살펴본다", "뛰어난", "획기적인",
          "강력한", "->", "<-", "%p", "퍼센트")
LEFTOVER = ("TODO", "lorem", "Lorem", "xxx", "XXX", "[[", "]]", "<설명>", "자리표시")


# ---------------------------------------------------------------- functions: geometry and colour
def pt(v):
    return int(v) / EMU_PER_PT


def luminance(hex6):
    def ch(v):
        v = v / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4
    r, g, b = (int(hex6[i:i + 2], 16) for i in (0, 2, 4))
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def contrast(c1, c2):
    l1, l2 = sorted((luminance(c1), luminance(c2)), reverse=True)
    return (l1 + 0.05) / (l2 + 0.05)


def intersect(a, b):
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(w, 0) * max(h, 0)


def contains(outer, inner, tol=0.5):
    return (outer[0] - tol <= inner[0] and outer[1] - tol <= inner[1]
            and inner[0] + inner[2] <= outer[0] + outer[2] + tol
            and inner[1] + inner[3] <= outer[1] + outer[3] + tol)


# ---------------------------------------------------------------- functions: xml reading
def shape_records(tree_el, offset=(0.0, 0.0, 1.0, 1.0)):
    """Yield dicts for shapes in z-order, resolving one level of group transforms."""
    ox, oy, sx, sy = offset
    for el in tree_el:
        tag = el.tag.split("}")[1]
        if tag == "grpSp":
            gx = el.find(f"{P}grpSpPr/{A}xfrm")
            if gx is None:
                continue
            off, ext = gx.find(f"{A}off"), gx.find(f"{A}ext")
            choff, chext = gx.find(f"{A}chOff"), gx.find(f"{A}chExt")
            kx = (pt(ext.get("cx")) / pt(chext.get("cx"))) if chext is not None and int(chext.get("cx")) else 1.0
            ky = (pt(ext.get("cy")) / pt(chext.get("cy"))) if chext is not None and int(chext.get("cy")) else 1.0
            nx = ox + sx * (pt(off.get("x")) - (pt(choff.get("x")) * kx if choff is not None else 0))
            ny = oy + sy * (pt(off.get("y")) - (pt(choff.get("y")) * ky if choff is not None else 0))
            yield from shape_records(el, (nx, ny, sx * kx, sy * ky))
            continue
        if tag not in ("sp", "pic", "graphicFrame", "cxnSp"):
            continue
        nv = el.find(f".//{P}cNvPr")
        name = nv.get("name", "") if nv is not None else ""
        descr = nv.get("descr", "") if nv is not None else ""
        xf = el.find(f"{P}spPr/{A}xfrm") if tag != "graphicFrame" else el.find(f"{P}xfrm")
        if xf is None:
            continue
        off, ext = xf.find(f"{A}off"), xf.find(f"{A}ext")
        box = (ox + sx * pt(off.get("x")), oy + sy * pt(off.get("y")), sx * pt(ext.get("cx")), sy * pt(ext.get("cy")))
        fill = None
        sf = el.find(f"{P}spPr/{A}solidFill/{A}srgbClr")
        if sf is not None:
            fill = sf.get("val").upper()
        yield {"tag": tag, "name": name, "descr": descr, "box": box, "fill": fill, "el": el}


def runs_of(el):
    for p in el.iter(f"{A}p"):
        runs = []
        for r in p:
            if r.tag not in (f"{A}r", f"{A}fld"):
                continue
            rpr = r.find(f"{A}rPr")
            t = r.find(f"{A}t")
            size = int(rpr.get("sz")) / 100 if rpr is not None and rpr.get("sz") else None
            bold = rpr is not None and rpr.get("b") == "1"
            col = rpr.find(f"{A}solidFill/{A}srgbClr") if rpr is not None else None
            lat = rpr.find(f"{A}latin") if rpr is not None else None
            runs.append({"text": t.text or "" if t is not None else "", "size": size, "bold": bold,
                         "color": col.get("val").upper() if col is not None else None,
                         "face": lat.get("typeface") if lat is not None else ""})
        yield p, runs


def read_part(z, name):
    return ET.fromstring(z.read(name))


def rel_target(z, part, rel_type):
    rels = f"{Path(part).parent.as_posix()}/_rels/{Path(part).name}.rels"
    try:
        root = ET.fromstring(z.read(rels))
    except KeyError:
        return []
    return [normalize(f"{Path(part).parent.as_posix()}/{rel.get('Target')}")
            for rel in root if rel.get("Type", "").endswith("/" + rel_type)]


def normalize(path):
    parts = []
    for seg in path.split("/"):
        if seg == "..":
            parts.pop()
        elif seg and seg != ".":
            parts.append(seg)
    return "/".join(parts)


def slide_order(z):
    pres = read_part(z, "ppt/presentation.xml")
    rels = ET.fromstring(z.read("ppt/_rels/presentation.xml.rels"))
    rmap = {r.get("Id"): normalize("ppt/" + r.get("Target")) for r in rels}
    return [rmap[s.get(f"{R}id")] for s in pres.find(f"{P}sldIdLst")]


def theme_palette(z):
    th = read_part(z, "ppt/theme/theme1.xml")
    cs = th.find(f".//{A}clrScheme")
    get = lambda tag: cs.find(f"{A}{tag}/{A}srgbClr").get("val").upper()
    return {"band": get("dk2"), "accent": get("accent1")}


# ---------------------------------------------------------------- functions: checks
def check_slide(num, n_slides, slide_el, layout_shapes, layout_name, palette, issues):
    tree = slide_el.find(f"{P}cSld/{P}spTree")
    shapes = list(shape_records(tree))
    kind = layout_name.lower()
    add = lambda rule, msg: issues.append(f"slide {num} | {rule} | {msg}")

    # pictures
    for s in shapes:
        if s["tag"] == "pic":
            if num == 1:
                add("cover-image", f"'{s['name']}' : the cover slide takes no images")
            elif not (s["name"].startswith("ext:") or s["descr"].startswith("ext:")):
                add("self-made-image", f"'{s['name']}' : pictures are for external images only "
                    "(name them 'ext:<source>'); draw own figures with native shapes")

    # bounds
    for s in shapes:
        if s["name"].startswith(FRAME_FIXED):
            continue
        x, y, w, h = s["box"]
        if x + w > RIGHT_EDGE + 0.5 and kind != "cover":
            add("right-edge", f"'{s['name']}' right {x + w:.1f} > 942")
        if kind in ("content",) and y + h > BAND_BOTTOM_Y + 0.1:
            add("bottom-band", f"'{s['name']}' bottom {y + h:.1f} enters the bottom band (511.2)")
        if x < -0.1 or y < -0.1 or x + w > SLIDE_W + 0.1 or y + h > SLIDE_H + 0.1:
            add("off-slide", f"'{s['name']}' leaves the slide")

    # overlaps between content blocks (containment = intended composition; connectors excluded)
    blocks = [s for s in shapes if s["tag"] != "cxnSp" and not s["name"].startswith(FRAME_FIXED)
              and not s["name"].startswith(("ds:sidebar", "ds:section-title", "ds:contest-title"))]
    for i in range(len(blocks)):
        for j in range(i + 1, len(blocks)):
            a, b = blocks[i]["box"], blocks[j]["box"]
            area = intersect(a, b)
            if area > 1.0 and not contains(a, b) and not contains(b, a):
                add("overlap", f"'{blocks[i]['name']}' × '{blocks[j]['name']}' share {area:.0f} pt²")

    # gap between frame text and added visual blocks
    texts = [s for s in shapes if s["name"].startswith(("ds:body", "ds:subheading", "ds:footnote", "ds:ref"))]
    visuals = [s for s in shapes if not s["name"].startswith("ds:") and s["tag"] != "cxnSp"]
    for t in texts:
        tx, ty, tw, th = t["box"]
        for v in visuals:
            vx, vy, vw, vh = v["box"]
            if min(tx + tw, vx + vw) - max(tx, vx) <= 0:
                continue
            if t["name"].startswith(("ds:footnote", "ds:ref")):
                gap = ty - (vy + vh)
            else:
                gap = vy - (ty + th)
            if 0 <= gap < GAP_BLOCK - 0.5 and not v["name"].startswith("caption"):
                add("gap", f"'{t['name']}' and '{v['name']}' are {gap:.1f} pt apart (min 20)")

    # text rules
    accent_paras, body_paras, body_sizes = 0, 0, set()
    bg_for = lambda box: background(box, shapes, layout_shapes)
    for s in shapes:
        if s["tag"] not in ("sp", "graphicFrame"):
            continue
        is_code = False
        for p, runs in runs_of(s["el"]):
            text = "".join(r["text"] for r in runs).strip()
            if not text:
                continue
            faces = {r["face"] for r in runs}
            is_code = any(f in CODE_FACES for f in faces)
            for r in runs:
                if r["size"] is None:
                    continue
                if r["size"] <= 1.0:
                    add("residual-text", f"'{s['name']}' has {r['size']}pt text '{r['text'][:20]}'")
                    continue
                f = r["face"] or ""
                if f in FIGURE_FACES:
                    if r["size"] < 9:
                        add("min-size", f"'{s['name']}' figure label {r['size']}pt < 9")
                elif f in CODE_FACES:
                    if r["size"] < 10.5 and r["text"].strip():
                        add("min-size", f"'{s['name']}' code {r['size']}pt < 10.5")
                elif LIGHT_FACE_HINT in f:
                    if r["size"] < 10:
                        add("min-size", f"'{s['name']}' light text {r['size']}pt < 10")
                elif r["size"] < 14 and r["text"].strip():
                    add("min-size", f"'{s['name']}' bold-face text {r['size']}pt < 14 (use the Light face for 12pt and below)")
                if r["bold"] and f not in CODE_FACES and s["tag"] == "sp":
                    add("bold", f"'{s['name']}' uses bold: emphasis is the accent colour only")
                if r["color"] and r["text"].strip():
                    bg = s["fill"] or bg_for(s["box"])
                    ratio = contrast(r["color"], bg)
                    need = 3.0 if r["size"] >= 24 else 4.5
                    if ratio < need - 0.01 and not is_code:
                        add("contrast", f"'{s['name']}' {r['color']} on {bg} = {ratio:.2f} < {need}")
            if s["name"].startswith("ds:body"):
                body_paras += 1
                if any(r["color"] == palette["accent"] for r in runs if r["text"].strip()):
                    accent_paras += 1
                body_sizes.update(r["size"] for r in runs if r["size"])
            if num > 1 and not is_code and kind != "closing":
                for word in STARTER_WORDS:
                    if text.startswith(word):
                        add("starter-word", f"'{s['name']}' paragraph starts with '{word}'")
                for word in BANNED:
                    if word in text:
                        add("banned-phrase", f"'{s['name']}' contains '{word.strip()}': {text[:30]}")
                if text.endswith(".") and not re.search(r"(\d\.|et al\.|[A-Z][a-z]{0,3}\.)$", text) \
                        and not s["name"].startswith(("ds:ref",)):
                    add("period", f"'{s['name']}' paragraph ends with a period: {text[-20:]}")
            for word in LEFTOVER:
                if word in text:
                    add("leftover", f"'{s['name']}' contains '{word}'")
    if body_paras and accent_paras / body_paras > 0.35:
        add("accent-density", f"{accent_paras}/{body_paras} body paragraphs emphasised (> 35%)")
    if len(body_sizes) > 1:
        add("body-size", f"body text uses {sorted(body_sizes)} pt; one size per slide")

    # forbidden dynamics
    xml = ET.tostring(slide_el, encoding="unicode")
    if "transition" in xml or "<p:timing" in xml or "}timing" in xml:
        add("dynamics", "transition or animation present")
    if "hlinkClick" in xml:
        add("dynamics", "hyperlink present")


def background(box, shapes, layout_shapes):
    """Fill of the smallest filled shape under the box centre; white when none."""
    cx, cy = box[0] + box[2] / 2, box[1] + box[3] / 2
    best, best_area = "FFFFFF", None
    for s in list(layout_shapes) + list(shapes):
        if not s["fill"] or s["box"] == box:
            continue
        x, y, w, h = s["box"]
        if x <= cx <= x + w and y <= cy <= y + h:
            area = w * h
            if best_area is None or area <= best_area:
                best, best_area = s["fill"], area
    return best


def check_chart(num, chart_el, issues):
    """Chart text must be chart-label size (10 ~ 12pt); no in-chart title; no 3D."""
    C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
    sizes = [int(e.get("sz")) / 100 for e in chart_el.iter() if e.tag in (f"{A}defRPr", f"{A}rPr") and e.get("sz")]
    if not sizes:
        issues.append(f"slide {num} | chart-text | chart text size unset (default 18pt): set 10 ~ 12pt on axes and labels")
    elif min(sizes) < 10 or max(sizes) > 12:
        issues.append(f"slide {num} | chart-text | chart text {sorted(set(sizes))} pt outside 10 ~ 12")
    title = chart_el.find(f".//{C}chart/{C}title")
    atd = chart_el.find(f".//{C}autoTitleDeleted")
    if title is not None or (atd is not None and atd.get("val") in ("0", "false")):
        issues.append(f"slide {num} | chart-title | title inside the chart: use a caption below")
    if any(e.tag.startswith(C) and e.tag.endswith(("3DChart", "view3D")) for e in chart_el.iter()):
        issues.append(f"slide {num} | chart-3d | 3D chart")


def check_deck(path):
    issues = []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        order = slide_order(z)
        palette = theme_palette(z)
        if any(n.startswith("ppt/notesSlides/") for n in names):
            issues.append("deck | dynamics | speaker notes present")
        for num, part in enumerate(order, 1):
            slide_el = read_part(z, part)
            layouts = rel_target(z, part, "slideLayout")
            layout_shapes, layout_name = [], ""
            if layouts:
                lay = read_part(z, layouts[0])
                layout_name = lay.find(f"{P}cSld").get("name", "")
                layout_shapes = list(shape_records(lay.find(f"{P}cSld/{P}spTree")))
            check_slide(num, len(order), slide_el, layout_shapes, layout_name, palette, issues)
            for chart in rel_target(z, part, "chart"):
                check_chart(num, read_part(z, chart), issues)
        last = read_part(z, order[-1])
        if "THANK" not in ET.tostring(last, encoding="unicode"):
            issues.append(f"slide {len(order)} | closing | last slide is not THANK / YOU")
    return issues, len(order)


def render(path, outdir):
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    pdftoppm = shutil.which("pdftoppm")
    if not soffice:
        print("render skipped: soffice not found (install LibreOffice or review in PowerPoint)")
        return
    out = Path(outdir)
    out.mkdir(parents=True, exist_ok=True)
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out), str(path)],
                   check=True, capture_output=True, timeout=300)
    pdf = out / (Path(path).stem + ".pdf")
    if pdftoppm:
        subprocess.run([pdftoppm, "-r", "80", "-png", str(pdf), str(out / "slide")], check=True, timeout=300)
        print(f"render: {len(list(out.glob('slide-*.png')))} PNG in {out} (review only, never insert into the deck)")
    else:
        print(f"render: {pdf} (pdftoppm not found; read the PDF pages)")


# ---------------------------------------------------------------- execution variables
if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__.split("\n")[0])
    parser.add_argument("deck", help="finished .pptx")
    parser.add_argument("--render", metavar="OUTDIR", help="also render slides to PNG for visual review")
    args = parser.parse_args()

    # ------------------------------------------------------------ execution
    found, n = check_deck(args.deck)
    for line in found:
        print(line)
    print(f"qa_check: {len(found)} issue(s) in {n} slides")
    if args.render:
        render(args.deck, args.render)
    sys.exit(1 if found else 0)
