#!/usr/bin/env python3
"""Generate assets/js/slides-data.js from the final PPTX.

The website (index.html + assets/css + assets/js) renders every PowerPoint
shape as a positioned element and Morph-animates shared shapes between
slides, mirroring the PPTX Morph transitions. Re-run after editing the deck:

    python presentation/build_site.py [path-to-pptx]
"""
import json, math, os, sys
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC = sys.argv[1] if len(sys.argv) > 1 else os.path.join(
    ROOT, "presentation", "Group8-bda-presentation.pptx")
OUT = os.path.join(ROOT, "assets", "js", "slides-data.js")
SCALE = 120.0  # px per inch -> 1600x900 stage


def color_of(fill):
    try:
        if fill is None or fill.type is None:
            return None
        rgb = fill.fore_color.rgb
        if rgb is None:
            return None
        alpha = 1.0
        srgb = fill._xPr.find(qn('a:solidFill'))
        if srgb is not None:
            clr = srgb.find(qn('a:srgbClr'))
            if clr is not None:
                a = clr.find(qn('a:alpha'))
                if a is not None:
                    alpha = int(a.get('val')) / 100000.0
        r, g, b = (int(str(rgb)[i:i + 2], 16) for i in (0, 2, 4))
        return f"rgba({r},{g},{b},{alpha:.3f})"
    except Exception:
        return None


def line_style(sh):
    try:
        if sh.line is None or sh.line.fill.type is None:
            return None, 0
        c = color_of(sh.line.fill)
        w = (sh.line.width.pt if sh.line.width else 1.0) * SCALE / 72.0
        return c, round(max(1.0, w), 1)
    except Exception:
        return None, 0


prs = Presentation(SRC)
slides = []
for idx, slide in enumerate(prs.slides, 1):
    bg = "#061625"
    try:
        bg = color_of(slide.background.fill) or bg
    except Exception:
        pass
    shapes, title = [], ""
    for sh in slide.shapes:
        x, y = sh.left / 914400 * SCALE, sh.top / 914400 * SCALE
        w, h = sh.width / 914400 * SCALE, sh.height / 914400 * SCALE
        item = {"name": sh.name, "x": round(x, 1), "y": round(y, 1),
                "w": round(w, 1), "h": round(h, 1), "rot": sh.rotation or 0}
        stype = str(sh.shape_type)
        if "CONNECTOR" in stype or "LINE" in stype:
            lc, lw = line_style(sh)
            item.update(kind="line", fill=lc or "#24506e", lw=lw or 2,
                        length=round(math.hypot(w, h), 1))
            ang = math.degrees(math.atan2(h, w))
            xfrm = sh._element.spPr.xfrm if sh._element.spPr is not None else None
            if xfrm is not None and xfrm.get('flipV'):
                ang = -ang
            if xfrm is not None and xfrm.get('flipH'):
                ang = 180 - ang
            item["ang"] = round(ang, 2)
            try:
                dash = sh.line._get_or_add_ln().find(qn('a:prstDash'))
                item["dash"] = bool(dash is not None and dash.get('val') == 'dash')
            except Exception:
                item["dash"] = False
            shapes.append(item)
            continue
        item["kind"] = "shape"
        item["fill"] = color_of(sh.fill) if hasattr(sh, 'fill') else None
        lc, lw = line_style(sh)
        item["border"] = lc
        item["bw"] = lw
        auto = ""
        try:
            auto = str(sh.auto_shape_type)
        except Exception:
            pass
        item["radius"] = "0"
        item["clip"] = None
        if "OVAL" in auto:
            item["radius"] = "50%"
        elif "ROUNDED_RECTANGLE" in auto:
            try:
                item["radius"] = f"{max(6, min(w, h) * float(sh.adjustments[0])):.0f}px"
            except Exception:
                item["radius"] = "12px"
        elif "ISOSCELES_TRIANGLE" in auto:
            item["clip"] = "polygon(50% 0,100% 100%,0 100%)"
            item["border"] = None
        if sh.has_text_frame and sh.text.strip():
            if not title and sh.name == "title":
                title = sh.text.strip()
            paras = []
            for p in sh.text_frame.paragraphs:
                runs = []
                for r in p.runs:
                    f = r.font
                    col = "#f7fafc"
                    try:
                        if f.color and f.color.rgb:
                            col = "#" + str(f.color.rgb).lower()
                    except Exception:
                        pass
                    runs.append({
                        "t": r.text,
                        "size": round((f.size.pt if f.size else 14) * SCALE / 72.0, 1),
                        "color": col, "bold": bool(f.bold),
                        "italic": bool(f.italic),
                        "mono": (f.name or "") == "Consolas"})
                if runs:
                    paras.append({
                        "align": {PP_ALIGN.CENTER: "center",
                                  PP_ALIGN.RIGHT: "right"}.get(p.alignment, "left"),
                        "lh": p.line_spacing or 1.08,
                        "after": round((p.space_after.pt if p.space_after else 4)
                                       * SCALE / 72.0, 1),
                        "runs": runs})
            anchor = str(sh.text_frame.vertical_anchor or "")
            item["paras"] = paras
            item["middle"] = "MIDDLE" in anchor
        shapes.append(item)
    note = ""
    if slide.has_notes_slide:
        note = slide.notes_slide.notes_text_frame.text.strip()
    FALLBACK_TITLES = {1: "Why do customers quietly leave?",
                       14: "Conclusion: Predict early. Fix service. Keep customers.",
                       15: "Thank you + Sources and case studies"}
    if not title:
        title = FALLBACK_TITLES.get(idx, "")
    slides.append({"bg": bg, "title": title or f"Slide {idx}",
                   "notes": note, "shapes": shapes})

os.makedirs(os.path.dirname(OUT), exist_ok=True)
with open(OUT, "w", encoding="utf-8") as f:
    f.write("/* Generated by presentation/build_site.py from the PPTX. Do not edit by hand. */\n")
    f.write("window.SLIDES = ")
    json.dump(slides, f, ensure_ascii=False, separators=(",", ":"))
    f.write(";\n")
print(OUT, os.path.getsize(OUT), "bytes,", len(slides), "slides")
