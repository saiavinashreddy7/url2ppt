"""Template compatibility check: what the app can use from a .pptx template, and what it will draw itself.

check_template(path) returns a report with:
  level      "good" | "warning" | "problem"
  summary    one line for the UI
  details    slide size, theme fonts, layouts and their placeholders
  support    for each slide type: the template layout used, or "drawn on <layout>"
  notes      list of {"level", "text"}
A small sample deck with every slide type is built in the template and checked for shapes that
fall outside the slide, so problems show up before a real run.
"""
import re, tempfile
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import PP_PLACEHOLDER as PH

from . import pptgen

SAMPLE = {"title": "Sample deck", "subtitle": "Template check", "slides": [
    {"type": "section", "title": "Section title", "bullets": ["Short subtitle"]},
    {"type": "bullets", "section": "TOPIC", "title": "A bullet slide", "bullets": ["First point", "Second point", "Third point"],
     "takeaway": "One line to remember"},
    {"type": "two_column", "section": "COMPARE", "title": "Two columns", "left": {"heading": "Left", "bullets": ["a", "b"]},
     "right": {"heading": "Right", "bullets": ["c", "d"]}},
    {"type": "table", "section": "DATA", "title": "A table", "table": {"columns": ["Name", "Value"], "rows": [["a", "1"], ["b", "2"]]}},
    {"type": "chart", "section": "DATA", "title": "A chart", "chart": {"kind": "column", "categories": ["a", "b", "c"],
     "series": [{"name": "v", "values": [1, 2, 3]}]}},
    {"type": "quote", "section": "QUOTE", "title": "A quote", "quote": "Short and clear.", "author": "Someone"}]}


def _ptype(p):
    return str(p.placeholder_format.type).split(".")[-1].split(" ")[0].lower()


def _theme_fonts(prs):
    try:
        theme = next(r.target_part for r in prs.slide_masters[0].part.rels.values() if r.reltype.endswith("/theme"))
        xml = theme.blob.decode("utf-8", "ignore")
        major = re.search(r"<a:majorFont>\s*<a:latin typeface=\"([^\"]*)\"", xml)
        minor = re.search(r"<a:minorFont>\s*<a:latin typeface=\"([^\"]*)\"", xml)
        return {"headings": major.group(1) if major else "?", "body": minor.group(1) if minor else "?"}
    except Exception:
        return {"headings": "?", "body": "?"}


def check_template(path):
    notes = []

    def note(level, text):
        notes.append({"level": level, "text": text})

    try:
        prs = Presentation(str(path))
    except Exception as e:
        # python-pptx says "Package not found at <path>" whether the file is missing or simply is not a
        # .pptx, which reads as wrong when the file is plainly there. Say which it is.
        e = "there is no file at that path" if not Path(path).exists() else \
            "it is not a .pptx file (a .pptx is a zip of XML parts)" if "Package not found" in str(e) else e
        return {"level": "problem", "summary": f"This file cannot be opened as a PowerPoint template ({e}).",
                "details": {}, "support": {}, "notes": [{"level": "problem", "text": str(e)}]}

    W, H = prs.slide_width, prs.slide_height
    ratio = W / H
    aspect = "16:9" if abs(ratio - 16 / 9) < 0.02 else "4:3" if abs(ratio - 4 / 3) < 0.02 else f"{ratio:.2f}:1"
    layouts = [{"name": l.name, "placeholders": [_ptype(p) for p in l.placeholders]} for l in prs.slide_layouts]
    details = {"slide_size": f"{W / 914400:.2f} x {H / 914400:.2f} in ({aspect})", "fonts": _theme_fonts(prs),
               "layouts": layouts, "sample_slides": len(prs.slides)}

    if aspect not in ("16:9", "4:3"):
        note("warning", f"Unusual slide shape ({aspect}). Layout is computed from the size, but check the result.")
    if not any(any(t in ("title", "center_title") for t in l["placeholders"]) for l in layouts):
        note("problem", "No layout has a title placeholder, so slide titles cannot be placed.")

    support = pptgen.layout_support(prs)
    content = support["bullets"]
    report_support = {
        "bullets": f"layout '{content}'",
        "section": f"layout '{support['section']}'" if support["section"] else f"drawn on '{content}'",
        "two_column": f"layout '{support['two_column']}'" if support["two_column"] else f"drawn on '{content}'",
        "table": f"native table on '{content}'", "chart": f"native chart on '{content}'",
        "quote": f"drawn on '{content}'"}
    if not support["section"]:
        note("info", "No Section Header layout: section dividers are drawn with a large centred title.")
    if not support["two_column"]:
        note("info", "No Two Content / Comparison layout: two-column slides are drawn with two text columns.")

    cl = next(l for l in prs.slide_layouts if l.name == content)
    if not any(p.placeholder_format.type in pptgen.BODY_TYPES for p in cl.placeholders):
        note("info", f"'{content}' has no text placeholder: bullets are drawn as text boxes in the theme colours.")
    title_ph = next((p for p in cl.placeholders if p.placeholder_format.type in pptgen.TITLE_TYPES), None)
    if title_ph is not None and title_ph.top is not None and (title_ph.top + title_ph.height) > H * 0.4:
        note("warning", "The title area takes more than 40% of the slide height, so there is little room for content.")
    if not any(p.placeholder_format.type == PH.SLIDE_NUMBER for l in prs.slide_layouts for p in l.placeholders):
        note("info", "No slide-number placeholder in the layouts, so slides are not numbered.")

    if len(prs.slides) == 0:
        note("info", "The template has no slides: the cover is made from its title layout.")
    else:
        first = prs.slides[0]
        if not any(p.placeholder_format.type in pptgen.TITLE_TYPES for p in first.placeholders):
            note("warning", "The first slide has no title placeholder: the deck title goes into its first text box.")
        if len(prs.slides) > 1:
            note("info", f"The template's first slide becomes the cover; its other {len(prs.slides) - 1} sample slide(s) are removed.")

    # build a sample deck in the template and look for shapes outside the slide
    try:
        from . import qa
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "sample.pptx"
            pptgen.build_ppt(SAMPLE, {}, str(path), out, agenda=False)
            data = qa._measure_estimate(str(out))
            bad = [p for p in qa.find_problems(data, str(out)) if p["kind"] == "outside"]
            if bad:
                note("warning", f"In a sample deck, {len(bad)} shape(s) fell outside the slide.")
            sample = Presentation(str(out))
            content_slide = next((sl for sl in sample.slides if sl.slide_layout.name == content), None)
            if content_slide is not None:
                l, t, r, b, avoided = pptgen.template_frame(content_slide, W, H)
                details["content_area"] = {"left": round(l / W * 100), "top": round(t / H * 100),
                                           "right": round(r / W * 100), "bottom": round(b / H * 100)}
                where = (f"Drawn content uses {round(l / W * 100)}-{round(r / W * 100)}% of the width and "
                         f"{round(t / H * 100)}-{round(b / H * 100)}% of the height")
                if avoided:
                    names = ", ".join(dict.fromkeys(avoided))
                    note("info", f"{where}, keeping clear of the template's own shapes: {names}.")
                else:
                    note("info", f"{where}.")
    except Exception as e:
        note("problem", f"A sample deck could not be built in this template ({str(e)[:200]}).")

    level = "problem" if any(n["level"] == "problem" for n in notes) else \
        "warning" if any(n["level"] == "warning" for n in notes) else "good"
    summary = {"good": "Compatible: every slide type can be built in this template.",
               "warning": "Usable, with warnings below.",
               "problem": "Problems found: decks may come out wrong in this template."}[level]
    return {"level": level, "summary": summary, "details": details, "support": report_support, "notes": notes}
