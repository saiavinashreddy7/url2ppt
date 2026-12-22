"""Visual check of a built deck, automatic fixes, and slide preview images.

With PowerPoint installed (Windows), the deck is opened by PowerPoint itself (render.ps1): every
text box is measured as PowerPoint lays it out, and each slide is exported as a PNG preview.
Without PowerPoint, the text size is estimated instead and there are no previews.

Problems found:
  - text that overflows its box (taller than the box, or wider when it cannot wrap)
  - shapes that stick out of the slide
  - text that runs into a picture, table or chart
  - empty placeholders ("Click to add text" boxes)
Fixes: empty placeholders are removed; overflowing text is made smaller in proportion to the overflow
(body text down to 12 pt, titles down to 20 pt) and measured again, at most 4 rounds.
Anything still wrong is reported so the user can edit that slide.
"""
import json, os, shutil, subprocess, time
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.util import Pt

from .brand import LOGO_NAME
from .pptgen import text_height_pt

SCRIPT = Path(__file__).with_name("render.ps1")
TOL = 3.0          # points of tolerance
MIN_BODY, MIN_TITLE = 12, 20
TITLE_PH = (PH.TITLE, PH.CENTER_TITLE)
EMU_PT = 12700


def slide_pngs(folder):
    """slideNN.png files in slide order (slide100 after slide99, not after slide10)."""
    import re
    files = Path(folder).glob("slide*.png")
    return [str(p) for p in sorted(files, key=lambda p: int(re.sub(r"\D", "", p.stem) or 0))]


from .office import powerpoint_available  # noqa: E402  (kept here for older imports)


def _measure_powerpoint(pptx, out_dir=None):
    from . import office
    args = ["-Path", str(Path(pptx).resolve())]
    if out_dir:
        Path(out_dir).mkdir(parents=True, exist_ok=True)
        args += ["-OutDir", str(Path(out_dir).resolve())]
    timeout = int(os.getenv("QA_TIMEOUT", "180"))
    try:
        from pptx import Presentation
        timeout = max(timeout, 3 * len(Presentation(str(pptx)).slides))  # long decks need longer
    except Exception:
        pass
    data = office.run_ps("render.ps1", args, timeout=timeout)
    if isinstance(data.get("shapes"), dict):  # PowerShell turns a one-item list into an object
        data["shapes"] = [data["shapes"]]
    return data


def _size_of(shape, default):
    sizes = [r.font.size.pt for p in shape.text_frame.paragraphs for r in p.runs if r.font.size]
    return max(sizes) if sizes else default


def _measure_estimate(pptx):
    """Same shape list as render.ps1, with the text height estimated."""
    prs = Presentation(pptx)
    shapes = []
    for i, s in enumerate(prs.slides, 1):
        for sh in s.shapes:
            item = {"slide": i, "id": sh.shape_id, "name": sh.name, "left": (sh.left or 0) / EMU_PT,
                    "top": (sh.top or 0) / EMU_PT, "width": (sh.width or 0) / EMU_PT,
                    "height": (sh.height or 0) / EMU_PT, "has_text": False}
            # only text whose size is set on the slide can be estimated; placeholders that take their size
            # from the template (titles, footers) are left alone rather than guessed
            if sh.has_text_frame and sh.text_frame.text.strip() and _size_of(sh, None):
                lines = [p.text for p in sh.text_frame.paragraphs]
                h = text_height_pt(lines, sh.width or 1, _size_of(sh, 18))
                item.update(has_text=True, text_top=item["top"], text_left=item["left"], text_height=h,
                            text_width=item["width"], word_wrap=-1)
            shapes.append(item)
    return {"slide_width": prs.slide_width / EMU_PT, "slide_height": prs.slide_height / EMU_PT,
            "slides": len(prs.slides), "shapes": shapes}


def _measure(pptx, out_dir=None):
    if powerpoint_available():
        for attempt in range(3):  # PowerPoint can refuse to start while an earlier copy is closing
            try:
                return _measure_powerpoint(pptx, out_dir), "powerpoint"
            except Exception as e:
                if attempt == 2:  # busy or blocked: fall back to the estimate
                    print("PowerPoint check failed, using the estimate:", str(e)[:200])
                else:
                    time.sleep(4)
    return _measure_estimate(pptx), "estimate"


def _overlap(a, b):
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    w = min(ax + aw, bx + bw) - max(ax, bx)
    h = min(ay + ah, by + bh) - max(ay, by)
    return w > TOL and h > TOL


def find_problems(data, pptx):
    """List of {"slide", "id", "kind", "problem"} from a measurement."""
    prs = Presentation(pptx)
    kinds = {}  # (slide, id) -> picture / table / chart
    footers = set()  # slide numbers, dates, footers: sized by the template, not checked for overflow
    for i, s in enumerate(prs.slides, 1):
        for sh in s.shapes:
            if sh.is_placeholder and sh.placeholder_format.type in (PH.SLIDE_NUMBER, PH.FOOTER, PH.DATE):
                footers.add((i, sh.shape_id))
            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                kinds[(i, sh.shape_id)] = "picture"
            elif sh.has_chart:
                kinds[(i, sh.shape_id)] = "chart"
            elif sh.has_table:
                kinds[(i, sh.shape_id)] = "table"
    W, H = data["slide_width"], data["slide_height"]
    by_slide = {}
    for x in data["shapes"]:
        by_slide.setdefault(x["slide"], []).append(x)
    problems = []
    for n, items in by_slide.items():
        blocks = [x for x in items if kinds.get((n, x["id"]))]
        for x in items:
            if x["left"] < -TOL or x["top"] < -TOL or x["left"] + x["width"] > W + TOL or x["top"] + x["height"] > H + TOL:
                problems.append({"slide": n, "id": x["id"], "kind": "outside", "problem": f"'{x['name']}' sticks out of the slide"})
            if not x.get("has_text") or (n, x["id"]) in footers:
                continue
            box_bottom = x["top"] + x["height"]
            if x["text_top"] + x["text_height"] > box_bottom + TOL:
                over = x["text_top"] + x["text_height"] - box_bottom
                problems.append({"slide": n, "id": x["id"], "kind": "overflow",
                                 "ratio": max(0.3, (box_bottom - x["text_top"]) / max(1.0, x["text_height"])),
                                 "problem": f"text in '{x['name']}' overflows its box by {over:.0f} pt"})
            elif x.get("word_wrap") == 0 and x["text_width"] > x["width"] + TOL:
                problems.append({"slide": n, "id": x["id"], "kind": "overflow",
                                 "problem": f"text in '{x['name']}' is wider than its box"})
            text_rect = (x["text_left"], x["text_top"], min(x["text_width"], x["width"]), x["text_height"])
            for b in blocks:
                if b["id"] != x["id"] and _overlap(text_rect, (b["left"], b["top"], b["width"], b["height"])):
                    what = "logo" if b["name"] == LOGO_NAME else kinds[(n, b["id"])]
                    problems.append({"slide": n, "id": x["id"], "kind": "logo" if what == "logo" else "overlap",
                                     "block": b["id"], "problem": f"text in '{x['name']}' runs into the {what}"})
    return problems


def _remove_empty_placeholders(prs):
    removed = []
    for i, s in enumerate(prs.slides, 1):
        for sh in list(s.placeholders):
            t = sh.placeholder_format.type
            if t in (PH.SLIDE_NUMBER, PH.FOOTER, PH.DATE, PH.PICTURE):
                continue
            if sh.has_text_frame and not sh.text_frame.text.strip():
                sh._element.getparent().remove(sh._element)
                removed.append({"slide": i, "action": f"removed empty placeholder '{sh.name}'"})
    return removed


def _shrink(prs, problems):
    """Make overflowing text 2 pt smaller. Returns the fixes made."""
    fixes = []
    targets = {}
    for p in problems:  # how much smaller: wrapped text height grows about with the square of the size
        if p["kind"] in ("overflow", "overlap"):
            k = (p["slide"], p["id"])
            targets[k] = min(targets.get(k, 1.0), p.get("ratio", 0.9))
    for i, s in enumerate(prs.slides, 1):
        for sh in s.shapes:
            if (i, sh.shape_id) not in targets or not sh.has_text_frame:
                continue
            is_title = sh.is_placeholder and sh.placeholder_format.type in TITLE_PH
            low = MIN_TITLE if is_title else MIN_BODY
            cur = _size_of(sh, 36 if is_title else 20)
            new = max(low, min(cur - 1, int(cur * targets[(i, sh.shape_id)] ** 0.5)))
            if new >= cur:
                continue
            for p in sh.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = Pt(new)
                if p.space_after is not None and p.space_after.pt > new * 0.5:
                    p.space_after = Pt(new * 0.5)
            sh.text_frame.word_wrap = True
            fixes.append({"slide": i, "action": f"text in '{sh.name}' made smaller ({cur:.0f} -> {new:.0f} pt)"})
    return fixes


def _move_logos(prs, problems, data):
    """A brand logo that touches text moves to another corner that is free of text and decorations."""
    from . import brand
    from pptx.util import Emu
    W, H = prs.slide_width, prs.slide_height
    b = brand.load()
    fixes = []
    for n in sorted({p["slide"] for p in problems if p["kind"] == "logo"}):
        slide = prs.slides[n - 1]
        logo = next((sh for sh in slide.shapes if sh.name == LOGO_NAME), None)
        if logo is None:
            continue
        texts = [(x["text_left"] * EMU_PT, x["text_top"] * EMU_PT, min(x["text_width"], x["width"]) * EMU_PT,
                  x["text_height"] * EMU_PT) for x in data["shapes"]
                 if x["slide"] == n and x.get("has_text") and x["name"] != LOGO_NAME]
        blocked = brand.decorations(slide, W, H) + texts
        spot = brand.find_spot(W, H, logo.width, logo.height, blocked, brand.corner_order(b))
        if spot and (abs(spot[1] - logo.left) > 1000 or abs(spot[2] - logo.top) > 1000):
            logo.left, logo.top = Emu(int(spot[1])), Emu(int(spot[2]))
            fixes.append({"slide": n, "action": f"moved the logo to the {spot[0]} corner (it touched text)"})
    return fixes


def check_and_fix(pptx, preview_dir=None, rounds=4, progress=None):
    """Check the saved deck, fix what can be fixed in place, export previews. Returns a report."""
    say = progress or (lambda m: None)
    pptx = str(pptx)
    prs = Presentation(pptx)
    fixes = _remove_empty_placeholders(prs)
    if fixes:
        prs.save(pptx)
    say("Checking the slides as PowerPoint lays them out..." if powerpoint_available()
        else "Checking the slides (estimate; PowerPoint not found)...")
    data, renderer = _measure(pptx)
    problems = find_problems(data, pptx)
    first = len(problems)
    for _ in range(rounds):
        if not any(p["kind"] in ("overflow", "overlap", "logo") for p in problems):
            break
        prs = Presentation(pptx)
        done = _move_logos(prs, problems, data)
        done += _shrink(prs, [p for p in problems if p["kind"] != "logo"])
        if not done:
            break
        prs.save(pptx)
        fixes += done
        data, renderer = _measure(pptx)
        problems = find_problems(data, pptx)
    previews = []
    if preview_dir and renderer == "powerpoint":
        shutil.rmtree(preview_dir, ignore_errors=True)
        try:
            _measure_powerpoint(pptx, preview_dir)
            previews = slide_pngs(preview_dir)
        except Exception as e:
            say(f"Could not export previews: {e}")
    if problems:
        say(f"Visual check: {len(fixes)} fix(es) made, {len(problems)} problem(s) left for you to look at.")
    else:
        say(f"Visual check passed ({len(fixes)} fix(es) made)." if fixes else "Visual check passed.")
    return {"renderer": renderer, "slides": data["slides"], "found": first, "fixed": fixes,
            "remaining": problems, "previews": previews}
