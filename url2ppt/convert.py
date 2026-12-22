"""Convert a user's PowerPoint into the chosen template, word for word.

    read (pptread) -> map every slide to the outline the builder uses -> (review) -> build in the template
    -> put back links, cover notes -> nothing-lost check (every text item of the original is looked up
    in the new deck, and every text in the new deck is looked up in the original)

Rules that keep it exact:
- No AI. Text, table cells and chart numbers are copied by code.
- Nothing is cut: long bullet lists and long tables continue on the next slide ("(continued)").
- What can't be rebuilt from data (SmartArt, diagrams, embedded objects, unusual charts, EMF pictures)
  is copied as an exact picture of that part of the original slide, made by PowerPoint.
- Speaker notes, links, sub-point levels, numbering and hidden slides are kept.
"""
import copy, os, re, shutil, tempfile
from pathlib import Path

from . import docxread, office, pdfread, pptgen, pptread, security


def _env_int(name, default):
    try:
        return int(os.getenv(name, default))
    except ValueError:
        return int(default)


TABLE_ROWS = _env_int("CONVERT_TABLE_ROWS", "8")   # rows per table slide (header repeated on every part)
MIN_PT = _env_int("CONVERT_MIN_PT", "18")          # bullets are split over slides rather than going below this size
CONT = " (continued)"


class Cancelled(RuntimeError):
    """The user stopped the conversion."""


# ---------- PowerPoint helpers ----------
def to_pptx(path, work):
    """.pptx as it is; old .ppt/.pps/.pot saved as .pptx by PowerPoint (or LibreOffice)."""
    path = Path(path)
    if path.suffix.lower() in (".pptx", ".pptm", ".ppsx", ".potx", ".ppsm", ".potm"):
        return path
    out = Path(work) / (path.stem + ".pptx")
    try:
        office.to_pptx(path, out)
    except Exception as e:
        if "detected a problem with this file" in str(e) or "protect your computer" in str(e):
            raise security.UploadError(
                "PowerPoint refused to open this old file because it failed Office's own safety check (file "
                "validation). Open it in PowerPoint yourself, click Enable Editing if asked, save it as .pptx, and "
                "upload that copy.")
        raise RuntimeError(f"Old {path.suffix} files need PowerPoint or LibreOffice to open them ({e}). "
                           "Save the file as .pptx and upload that instead.")
    return out


def export_slides(pptx, out_dir, say=None):
    """Slide pictures of the original (slideNN.png), or [] without PowerPoint/LibreOffice."""
    try:
        return office.export_slides(pptx, out_dir, say=say)
    except Exception as e:
        (say or (lambda m: None))(f"Slide pictures could not be made ({str(e)[:200]}).")
        return []


# ---------- pictures ----------
def _crop(png, rect, W, H, out):
    """The part of a slide picture under `rect` (EMU), with a small margin."""
    from PIL import Image
    with Image.open(png) as im:
        sx, sy = im.width / W, im.height / H
        x, y, w, h = rect
        pad = 0.006 * W
        box = (max(0, int((x - pad) * sx)), max(0, int((y - pad) * sy)),
               min(im.width, int((x + w + pad) * sx)), min(im.height, int((y + h + pad) * sy)))
        im.crop(box).save(out)
    return str(out)


def _montage(pics, out, max_side=1800):
    """Several pictures in their original arrangement, on a transparent background."""
    from PIL import Image
    rect = pptread._union([p["rect"] for p in pics])
    scale = max_side / max(rect[2], rect[3])
    canvas = Image.new("RGBA", (max(1, int(rect[2] * scale)), max(1, int(rect[3] * scale))), (0, 0, 0, 0))
    for p in pics:
        x, y, w, h = p["rect"]
        with Image.open(p["path"]) as im:
            im = im.convert("RGBA").resize((max(1, int(w * scale)), max(1, int(h * scale))))
            canvas.alpha_composite(im, (int((x - rect[0]) * scale), int((y - rect[1]) * scale)))
    canvas.save(out)
    return str(out)


# ---------- layout space ----------
def _content_area(template):
    """Width and height (EMU) that bullets get on a content slide of this template."""
    from pptx import Presentation
    prs = Presentation(str(template)) if template else Presentation()
    W, H = prs.slide_width, prs.slide_height
    s = prs.slides.add_slide(pptgen._pick_content_layout(prs))
    bodies = pptgen._body_placeholders(s)
    _, _, w, h = pptgen._content_area(s, W, H, bodies[0] if bodies else None)
    return w, h


def _split(paras, w, h):
    """Split paragraphs into groups that fit the box at MIN_PT or larger. Never cuts a paragraph."""
    groups, cur = [], []
    for p in paras:
        trial = cur + [p]
        lines = [(" " * (q["mono"] - 1) if q.get("mono") else "    " * q["level"]) + q["text"] for q in trial]
        if cur and pptgen.text_height_pt(lines, w, MIN_PT, prefix=3) > h / 12700:
            groups.append(cur)
            cur = [p]
        else:
            cur = trial
    if cur:
        groups.append(cur)
    return groups


def _cont(title, k):
    if k == 0 or title.endswith(CONT):  # a Word section cut at a table is already "(continued)"
        return title
    return (title + CONT) if title else CONT.strip()


# ---------- one source slide -> outline slides ----------
def _column_pair(two, W):
    """Two blocks that really are side-by-side columns -> their column dicts, else None."""
    a, b = sorted(two, key=lambda x: x["rect"][0])
    ay, ah, by, bh = a["rect"][1], a["rect"][3], b["rect"][1], b["rect"][3]
    side = a["rect"][0] + a["rect"][2] <= b["rect"][0] + W * 0.02
    overlap = min(ay + ah, by + bh) - max(ay, by)
    if not (side and overlap > 0.3 * min(ah, bh)):
        return None
    cols = []
    for blk in (a, b):  # an unbulleted first line above bullets is the column heading
        ps = blk["paras"]
        if len(ps) > 1 and ps[0].get("plain") and not ps[1].get("plain"):
            cols.append({"heading": ps[0]["text"], "paras": ps[1:]})
        else:
            cols.append({"heading": "", "paras": ps})
    return cols


def _two_column(blocks, W):
    """(columns, blocks left over) when the slide is two columns, else (None, blocks).

    Anything left over is text that sits across the gutter (a caption, a note, a source line);
    the caller keeps it, so recognising the columns never drops it."""
    if len(blocks) == 2:
        cols = _column_pair(blocks, W)
        if cols:
            return cols, []
    if len(blocks) == 4:
        by_x = sorted(blocks, key=lambda x: x["rect"][0] + x["rect"][2] / 2)
        left, right = sorted(by_x[:2], key=lambda x: x["rect"][1]), sorted(by_x[2:], key=lambda x: x["rect"][1])
        if max(b["rect"][0] + b["rect"][2] for b in left) <= min(b["rect"][0] for b in right) + W * 0.02:
            cols = []
            for top, body in (left, right):
                if len(top["paras"]) != 1:
                    return None, blocks
                cols.append({"heading": top["paras"][0]["text"], "paras": body["paras"]})
            return cols, []
    # two columns plus something spanning the gutter (a caption with a link, a source line): common in
    # PDFs, where such a block used to flatten the whole slide into one bullet list
    if len(blocks) >= 3:
        for i, a in enumerate(blocks):
            for j, b in enumerate(blocks):
                if i == j:
                    continue
                cols = _column_pair([a, b], W)
                if not cols:
                    continue
                left, right = sorted((a, b), key=lambda x: x["rect"][0])
                top = min(left["rect"][1], right["rect"][1])
                bottom = max(left["rect"][1] + left["rect"][3], right["rect"][1] + right["rect"][3])
                tol = 0.05 * min(left["rect"][3], right["rect"][3])
                rest = [x for k, x in enumerate(blocks) if k not in (i, j)]
                # every other block must sit clear of the columns, above or below them, so the two
                # really are the slide's columns and the rest is a caption/source line of its own
                if all(x["rect"][1] >= bottom - tol or x["rect"][1] + x["rect"][3] <= top + tol
                       for x in rest):
                    return cols, rest
    return None, blocks


def _column(c):
    return {"heading": c["heading"], "bullets": [p["text"] for p in c["paras"]],
            "levels": [p["level"] for p in c["paras"]]}


def _bullet_slide(base, paras, numbered, start=1):
    sl = dict(base, type="bullets", bullets=[p["text"] for p in paras], levels=[p["level"] for p in paras],
              numbered=numbered, number_start=start)
    if any(p.get("mono") for p in paras):  # code lines keep their font and indents
        sl["mono"] = [p.get("mono") or 0 for p in paras]
    return sl


def _merges_for(o, lo, hi, shift, header, rows):
    """Merges of table `o` inside rows lo..hi-1 (original numbering), moved to the part's rows.
    A merged cell that runs over the break between two table slides is merged on each slide, and its text is
    repeated on the continued slide (in `rows`, the part's rows, changed in place)."""
    out = []
    for r, c, rs, cs in o.get("merges") or []:
        if header and r == 0:
            if rs == 1:
                out.append([0, c, 1, cs])
            continue
        a, b = max(r, lo), min(r + rs, hi)
        if a >= b:
            continue
        if a != r:  # continued part of a merged cell: show its text again
            row = rows[a - lo + shift - (1 if shift else 0)]
            if not row[c]:
                row[c] = o["rows"][r][c]
        if b - a > 1 or cs > 1:
            out.append([a - lo + shift, c, b - a, cs])
    return out


def _bullet_slides(base, paras, numbered, w, h):
    """Bullet slides for these paragraphs; a numbered list keeps counting on the next slide."""
    out, start = [], 1
    for g in _split(paras, w, h):
        out.append(_bullet_slide(base, g, numbered, start))
        start += sum(1 for p in g if p["level"] == 0)
    return out


def _takeaway(blocks, W, H):
    """A single line across the bottom of a slide with other text is its takeaway / summary line."""
    if len(blocks) < 2:
        return None
    for b in blocks:
        _, y, w, _h = b["rect"]
        if len(b["paras"]) == 1 and y >= H * 0.72 and w >= W * 0.45 and len(b["paras"][0]["text"]) <= 200:
            return b
    return None


def _slides_for(s, has_pic, area, W, H):
    base = {"source": s["n"], "hidden": s["hidden"], "title": s["title"], "section": ""}
    tk = _takeaway(s["blocks"], W, H)
    blocks = [b for b in s["blocks"] if b is not tk]
    paras = [p for b in blocks for p in b["paras"]]
    numbered = any(p.get("numbered") for p in paras)
    w, h = area
    tw = w * 0.5 if has_pic else w  # a picture takes about half the width
    out = []
    objs = [("table", t) for t in s["tables"]] + [("chart", c) for c in s["charts"]]
    if objs:
        take = tk["paras"][0]["text"] if tk else ""
        if not take and len(paras) == 1 and len(paras[0]["text"]) <= 160:  # one short line: shown under the table/chart
            take, paras = paras[0]["text"], []
        if paras:
            out += _bullet_slides(base, paras, numbered, tw, h)
        for kind, o in objs:
            if kind == "table":
                header, rows = o["rows"][0], o["rows"][1:]
                if len(header) < 2 or not rows:  # one column or header only: plain lines
                    lines = [{"text": c, "level": 0} for r in o["rows"] for c in r if c]
                    for g in _split(lines, w, h):
                        out.append(_bullet_slide(base, g, False))
                    continue
                if o.get("header", True):  # header row repeated on every part
                    for i in range(0, len(rows), TABLE_ROWS):
                        part = [list(x) for x in rows[i:i + TABLE_ROWS]]
                        out.append(dict(base, type="table", table={
                            "columns": header, "rows": part,
                            "merges": _merges_for(o, i + 1, i + 1 + len(part), 1, True, part)}))
                else:  # no header row: every line is an ordinary row
                    allrows = o["rows"]
                    for i in range(0, len(allrows), TABLE_ROWS + 1):
                        part = allrows[i:i + TABLE_ROWS + 1]
                        if len(part) == 1:  # a single row left over: join it to the part before
                            out[-1]["table"]["rows"].append(part[0])
                            continue
                        part = [list(x) for x in part]
                        merges = _merges_for(o, i, i + len(part), 0, False, part)
                        out.append(dict(base, type="table", table={
                            "columns": part[0], "rows": part[1:], "header": False, "merges": merges}))
                crossing = [m for m in o.get("merges") or [] if not (o.get("header", True) and m[0] == 0)
                            and len(o["rows"]) > TABLE_ROWS + 1 and any(
                                m[0] < b <= m[0] + m[2] - 1 for b in range(1 + TABLE_ROWS, len(o["rows"]), TABLE_ROWS))]
                if crossing:
                    s["items"].append("A merged cell runs over the break between two table slides: it is merged "
                                      "on both slides and its text is shown again on the continued slide.")
            else:
                out.append(dict(base, type="chart", chart={
                    "kind": o["kind"], "categories": o["categories"], "series": o["series"],
                    "unit": o["unit"], "title": o["title"] if o["title"] != s["title"] else "",
                    "category_label": o["category_label"]}))
        if take:
            first_obj = next((x for x in out if x["type"] in ("table", "chart")), out[0])
            first_obj["takeaway"] = take
    elif not paras and not has_pic and not tk:
        out.append(dict(base, type="section" if s["title"] else "bullets", bullets=[]))
    # A continued part is by definition the middle of something, never a divider, whatever its layout says.
    elif len(paras) == 1 and not has_pic and not s["title"].endswith(CONT) \
            and any(w_ in s["layout"].lower() for w_ in ("section", "divider")):
        out.append(dict(base, type="section", bullets=[paras[0]["text"]]))
    else:
        cols, extra = _two_column(blocks, W)
        if not cols and len(blocks) == 1 and blocks[0].get("columns", 1) >= 2 and len(paras) >= 2:
            half = (len(paras) + 1) // 2  # a text box set in 2+ columns: same split as PowerPoint, roughly
            cols = [{"heading": "", "paras": paras[:half]}, {"heading": "", "paras": paras[half:]}]
            extra = []
        if cols and all(c["paras"] for c in cols):
            out.append(dict(base, type="two_column", left=_column(cols[0]), right=_column(cols[1])))
            extra_paras = [p for b in extra for p in b["paras"]]
            if extra_paras:  # text that sat across the gutter: kept, on its own continued slide
                out += _bullet_slides(base, extra_paras, numbered, tw, h * (0.9 if tk else 1))
        else:
            out += _bullet_slides(base, paras, numbered, tw, h * (0.9 if tk else 1)) if paras \
                else [_bullet_slide(base, [], False)]
        if tk:
            out[-1]["takeaway"] = tk["paras"][0]["text"]
    for k, sl in enumerate(out):
        sl["title"] = _cont(s["title"], k)
        sl["notes"] = s["notes"] if k == 0 else ""
    return out


def _is_cover(s):
    """Slide 1 is a cover: a title layout, or just a title with a few short lines (no tables, charts, diagrams)."""
    if s["n"] != 1 or s["tables"] or s["charts"] or s["visuals"]:
        return False
    paras = s["subtitle"] + [p for b in s["blocks"] for p in b["paras"]]
    if len(paras) > 4 or sum(len(p["text"]) for p in paras) > 300:  # real content: a content slide, not a cover
        return False
    if s["has_center_title"] or "title slide" in s["layout"].lower():
        return True
    return bool(s["title"]) and len(paras) <= 3 and all(len(p["text"]) <= 120 for p in paras)


# ---------- plan ----------
def _editable_slides(s, area, W, H, work):
    """The slides this source slide becomes when its visuals are made editable text (or None)."""
    if not s["visuals"] or not all(v.get("editable") for v in s["visuals"]):
        return None
    t = copy.deepcopy(s)
    t["blocks"] = t["blocks"] + [{"rect": r, "paras": ps} for v in t["visuals"] for r, ps in v["parts"] if ps]
    t["blocks"].sort(key=lambda b: (round(b["rect"][1] / (H * 0.04)), b["rect"][0]))
    t["visuals"], t["items"] = [], []
    pic = None
    if t["pictures"]:
        pic = t["pictures"][0]["path"] if len(t["pictures"]) == 1 else \
            _montage(t["pictures"], work / "pictures" / f"s{s['n']:02d}_pictures_editable.png")
    vparas = [p for v in s["visuals"] for p in v["paras"]]
    return {"slides": _slides_for(t, pic is not None, area, W, H), "picture": pic,
            "texts": [p["text"] for p in vparas],
            "styles": [[p["text"], ph, st] for p in vparas for ph, st in p.get("styles") or []],
            "fonts": [[p["text"], p["font"]] for p in vparas if p.get("font")]}


def to_docx(path, work):
    """An old .doc/.rtf/.odt (or a strict .docx) saved as .docx by Word, else LibreOffice."""
    out = Path(work) / (Path(path).stem + "_word.docx")
    try:
        return office.to_docx(path, out)
    except office.PasswordProtected:
        raise security.UploadError(security.WORD_PASSWORD)
    except Exception as e:
        raise RuntimeError(f"{Path(path).suffix} files need Word or LibreOffice to open them ({e}). Save it as "
                           ".docx in Word and upload that copy.")


def plan(path, template, progress=None, keep_cover_picture=False, ocr_scanned=False):
    """Read the user's deck and turn it into an outline for the template. No AI, no rewording.
    Returns {"title", "outline", "images", "placement", "ppt"} where "ppt" is what the check needs later.
    keep_cover_picture: keep the original cover's picture (if it has exactly one), small, in a corner of the
    new cover, instead of dropping it for the template's own cover design.
    ocr_scanned: for a PDF page with no text layer, read its text with OCR instead of leaving it a plain
    picture with no text (ignored for anything that isn't a PDF).
    progress(message) may raise to cancel."""
    say = progress or (lambda m: None)
    work = Path(tempfile.mkdtemp(prefix="u2p_ppt_"))
    say("Checking the file (size, password, damage, macros)...")
    security.picture_limit()
    safe, notes = security.check_upload(path, work)
    ext = Path(path).suffix.lower()
    is_pdf = ext == ".pdf"
    is_word = ext in security.WORD_EXT + security.WORD_OLD_EXT
    pptx = None
    if is_pdf:
        say("Reading the PDF...")
    elif is_word:
        say("Reading the Word document...")
    else:
        say("Opening the PowerPoint...")
        pptx = to_pptx(safe, work)
    try:
        if is_pdf:
            deck = pdfread.read_pdf(safe, work / "pictures", say=say, ocr_scanned=ocr_scanned)
        elif is_word:
            if ext not in security.WORD_EXT:
                say("Saving it as .docx with " + ("Word" if office.word_available() else "LibreOffice") + "...")
                safe = to_docx(safe, work)
            try:
                deck = docxread.read_docx(safe, work / "pictures", say=say, stem=Path(path).stem)
            except docxread.NeedsWord:
                say("Saving it as a standard .docx first...")
                deck = docxread.read_docx(to_docx(safe, work), work / "pictures", say=say, stem=Path(path).stem)
        else:
            deck = pptread.read_deck(pptx, work / "pictures", say=say)
    except security.UploadError:
        raise
    except Cancelled:
        raise
    except Exception as e:
        if type(e).__name__ == "Cancelled":
            raise
        kind = "PDF" if is_pdf else "Word document" if is_word else "PowerPoint"
        how = "" if is_pdf else " Open it in Word, save it again, and upload that copy." if is_word else \
            " Open it in PowerPoint, save it again, and upload that copy."
        raise security.UploadError(f"This {kind} could not be read ({e.__class__.__name__}: "
                                   f"{str(e)[:200]})." + how)
    W, H = deck["width"], deck["height"]
    if not deck["slides"]:
        raise security.UploadError("This PDF has no pages." if is_pdf else "This Word document has no text." if is_word
                                   else "This PowerPoint has no slides.")
    if is_pdf:
        originals = deck["_originals"]
    elif is_word:
        originals = []  # a document has no slides to show side by side; its pictures are copied as they are
    else:
        needs_shot = any(s["visuals"] for s in deck["slides"])
        say("Making exact pictures of the original slides with " + (office.renderer_name() or "PowerPoint") + "..."
            if needs_shot else "Making pictures of the original slides for the side-by-side view...")
        originals = export_slides(pptx, work / "original", say=say)
    area = _content_area(template if template and Path(template).exists() else None)

    srcs = deck["slides"]
    cover = srcs[0] if _is_cover(srcs[0]) else None
    stem = Path(path).stem
    # the file's stored title is often left over from a template, so it is not used
    title = (cover["title"] if cover else "") or srcs[0]["title"]
    # nothing in the file names it: stand in with the file name, and remember that we made the title up,
    # so check() does not report our own stand-in as text the conversion added
    made_titles = []
    if not title:
        title = stem.replace("_", " ").strip()
        made_titles = [title]
    subtitle = []
    items = [{"slide": 0, "text": n} for n in notes]
    cover_pic = None
    if cover:
        subtitle = [p["text"] for p in cover["subtitle"]] + [p["text"] for b in cover["blocks"] for p in b["paras"]]
        if keep_cover_picture and len(cover["pictures"]) == 1:
            cover_pic = cover["pictures"][0]["path"]
            items.append({"slide": 1, "text": "The cover's picture is kept, small, in a corner of the new "
                                              "cover."})
        elif cover["pictures"] or cover["visuals"]:
            items.append({"slide": 1, "text": "Pictures on the cover are not carried over: the template's own "
                                              "cover design is used."})
    else:
        items.append({"slide": 0, "text": f"The original has no cover slide, so one was added with the title "
                                          f"'{title}'."})

    slides, images, placement, units = [], [], {}, []
    alts, pic_src, editable = [], [], {}
    for s in srcs:
        say(f"Laying out slide {s['n']} of {len(srcs)}...")
        if s is not cover and s["subtitle"]:  # subtitle text on a slide that is not the cover is content
            s["blocks"].insert(0, {"rect": s.get("subtitle_rect") or [0, 0, W, 0], "paras": s["subtitle"]})
            s["subtitle"] = []
        all_paras = [p for b in s["blocks"] for p in b["paras"]]  # text shown as text (not inside pictures)
        u = {"n": s["n"], "title": s["title"], "text": [], "picture": [], "notes": s["notes"],
             "hidden": s["hidden"], "links": [l for b in s["blocks"] for p in b["paras"] for l in p["links"]]
             + (s.get("title_links") or []),
             "styles": [[p["text"], ph, st] for p in all_paras for ph, st in p.get("styles") or []],
             "fonts": [[p["text"], p["font"]] for p in all_paras if p.get("font")],
             "footer": s.get("footer") or "", "transition_xml": s.get("transition_xml"),
             "media": s.get("media")}
        u["text"] += [s["title"]] if s["title"] else []
        for c in s.get("comments") or []:
            who = " by " + c["author"] if c["author"] else ""
            s["notes"] = (s["notes"] + "\n\n" if s["notes"] else "") + f"[Comment{who}]: {c['text']}"
            u["notes"] = s["notes"]
            items.append({"slide": s["n"], "text": f"Comment{who}: “{c['text']}” (also added to the speaker "
                                                   "notes)."})
        if s is cover:
            u["text"] += [p["text"] for p in s["subtitle"]] + [p["text"] for b in s["blocks"] for p in b["paras"]]
            u["cover"] = True
            u["cover_picture"] = cover_pic
            units.append(u)
            for it in s["items"]:
                items.append({"slide": 1, "text": it})
            continue
        pic, src_rect, exact, alt = None, None, False, ""
        shot = originals[s["n"] - 1] if len(originals) >= s["n"] else None
        if s["visuals"]:
            if shot:
                src_rect = pptread._union([v["rect"] for v in s["visuals"]] + [p["rect"] for p in s["pictures"]])
                # a PDF page may be smaller than the deck (which is sized to its largest page), so crop
                # against this page's own size where it has one
                pic = _crop(shot, src_rect, s.get("page_w") or W, s.get("page_h") or H,
                            work / "pictures" / f"s{s['n']:02d}_exact.png")
                exact = True
                u["picture"] += [t for v in s["visuals"] for t in v["texts"]]
                whys = sorted({v["why"] for v in s["visuals"]})
                items.append({"slide": s["n"], "text": "Copied as an exact picture of the original: "
                                                       + ", ".join(whys) + "."})
                words = " · ".join(u["picture"])
                alt = "; ".join(x for x in [v.get("alt") for v in s["visuals"]] + [p.get("alt") for p in s["pictures"]]
                                if x) or (f"Picture of the original slide ({', '.join(whys)})"
                                          + (f": {words}" if words else ""))
                alt_version = _editable_slides(s, area, W, H, work)
                if alt_version:
                    editable[str(s["n"])] = alt_version
            else:  # no PowerPoint: keep the words as text instead
                extra = [p for v in s["visuals"] for p in v.get("paras") or []] or \
                        [{"text": t, "level": 0, "numbered": False, "links": []} for v in s["visuals"] for t in v["texts"]]
                if extra:
                    s["blocks"].append({"rect": [0, H, 0, 0], "paras": extra})
                items.append({"slide": s["n"], "text": "A diagram could not be copied as a picture (PowerPoint is "
                                                       "needed for that); its words are kept as text."})
        if pic is None and s["pictures"]:
            alt = "; ".join(p["alt"] for p in s["pictures"] if p.get("alt"))
            src_rect = pptread._union([p["rect"] for p in s["pictures"]])
            if len(s["pictures"]) == 1:
                pic = s["pictures"][0]["path"]
            else:
                pic = _montage(s["pictures"], work / "pictures" / f"s{s['n']:02d}_pictures.png")
                items.append({"slide": s["n"], "text": f"{len(s['pictures'])} pictures are kept together in "
                                                       "their original arrangement."})
        u["text"] += [p["text"] for b in s["blocks"] for p in b["paras"]]
        for t in s["tables"]:
            u["text"] += [c for r in t["rows"] for c in r if c]
        for c in s["charts"]:
            u["text"] += c["texts"]
        new = _slides_for(s, pic is not None, area, W, H)
        for it in s["items"]:
            items.append({"slide": s["n"], "text": it})
        tables = sum(1 for x in new if x["type"] == "table")
        if tables > len(s["tables"]):
            items.append({"slide": s["n"], "text": f"A long table continues over {tables} slides "
                                                   "(header repeated)."})
        bullet_parts = sum(1 for x in new if x["type"] == "bullets")
        if bullet_parts > 1:
            items.append({"slide": s["n"], "text": f"Long text continues over {bullet_parts} slides so it stays "
                                                   f"readable (at least {MIN_PT} pt)."})
        if pic is not None:
            target = next((k for k, x in enumerate(new) if x["type"] != "table"), 0)
            placement[len(slides) + target] = len(images)
            images.append(pic)
            alts.append(alt)
            # the page's own size, not the deck's: a PDF page smaller than the deck must be compared
            # against its own render at its own scale (see the same correction in _crop above)
            pic_src.append({"n": s["n"], "rect": src_rect, "exact": exact,
                            "size": [s.get("page_w") or W, s.get("page_h") or H]})
        slides += new
        units.append(u)
    for alt_version in editable.values():  # pictures the editable versions use: listed after the others
        if alt_version["picture"]:
            alt_version["image"] = len(images)
            images.append(alt_version["picture"])
            n = next(int(k) for k, v in editable.items() if v is alt_version)
            src = next(x for x in srcs if x["n"] == n)
            alts.append("; ".join(p["alt"] for p in src["pictures"] if p.get("alt")))
            pic_src.append({"n": n, "rect": pptread._union([p["rect"] for p in src["pictures"]]), "exact": False,
                            "size": [src.get("page_w") or W, src.get("page_h") or H]})

    outline = {"title": title, "subtitle": "\n".join(subtitle), "slides": slides or
               [{"type": "bullets", "title": title, "bullets": []}], "resources": []}
    transcript = []
    for u in units:
        for t in u["text"] + u["picture"]:
            transcript.append({"start": u["n"], "text": t})
        if u["notes"]:
            transcript.append({"start": u["n"], "text": "Notes: " + u["notes"]})
    say(f"Read {len(srcs)} slides into {len(slides)} slides for the template (nothing reworded).")
    fonts = {}
    for u in units:
        for _, f in u["fonts"]:
            fonts[f] = fonts.get(f, 0) + 1
    return {"title": title, "outline": outline, "images": images, "placement": placement,
            "transcript": transcript,
            "ppt": {"file": Path(path).name, "made_titles": made_titles,
                    "units": units, "items": items, "originals": originals,
                    "cover": bool(cover), "alts": alts, "pic_src": pic_src, "editable": editable,
                    "sections": deck.get("sections") or [], "fonts": fonts, "size": [W, H]}}


def plan_multi(paths, template, progress=None, keep_cover_picture=False, ocr_scanned=False):
    """Read 2+ user decks and lay them out, one after another, into a single outline for the template:
    each file's own section-divider slide (its title, and its cover's subtitle if it had one), then its
    slides, word for word, exactly like plan() for one file.
    Every original slide number ("source"/unit "n") is offset by the slide count of the files before it, so
    numbering stays dense with no gaps: the side-by-side original-slide view and the picture check both index
    straight off it (as they already do for one file).
    keep_cover_picture: keep each file's own cover picture (if it has exactly one), small, in a corner of
    that file's own section-divider slide. ocr_scanned: see plan()."""
    say = progress or (lambda m: None)
    plans = [plan(p, template, lambda m, i=i, n=len(paths): say(f"[{i + 1}/{n}] {m}"),
                 keep_cover_picture=keep_cover_picture, ocr_scanned=ocr_scanned)
             for i, p in enumerate(paths)]

    slides, images, originals, alts, pic_src = [], [], [], [], []
    placement, editable, items, units, sections, fonts = {}, {}, [], [], [], {}
    base, titles, made_titles = 0, [], []
    for i, p in enumerate(plans):
        name = Path(paths[i]).stem.replace("_", " ").strip()
        titles.append(p["title"] or name)
        made_titles += list(p["ppt"].get("made_titles") or []) + ([name] if not p["title"] else [])
        ppt = p["ppt"]
        n_slides_before, n_images_before = len(slides), len(images)
        cover_unit = next((u for u in ppt["units"] if u.get("cover")), None)
        slides.append({"type": "section", "title": p["title"] or name, "section": "", "hidden": False,
                       "source": (cover_unit["n"] + base) if cover_unit else None,
                       "bullets": [p["outline"]["subtitle"]] if p["outline"].get("subtitle") else [],
                       "notes": (cover_unit or {}).get("notes") or ""})
        for sl in p["outline"]["slides"]:
            sl = dict(sl)
            if sl.get("source") is not None:
                sl["source"] += base
            slides.append(sl)
        for k, j in p["placement"].items():
            placement[n_slides_before + 1 + int(k)] = n_images_before + int(j)  # +1: this file's divider slide
        images += p["images"]
        # one entry per original slide, in order, so slide n's original is always originals[n - 1] -- a file
        # with no pictures of its own (a Word document) gets blanks, never shifting the files after it
        own = list(ppt.get("originals") or [])[:len(ppt["units"])]
        originals += own + [""] * (len(ppt["units"]) - len(own))
        alts += ppt.get("alts") or []
        # size: the picture's own page size where it recorded one (PDF pages differ), else this deck's
        pic_src += [dict(src, n=src["n"] + base, size=src.get("size") or p["ppt"]["size"])
                    for src in (ppt.get("pic_src") or [])]
        for k, alt in (ppt.get("editable") or {}).items():
            alt = dict(alt)
            if alt.get("image") is not None:
                alt["image"] += n_images_before
            editable[str(int(k) + base)] = alt
        for f, c in (ppt.get("fonts") or {}).items():
            fonts[f] = fonts.get(f, 0) + c
        for u in ppt["units"]:
            u = dict(u, n=u["n"] + base)
            u.pop("cover", None)  # this file's cover text (and picture, if kept) now belongs to its divider
            units.append(u)
        for it in ppt["items"]:
            items.append({"slide": it["slide"] + base if it["slide"] else it["slide"], "text": f"[{name}] "
                                                                                                 f"{it['text']}"})
        n_src = len(ppt["units"])
        sections.append({"name": name, "slides": list(range(base + 1, base + n_src + 1))})
        base += n_src

    title = " + ".join(titles)[:150] or "Combined presentation"
    outline = {"title": title, "subtitle": "", "slides": slides, "resources": []}
    transcript = []
    for u in units:
        for t in u["text"] + u["picture"]:
            transcript.append({"start": u["n"], "text": t})
        if u["notes"]:
            transcript.append({"start": u["n"], "text": "Notes: " + u["notes"]})
    say(f"Combined {len(paths)} files into {len(slides)} slides for the template (nothing reworded).")
    return {"title": title, "outline": outline, "images": images, "placement": placement,
            "transcript": transcript,
            "ppt": {"file": " + ".join(Path(p).name for p in paths), "made_titles": made_titles,
                    "units": units, "items": items,
                    "originals": originals, "cover": False, "alts": alts, "pic_src": pic_src,
                    "editable": editable, "sections": sections, "fonts": fonts,
                    "size": plans[0]["ppt"]["size"]}}


def make_editable(outline, placement, images, ppt, sources, edited=None):
    """Swap the exact pictures of these original slides for their editable text version.
    edited: the user's slides (same order as outline) whose title and notes are kept.
    Returns (outline, placement, ppt) with the check's units updated (the text is now checked as text)."""
    pictured = {u["n"] for u in ppt.get("units") or [] if u.get("picture")}  # not made editable already
    sources = {int(n) for n in sources or [] if str(int(n)) in (ppt.get("editable") or {}) and int(n) in pictured}
    if not sources:
        return outline, placement, ppt
    ppt = copy.deepcopy(ppt)
    old = outline["slides"]
    pic_at = {int(k): int(j) for k, j in placement}
    new, new_place, done = [], [], set()
    for k, sl in enumerate(old):
        n = sl.get("source")
        if n not in sources:
            if k in pic_at:
                new_place.append([len(new), pic_at[k]])
            new.append(sl)
            continue
        if n in done:  # the other parts of that original slide are replaced as a whole
            continue
        done.add(n)
        alt = ppt["editable"][str(n)]
        title, notes = sl.get("title") or "", sl.get("notes") or ""
        base_title = title[:-len(CONT)] if title.endswith(CONT) else title
        parts = copy.deepcopy(alt["slides"])
        for i, part in enumerate(parts):
            part["title"] = _cont(base_title, i)
            part["notes"] = notes if i == 0 else ""
            part["hidden"] = sl.get("hidden", False)
        if alt.get("image") is not None:
            target = next((i for i, x in enumerate(parts) if x["type"] != "table"), 0)
            new_place.append([len(new) + target, alt["image"]])
        new += parts
    for u in ppt["units"]:
        if u["n"] in sources:
            alt = ppt["editable"][str(u["n"])]
            u["text"] += alt["texts"]
            u["styles"] = (u.get("styles") or []) + (alt.get("styles") or [])
            u["fonts"] = (u.get("fonts") or []) + (alt.get("fonts") or [])
            u["picture"] = []
            ppt["items"].append({"slide": u["n"], "text": "Made editable: the diagram/code is text you can change "
                                                          "(instead of an exact picture)."})
    return dict(outline, slides=[_clean(s) for s in new]), new_place, ppt


def _clean(sl):
    from .schema import clean_slide
    return clean_slide(sl)


# ---------- after the build ----------
def _runs_for(p, start, end):
    """Split the runs of paragraph p so that the characters start..end are whole runs; return those runs."""
    from pptx.oxml.ns import qn
    from pptx.text.text import _Run
    pos, out = 0, []
    for r in list(p.runs):
        t = r.text
        a, b = pos, pos + len(t)
        pos = b
        if b <= start or a >= end or not t:
            continue
        c1, c2 = max(start - a, 0), min(end - a, len(t))
        if c1 == 0 and c2 == len(t):
            out.append(r)
            continue
        el = r._r
        for txt, keep in ((t[:c1], False), (t[c1:c2], True), (t[c2:], False)):
            if not txt:
                continue
            e = copy.deepcopy(el)
            e.find(qn("a:t")).text = txt
            el.addprevious(e)
            if keep:
                out.append(_Run(e, p))
        el.getparent().remove(el)
    return out


def _paragraphs(slide, titles=False):
    for sh in slide.shapes:
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            ph = pptread._ph_type(sh)
            if ph in pptread.TITLE_PH and not titles:
                continue
            for p in sh.text_frame.paragraphs:
                yield p


def _find(slides, para_text, phrase, titles=False):
    """(paragraph, start, end) of `phrase` inside the paragraph showing `para_text`, or None."""
    for slide in slides:
        for p in _paragraphs(slide, titles):
            t = p.text
            i = t.find(para_text) if para_text else 0
            if i < 0:
                continue
            j = t.find(phrase, i) if phrase else i
            if j < 0 or (para_text and j + len(phrase) > i + len(para_text)):
                continue
            return p, j, j + (len(phrase) if phrase else len(para_text))
    return None


def _apply_style(runs, st):
    from pptx.dml.color import RGBColor
    from pptx.oxml.ns import qn
    for r in runs:
        if st.get("b"):
            r.font.bold = True
        if st.get("i"):
            r.font.italic = True
        if st.get("u"):
            r.font.underline = True
        rPr = r._r.get_or_add_rPr()
        if st.get("s"):
            rPr.set("strike", "sngStrike")
        if st.get("sup"):
            rPr.set("baseline", str(st["sup"]))
        if st.get("c"):
            try:
                r.font.color.rgb = RGBColor.from_string(st["c"])
            except Exception:
                pass


def _set_links(slides, links):
    """Put the original links back on the words they were on. Returns how many were placed."""
    done = 0
    for text, url in links:
        hit = _find(slides, "", text, titles=True)
        if hit:
            for r in _runs_for(*hit):
                r.hyperlink.address = url
            done += 1
    return done


def _footer(slide, text):
    """Show `text` in the template's footer area: the layout's footer placeholder, else the master's (copied
    as PowerPoint does), else a small line at the bottom-left of the free area."""
    from pptx.enum.shapes import PP_PLACEHOLDER as PH
    from pptx.util import Emu, Pt
    for source in (slide.slide_layout.placeholders, slide.slide_layout.slide_master.placeholders):
        for ph in source:
            if ph.placeholder_format.type == PH.FOOTER:
                el = copy.deepcopy(ph._element)
                slide.shapes._spTree.append(el)
                new = next(p for p in slide.placeholders if p._element is el)
                if new.left is None:  # inherit the position from the layout/master
                    new.left, new.top, new.width, new.height = ph.left, ph.top, ph.width, ph.height
                new.text_frame.text = text
                return True
    prs_w, prs_h = slide.part.package.presentation_part.presentation.slide_width, \
        slide.part.package.presentation_part.presentation.slide_height
    left, _, right, bottom, _ = pptgen.template_frame(slide, prs_w, prs_h)
    tb = slide.shapes.add_textbox(Emu(int(left)), Emu(int(min(prs_h * 0.955, bottom + prs_h * 0.005))),
                                  Emu(int((right - left) * 0.6)), Emu(int(prs_h * 0.04)))
    tb.name = "Footer (from the original)"
    tb.text_frame.text = text
    for r in tb.text_frame.paragraphs[0].runs:
        r.font.size = Pt(10)
    return True


P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
SECTION_EXT = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"


def _set_sections(prs, names):
    """PowerPoint sections from a name per slide (slides next to each other with the same name form one)."""
    from lxml import etree
    from pptx.oxml.ns import qn
    pres = prs.part._element
    for ext in pres.findall(qn("p:extLst") + "/" + qn("p:ext")):
        if ext.get("uri") == SECTION_EXT:
            ext.getparent().remove(ext)
    if not any(names):
        return 0
    ids = [s.get("id") for s in prs.slides._sldIdLst]
    ext_lst = pres.find(qn("p:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(pres, qn("p:extLst"))
    ext = etree.SubElement(ext_lst, qn("p:ext"), uri=SECTION_EXT)
    lst = etree.SubElement(ext, f"{{{P14}}}sectionLst", nsmap={"p14": P14})
    cur, count = None, 0
    for sid, name in zip(ids, names):
        if cur is None or name != cur.get("name"):
            import uuid
            cur = etree.SubElement(lst, f"{{{P14}}}section", name=name or "Untitled Section",
                                   id="{" + str(uuid.uuid4()).upper() + "}")
            etree.SubElement(cur, f"{{{P14}}}sldIdLst")
            count += 1
        etree.SubElement(cur.find(f"{{{P14}}}sldIdLst"), f"{{{P14}}}sldId", id=sid)
    return count


def _set_transition(slide, trans_xml):
    """Copy the original slide's <p:transition> onto a newly built slide (same raw XML, no AI)."""
    from lxml import etree
    from pptx.oxml.ns import qn
    el = copy.deepcopy(etree.fromstring(trans_xml))
    timing = slide._element.find(qn("p:timing"))  # schema order: ..., transition?, timing?, extLst?
    if timing is not None:
        timing.addprevious(el)
    else:
        slide._element.append(el)


def _set_movie(slide, media):
    """Swap the static poster picture pptgen placed for this slide with a real, playable movie (same
    position and size), using the video and poster already extracted by pptread._read_media."""
    from pptx.enum.shapes import MSO_SHAPE_TYPE
    pic = next((sh for sh in slide.shapes if sh.shape_type == MSO_SHAPE_TYPE.PICTURE), None)
    if pic is None:
        return False
    left, top, width, height = pic.left, pic.top, pic.width, pic.height
    pic._element.getparent().remove(pic._element)
    slide.shapes.add_movie(media["video"], left, top, width, height,
                           poster_frame_image=media["poster"], mime_type=media["mime"])
    return True


def _set_cover_picture(slide, path, W, H):
    """Place the original deck's cover picture small, in a corner, as a kept logo (not a competing visual)."""
    from PIL import Image
    with Image.open(path) as im:
        iw, ih = im.size
    w = int(W * 0.15)
    h = int(w * ih / iw)
    margin = int(W * 0.03)
    slide.shapes.add_picture(str(path), W - w - margin, H - h - margin, w, h)


def finish(pptx, outline, ppt, font_map=None):
    """After pptgen: put back links, bold/italic/colours inside lines, chosen fonts, footers, sections,
    slide transitions and the cover's notes. Returns counts for the report."""
    from pptx import Presentation
    prs = Presentation(str(pptx))
    slides = list(prs.slides)
    font_map = {k: v for k, v in (font_map or {}).items() if v}
    by_src = {}
    for k, sl in enumerate(outline["slides"]):
        if k + 1 < len(slides):
            by_src.setdefault(sl.get("source"), []).append(slides[k + 1])
    rep = {"links": 0, "links_placed": 0, "styles": 0, "styles_placed": 0, "fonts_changed": 0,
           "footers": 0, "footers_placed": 0, "sections": 0, "transitions": 0, "videos": 0, "videos_placed": 0,
           "cover_picture": False}
    for u in ppt["units"]:
        targets = [slides[0]] if u.get("cover") else by_src.get(u["n"], [])
        rep["links"] += len(u["links"])
        rep["links_placed"] += _set_links(targets, u["links"]) if targets else 0
        if u.get("transition_xml"):
            for sl in targets:
                _set_transition(sl, u["transition_xml"])
            rep["transitions"] += 1
        if u.get("media"):
            rep["videos"] += 1
            if any(_set_movie(sl, u["media"]) for sl in targets):
                rep["videos_placed"] += 1
        for para, phrase, st in u.get("styles") or []:
            rep["styles"] += 1
            hit = _find(targets, para, phrase)
            if hit:
                _apply_style(_runs_for(*hit), st)
                rep["styles_placed"] += 1
        for para, face in u.get("fonts") or []:
            if face in font_map:
                hit = _find(targets, para, "")
                if hit:
                    for r in hit[0].runs:
                        r.font.name = font_map[face]
                    rep["fonts_changed"] += 1
        if u.get("footer") and not u.get("cover"):
            for sl in targets:
                rep["footers"] += 1
                rep["footers_placed"] += _footer(sl, u["footer"])
        if u.get("cover") and u["notes"]:
            slides[0].notes_slide.notes_text_frame.text = u["notes"]
        if u.get("cover_picture") and targets:
            for sl in targets:
                _set_cover_picture(sl, u["cover_picture"], prs.slide_width, prs.slide_height)
            rep["cover_picture"] = True
    secs = ppt.get("sections") or []
    if secs:
        of = {n: sec["name"] for sec in secs for n in sec["slides"]}
        first = secs[0]["name"]
        names = [first] + [of.get(sl.get("source"), "") for sl in outline["slides"]]
        names = names[:len(slides)] + [names[-1]] * (len(slides) - len(names))
        for i in range(1, len(names)):  # slides outside every section join the one before
            names[i] = names[i] or names[i - 1]
        rep["sections"] = _set_sections(prs, names)
    prs.save(str(pptx))
    return rep


QUOTES = str.maketrans({"‘": "'", "’": "'", "“": '"', "”": '"', "–": "-", "—": "-",
                        " ": " ", "…": "..."})
PREFIX = re.compile(r"^(?:→|–|-|•)\s+|^(?:\d+|[a-z])\.\s+")


def norm(t):
    return " ".join(str(t).translate(QUOTES).casefold().split())


def _hits(unit, items):
    """How many items contain `unit` as a whole (so "1" is not found inside "$1,000")."""
    pat = re.compile(r"(?<![\w.,$])" + re.escape(unit) + r"(?![\w.,])")
    return sum(1 for it in items if it == unit or pat.search(it))


def check(pptx, outline, ppt):
    """Nothing-lost check, done by code.
    - Every text item of the original (titles, paragraphs, table cells, chart labels and every chart value,
      speaker notes) must be on the slides made from that original slide, as many times as it was there.
      Only longer text (12+ characters) may have moved to another slide (the user can reorder slides).
    - Every text in the new deck must come from the original (nothing added or reworded).
    Returns a report with the score and the exact items that differ."""
    from collections import Counter
    out = pptread.deck_text(pptx)
    src_all = " ¦ ".join(norm(t) for u in ppt["units"] for t in u["text"] + u["picture"] + [u["notes"]])
    deck_items = [norm(PREFIX.sub("", norm(t))) for s in out for t in s["text"]]
    where = {}
    for k, sl in enumerate(outline["slides"]):
        where.setdefault(sl.get("source"), []).append(k + 1)
    total = found = moved = pictured = 0
    missing, hidden_diff = [], []
    for u in ppt["units"]:
        idx = [0] if u.get("cover") else where.get(u["n"], [])
        items = [norm(PREFIX.sub("", norm(t))) for i in idx if i < len(out) for t in out[i]["text"]]
        for t, need in Counter(norm(t) for t in u["text"]).items():
            total += need
            have = _hits(t, items)
            if have < need and len(t) >= 12:
                extra = min(need - have, _hits(t, deck_items) - have)
                if extra > 0:
                    moved += extra
                    have += extra
            found += min(have, need)
            for _ in range(need - min(have, need)):
                missing.append({"slide": u["n"], "text": next(x for x in u["text"] if norm(x) == t)})
        total += len(u["picture"])
        pictured += len(u["picture"])
        if u["notes"].strip():
            total += 1
            got = " ".join(out[i]["notes"] for i in idx if i < len(out))
            if norm(u["notes"]) in norm(got):
                found += 1
            else:
                missing.append({"slide": u["n"], "text": "Speaker notes"})
        if not u.get("cover") and idx and any(out[i]["hidden"] != u["hidden"] for i in idx if i < len(out)):
            hidden_diff.append(u["n"])
    # A title the conversion wrote itself is not text it added to the document: a file that names itself
    # nowhere is given its file name as a stand-in title, and a merge makes the cover out of the titles
    # ("A + B"). Neither string is in any source, so both used to be reported on every run. They are
    # waved through only when the conversion really did generate them, so an invented title is still caught.
    ours = {norm(t) for t in (ppt.get("made_titles") or []) if t}
    if " + " in (outline.get("title") or ""):
        parts = [norm(p) for p in outline["title"].split(" + ")]
        if len(parts) > 1 and all(p and (p in src_all or p in ours) for p in parts):
            ours.add(norm(outline["title"]))
    added = []
    for i, s in enumerate(out):
        for t in s["text"]:
            nt = norm(PREFIX.sub("", norm(t)).replace(norm(CONT), "")).strip()
            if nt and nt != "(continued)" and nt not in ours and nt not in src_all:
                added.append({"slide": i + 1, "text": t})
    kept = found + pictured
    return {"total": total, "kept": kept, "score": round(100 * kept / total, 1) if total else 100.0,
            "as_picture": pictured, "moved": moved, "missing": missing, "added": added,
            "hidden_changed": hidden_diff}


def save_originals(ppt, dst_dir):
    """Copy the original slide pictures next to the output (for the side-by-side view).
    The list stays aligned with the slide numbers (slide n -> entry n - 1, "" where there is no picture), and
    each copy is named after its position: a merge's files all have a slide01.png of their own, so copying them
    by name would overwrite one file's originals with another's."""
    src = [p if p and Path(p).exists() else "" for p in ppt.get("originals") or []]
    if not any(src):
        return src
    dst = Path(dst_dir)
    if all(not p or Path(p).parent.resolve() == dst.resolve() for p in src):
        return src
    shutil.rmtree(dst, ignore_errors=True)
    dst.mkdir(parents=True, exist_ok=True)
    out = []
    for i, p in enumerate(src, 1):
        if not p:
            out.append("")
            continue
        q = dst / f"slide{i:03d}{Path(p).suffix}"
        shutil.copy2(p, q)
        out.append(str(q))
    return out
