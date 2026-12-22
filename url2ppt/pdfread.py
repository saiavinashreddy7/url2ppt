"""Read an uploaded PDF into the same shape url2ppt/pptread.py reads a PowerPoint into, so everything
downstream (template fitting, long-text continuation, the nothing-lost check, merging, AI polish/rewrite,
review/edit) works unchanged on a PDF too.

A PDF has no slides, reading order, tables-as-data or charts-as-data -- only positioned glyphs, raster images
and vector paths. This reader does its best with what is actually there: words are grouped into lines, lines
into paragraph-shaped blocks (and, where a page is clearly laid out in two side-by-side columns, into two
blocks so convert.py's own two-column detection applies); the largest text near the top of a slide-shaped page
becomes its title.

A region this module can't confidently turn into text -- a ruled table whose grid isn't clean, a vector-drawn
figure or diagram, a chart (a PDF never stores its underlying numbers) -- is kept word for word if its text is
real text (added to "visuals", not guessed at), or kept as an exact picture when it is one (raster images that
aren't small icons become "pictures"; a page with almost no text layer and one image covering nearly all of it
is a scanned page, kept as a picture, with its text read by OCR only if the caller opts in). Each page is
rendered once, with pypdfium2, both to crop pictures out of and to hand to convert.py as that page's "original"
for cropping a visual's exact picture later (the same mechanism pptread.py's PowerPoint visuals already use).

Geometry is converted from PDF points to EMU (1 pt = 12700 EMU) so it is interchangeable with pptread.py's.

The deck takes one size (the largest page), because a PowerPoint has one slide size; each page also keeps its
own `page_w`/`page_h`, so a picture cut out of a page smaller than the deck is cropped -- and checked back
against the original -- at that page's scale rather than the deck's.

What is still approximate: reading order within a page is geometric, so an unusual layout (text wrapped around
a figure, a sidebar between columns) can be ordered differently than a human would read it. Nothing is dropped
-- the nothing-lost check covers it either way -- but the sequence of bullets may not match the page.
"""
import re
import tempfile
from pathlib import Path

PT_TO_EMU = 12700
BOLD_RE = re.compile(r"bold|black|heavy|semibold", re.I)
ITALIC_RE = re.compile(r"italic|oblique", re.I)
BULLET_CHARS = "•●▪–‣◦⁃-"
NUMBERED_RE = re.compile(r"^\s*(\d{1,3}[.)]|\(\d{1,3}\))\s+")
CID_RE = re.compile(r"\(cid:\d+\)")  # pdfminer's placeholder for a glyph with no Unicode mapping
                                      # (commonly a bullet/dingbat drawn from a symbol font)


def _clean_cid(text):
    """Strip undecodable-glyph placeholders ("(cid:N)") a subset font left in extracted text."""
    return re.sub(r"\s+", " ", CID_RE.sub(" ", text)).strip()

LINE_GAP = 1.6     # a vertical gap bigger than this many line-heights starts a new block
COL_GAP_PT = 24    # minimum horizontal gap (points) between two text columns to treat them as separate
SLIDE_ASPECT = 1.3   # width/height at or above this is "slide-shaped" (landscape)
SLIDE_MAX_CHARS = 900  # a slide-shaped page with more text than this reads more like a document page

RENDER_SCALE = 2.0      # pixels per point when a page is rendered for pictures/visuals/scanned pages
SMALL_PICTURE = 0.012   # images under 1.2% of the page are icons/bullets, not real pictures (mirrors pptread)
MIN_FIGURE_AREA = 0.03  # a cluster of vector paths under this share of the page is noise, not a figure
SCANNED_MAX_WORDS = 6        # a page with this few words, with an image covering nearly all of it, is a scan
SCANNED_IMAGE_COVER = 0.75   # the image must cover at least this share of the page to call it "scanned"


def emu(pt):
    return int(round(pt * PT_TO_EMU))


def _rect_emu(x0, top, x1, bottom):
    return [emu(x0), emu(top), emu(x1 - x0), emu(bottom - top)]


def _font_style(fontname, size, body_size):
    st = {}
    if BOLD_RE.search(fontname or ""):
        st["b"] = 1
    if ITALIC_RE.search(fontname or ""):
        st["i"] = 1
    if size and body_size and size >= body_size * 1.35:  # a markedly bigger line reads as emphasised
        st["b"] = st.get("b", 1)
    return st


def _clean_font_name(fontname):
    """'BCDEEE+Calibri-Bold' -> 'Calibri' (drop the PDF subset prefix and weight suffix)."""
    if not fontname:
        return ""
    name = fontname.split("+", 1)[-1]
    name = re.sub(r"-?(Bold|Italic|Oblique|Regular|MT|PS)+$", "", name, flags=re.I)
    return name.strip() or fontname


def _words_to_lines(words):
    """Group words (top-to-bottom, left-to-right) into text lines by shared baseline, splitting a shared
    baseline into separate segments wherever the horizontal gap is column-sized rather than word-sized (so
    two side-by-side columns with content at the same height -- a pair of column headings, say -- come back
    as two lines instead of one joined line)."""
    if not words:
        return []
    ws = sorted(words, key=lambda w: (round(w["top"], 1), w["x0"]))
    rows, cur, cur_top = [], [], None
    for w in ws:
        if cur and abs(w["top"] - cur_top) > max(2.0, 0.35 * cur[0]["height"]):
            rows.append(cur)
            cur, cur_top = [], None
        cur.append(w)
        cur_top = cur_top if cur_top is not None else w["top"]
        cur_top = min(cur_top, w["top"])
    if cur:
        rows.append(cur)
    out = []
    for row in rows:
        row = sorted(row, key=lambda w: w["x0"])
        segs, seg = [], [row[0]]
        for w in row[1:]:
            gap = w["x0"] - seg[-1]["x1"]
            if gap > max(18.0, 2.5 * seg[-1]["height"]):
                segs.append(seg)
                seg = []
            seg.append(w)
        segs.append(seg)
        for ws_ in segs:
            x0, x1 = ws_[0]["x0"], max(w["x1"] for w in ws_)
            top, bottom = min(w["top"] for w in ws_), max(w["bottom"] for w in ws_)
            sizes = [w["size"] for w in ws_]
            text = " ".join(w["text"] for w in ws_)
            out.append({"text": text, "x0": x0, "x1": x1, "top": top, "bottom": bottom,
                        "height": bottom - top, "size": max(set(sizes), key=sizes.count),
                        "fontname": max({w["fontname"] for w in ws_}, key=lambda f: sum(1 for w in ws_ if w["fontname"] == f))})
    return sorted(out, key=lambda l: (l["top"], l["x0"]))


def _line_to_para(line, body_size, links):
    text = line["text"].strip()
    level, numbered, plain = 0, False, False
    m = NUMBERED_RE.match(text)
    cid_m = CID_RE.match(text)
    if m:
        numbered, text = True, text[m.end():].strip()
    elif cid_m and text[cid_m.end():cid_m.end() + 1] in (" ", ""):
        # an undecodable leading glyph (almost always a bullet/dingbat drawn from a symbol font pdfminer
        # couldn't map to a Unicode character): treat it as a bullet marker and drop the placeholder text
        text = text[cid_m.end():].strip()
    elif text and text[0] in BULLET_CHARS and len(text) > 1 and text[1] == " ":
        text = text[2:].strip()
    else:
        plain = True
    text = _clean_cid(text)  # strip any other stray undecodable glyphs
    indent_pt = line["x0"]
    style = _font_style(line["fontname"], line["size"], body_size)
    my_links = [[text, uri] for x0, x1, top, bottom, uri in links if _overlaps_x(line, (x0, x1, top, bottom))]
    return {"text": text, "level": level, "numbered": numbered, "plain": plain,
            "links": my_links, "styles": [[text, style]] if style and text else [],
            "font": _clean_font_name(line["fontname"]), "_x0": indent_pt, "_size": line["size"]}


def _overlaps_x(line, link):
    lx0, lx1, ltop, lbot = link
    return not (line["x1"] < lx0 or line["x0"] > lx1 or line["bottom"] < ltop or line["top"] > lbot)


def _detect_columns(lines, page_width):
    """If the page reads as two side-by-side columns, return (left_lines, right_lines); else None.

    The split point is the widest horizontal gap that nothing's x-range crosses (not a fixed page-middle,
    which an off-centre boundary -- a narrow column next to a wide one -- would miss); a handful of lines
    that land entirely on one side, such as a page title above the columns or a caption below them, don't
    count against the layout, but at least two rows need content on BOTH sides to call it real columns."""
    if len(lines) < 4:
        return None
    merged = []
    for x0, x1 in sorted((l["x0"], l["x1"]) for l in lines):
        if merged and x0 <= merged[-1][1] + 1:
            merged[-1][1] = max(merged[-1][1], x1)
        else:
            merged.append([x0, x1])
    if len(merged) < 2:
        return None
    gaps = sorted(((merged[i + 1][0] - merged[i][1], merged[i][1], merged[i + 1][0])
                   for i in range(len(merged) - 1)), reverse=True)
    gap_w, g0, g1 = gaps[0]
    if gap_w < COL_GAP_PT:
        return None
    split = (g0 + g1) / 2
    left = [l for l in lines if l["x1"] <= split]
    right = [l for l in lines if l["x0"] >= split]
    if len(left) + len(right) < len(lines) or not left or not right:
        return None
    by_top = {}
    for l in lines:
        by_top.setdefault(round(l["top"], 1), []).append(l)
    two_sided = sum(1 for grp in by_top.values()
                     if any(x["x1"] <= split for x in grp) and any(x["x0"] >= split for x in grp))
    if two_sided < 2:
        return None
    return left, right


def _cluster_blocks(lines, body_size):
    """Lines (one column's reading order) -> blocks: {"rect", "paras"} (gap clustering)."""
    blocks, cur = [], []
    for ln in lines:
        if cur:
            gap = ln["top"] - cur[-1]["bottom"]
            same_x = abs(ln["x0"] - cur[0]["x0"]) < 3 * max(1, cur[-1]["size"])
            if gap > LINE_GAP * cur[-1]["height"] or (gap > 0.5 * cur[-1]["height"] and not same_x
                                                       and abs(ln["size"] - cur[-1]["size"]) > 2):
                blocks.append(cur)
                cur = []
        cur.append(ln)
    if cur:
        blocks.append(cur)
    out = []
    for b in blocks:
        x0, x1 = min(l["x0"] for l in b), max(l["x1"] for l in b)
        top, bottom = min(l["top"] for l in b), max(l["bottom"] for l in b)
        out.append({"_rect_pt": (x0, top, x1, bottom), "_lines": b})
    return out


def is_slide_like(page_width, page_height, char_count):
    return page_width / max(1, page_height) >= SLIDE_ASPECT and char_count <= SLIDE_MAX_CHARS


SUBTITLE_RATIO = 1.2   # the title line must be this much bigger than the line under it to split them


def _title_from_blocks(blocks, page_height, body_size):
    """The first block that is a short, markedly bigger line near the top (like pptread's fallback title
    detection); when it's the only text block left on the page (the rest is a picture, table or figure)
    there's nothing to size it against, so being short and near the top is enough on its own.

    A two-line block is only one title when both lines are the same size (a title that wrapped). A cover
    drawn as a big line over a smaller one is a title and a subtitle, and gluing them together made one
    nonsense title ("Our Quarterly Results A look at Q3 2026"), so the smaller line is returned
    separately as the subtitle.
    Returns (title, title_links, subtitle paragraphs, remaining blocks)."""
    only_block = len(blocks) == 1
    for i, b in enumerate(blocks[:3]):
        lines = b["_lines"]
        top = b["_rect_pt"][1]
        if len(lines) <= 2 and top < page_height * 0.35:
            sizes = [l["size"] for l in lines]
            if (only_block or min(sizes) >= body_size * 1.3) and sum(len(l["text"]) for l in lines) <= 160:
                rest = blocks[:i] + blocks[i + 1:]
                if len(lines) == 2 and sizes[0] >= sizes[1] * SUBTITLE_RATIO:
                    sub = _line_to_para(lines[1], body_size, [])
                    sub.pop("_x0", None)
                    sub.pop("_size", None)
                    return (lines[0]["text"].strip(),
                            _line_to_para(lines[0], body_size, [])["links"], [sub], rest)
                text = " ".join(l["text"].strip() for l in lines)
                links = [ln for l in lines for ln in _line_to_para(l, body_size, [])["links"]]
                return text, links, [], rest
    return "", [], [], blocks


def _merge_wrapped(paras):
    """Join consecutive plain, unstyled, link-free lines of the same size back into one paragraph: a PDF
    only records line-wrapped text as separate lines, it doesn't mark where a paragraph actually ends."""
    out = []
    for p in paras:
        prev = out[-1] if out else None
        if (prev and p["plain"] and not p["numbered"] and not p["links"] and not p["styles"]
                and prev["plain"] and not prev["numbered"] and not prev["links"] and not prev["styles"]
                and abs(p["_size"] - prev["_size"]) < 0.5):
            prev["text"] = (prev["text"] + " " + p["text"]).strip()
        else:
            out.append(p)
    return out


def _box_overlap(a, b):
    return not (a[2] < b[0] or a[0] > b[2] or a[3] < b[1] or a[1] > b[3])


def _in_rect(w, r):
    cx, cy = (w["x0"] + w["x1"]) / 2, (w["top"] + w["bottom"]) / 2
    return r[0] <= cx <= r[2] and r[1] <= cy <= r[3]


def _merge_boxes(boxes, pad=2.0):
    """Merge overlapping/touching (x0, top, x1, bottom) boxes into their union."""
    out = [list(b) for b in boxes]
    merged = True
    while merged:
        merged = False
        for i in range(len(out)):
            for j in range(i + 1, len(out)):
                a, b = out[i], out[j]
                if _box_overlap((a[0] - pad, a[1] - pad, a[2] + pad, a[3] + pad), b):
                    out[i] = [min(a[0], b[0]), min(a[1], b[1]), max(a[2], b[2]), max(a[3], b[3])]
                    out.pop(j)
                    merged = True
                    break
            if merged:
                break
    return out


def _table_dict(tbl):
    """A pdfplumber Table -> the pptread table shape, or None when the grid isn't clean enough to trust
    (every row must be the same width, and the header row mustn't be empty)."""
    try:
        rows = [[_clean_cid(" ".join((c or "").split())) for c in row] for row in tbl.extract()]
    except Exception:
        return None
    if not rows or any(len(r) != len(rows[0]) for r in rows):
        return None
    if not any((c or "").strip() for c in rows[0]):
        return None
    # A column blank in every row (header included) is a ruled gutter the grid lines picked up, not a real
    # column of data -- often either side of a single text column. Kept, it squeezes the real column
    # narrower than it needs and wastes width, pushing the table to wrap taller and overflow the slide.
    keep = [j for j in range(len(rows[0])) if any((r[j] or "").strip() for r in rows)]
    if len(keep) < len(rows[0]):
        rows = [[r[j] for j in keep] for r in rows]
    return {"rect": _rect_emu(*tbl.bbox), "rows": rows, "merged": False, "merges": [], "header": True}


def _save_crop(pil, rect_pt, pic_dir, stem):
    """The part of a rendered page under `rect_pt` (PDF points), saved as its own picture file."""
    if pil is None:
        return None
    pad = 2
    x0, top, x1, bottom = rect_pt
    box = (max(0, int(x0 * RENDER_SCALE) - pad), max(0, int(top * RENDER_SCALE) - pad),
           min(pil.width, int(x1 * RENDER_SCALE) + pad), min(pil.height, int(bottom * RENDER_SCALE) + pad))
    if box[2] <= box[0] or box[3] <= box[1]:
        return None
    path = Path(pic_dir) / f"{stem}.png"
    pil.crop(box).save(path)
    return str(path)


def _ocr_page(path, say=None):
    """OCR a rendered page image (Windows OCR, or Tesseract elsewhere) -> its text lines, or [] if it failed."""
    import os as _os
    from . import verify
    try:
        res = (verify._ocr if _os.name == "nt" else verify._ocr_tesseract)([path])
        lines = next(iter(res.values()), [])
        return [] if lines and str(lines[0]).startswith("__error__") else lines
    except Exception:
        return []


def _scanned_slide(n, W, H, pil, pic_dir, ocr_scanned, say=None):
    """A page with (almost) no text layer and one image covering nearly all of it: kept as a picture, with
    its text read by OCR only if the caller opts in."""
    path = None
    if pil is not None and pic_dir is not None:
        path = Path(pic_dir) / f"s{n:02d}_scanned.png"
        pil.save(path)
    slide = {
        "n": n, "layout": "Scanned page", "hidden": False, "title": "", "title_links": [],
        "subtitle": [], "blocks": [], "tables": [], "charts": [], "visuals": [], "pictures": [],
        "notes": "", "items": [], "has_center_title": False, "footer": "", "comments": [],
        "_slide_like": is_slide_like(W, H, 0), "_width_pt": W, "_height_pt": H,
    }
    lines = _ocr_page(path, say) if ocr_scanned and path else []
    if lines:
        (say or (lambda m: None))(f"Reading page {n} with OCR (it looks scanned)...")
        slide["visuals"] = [{"rect": _rect_emu(0, 0, W, H), "why": "scanned page (its text was read by OCR)",
                              "texts": [ln for ln in lines if ln.strip()], "parts": [], "editable": False}]
        slide["items"] = ["This page has no text layer (it looks scanned); its text was read with OCR -- "
                           "check it against the original, since OCR can misread."]
    else:
        slide["pictures"] = [{"rect": _rect_emu(0, 0, W, H), "path": str(path) if path else None, "alt": ""}]
        slide["items"] = (["This page has no text layer (it looks scanned) and OCR could not read it; it "
                            "was kept as a picture with no text."] if ocr_scanned else
                           ["This page has no text layer (it looks scanned); kept as a picture."])
    return slide


def read_page(page, n, pil=None, pic_dir=None, ocr_scanned=False, say=None):
    """One PDF page -> a pptread-shaped slide dict."""
    W, H = page.width, page.height
    page_area = W * H
    words0 = page.extract_words(extra_attrs=["fontname", "size"], use_text_flow=False)
    raw_images = [(im["x0"], im["top"], im["x1"], im["bottom"]) for im in page.images]
    big_img = next((b for b in raw_images
                     if (b[2] - b[0]) * (b[3] - b[1]) / max(1, page_area) >= SCANNED_IMAGE_COVER), None)
    if big_img and len(words0) <= SCANNED_MAX_WORDS:
        return _scanned_slide(n, W, H, pil, pic_dir, ocr_scanned, say)

    tables, table_boxes = [], []
    for tbl in page.find_tables():
        td = _table_dict(tbl)
        if td:
            tables.append(td)
            table_boxes.append(tbl.bbox)

    shapes = [(sh["x0"], sh["top"], sh["x1"], sh["bottom"])
              for sh in list(page.rects) + list(page.lines) + list(page.curves)
              if not any(_box_overlap((sh["x0"], sh["top"], sh["x1"], sh["bottom"]), tb) for tb in table_boxes)]
    figure_boxes = [b for b in _merge_boxes(shapes)
                     if (b[2] - b[0]) * (b[3] - b[1]) / max(1, page_area) >= MIN_FIGURE_AREA]

    icon_area = SMALL_PICTURE * page_area
    img_boxes = [b for b in _merge_boxes(raw_images) if (b[2] - b[0]) * (b[3] - b[1]) >= icon_area]
    standalone_imgs = [b for b in img_boxes if not any(_box_overlap(b, fb) for fb in figure_boxes)]

    visuals = [{"rect": _rect_emu(*b), "why": "figure, diagram or chart (kept as a picture; its data isn't "
                                              "stored as text in the PDF)",
                "texts": [t for t in (_clean_cid(w["text"]) for w in words0 if _in_rect(w, b)) if t],
                "parts": [], "editable": False}
               for b in figure_boxes]
    pictures = [{"rect": _rect_emu(*b),
                 "path": _save_crop(pil, b, pic_dir, f"s{n:02d}_pic{i + 1}"), "alt": ""}
                for i, b in enumerate(standalone_imgs)]

    exclude = table_boxes + figure_boxes + standalone_imgs
    words = [w for w in words0 if not any(_in_rect(w, r) for r in exclude)]
    links = [(h["x0"], h["x1"], h["top"], h["bottom"], h["uri"]) for h in (page.hyperlinks or []) if h.get("uri")]
    lines = _words_to_lines(words)
    char_count = sum(len(l["text"]) for l in lines)
    slide_like = is_slide_like(W, H, char_count)
    sizes = [l["size"] for l in lines] or [12]
    body_size = max(set(sizes), key=sizes.count)

    cols = _detect_columns(lines, W) if len(lines) >= 4 else None
    blocks = []
    title, title_links, subtitle = "", [], []
    if cols:
        left_blocks = _cluster_blocks(cols[0], body_size)
        right_blocks = _cluster_blocks(cols[1], body_size)
        if slide_like:
            title, title_links, subtitle, left_blocks = _title_from_blocks(left_blocks, H, body_size)
        blocks = left_blocks + right_blocks
    else:
        all_blocks = _cluster_blocks(lines, body_size)
        if slide_like:
            title, title_links, subtitle, all_blocks = _title_from_blocks(all_blocks, H, body_size)
        blocks = all_blocks

    out_blocks = []
    for b in blocks:
        x0, top, x1, bottom = b["_rect_pt"]
        paras = _merge_wrapped([_line_to_para(l, body_size, links) for l in b["_lines"]])
        for p in paras:
            p.pop("_x0", None)
            p.pop("_size", None)
        out_blocks.append({"rect": _rect_emu(x0, top, x1, bottom), "paras": paras})

    return {
        "n": n, "layout": "Slide-shaped page" if slide_like else "Document page",
        "hidden": False, "title": title.strip(), "title_links": [[t, u] for t, u in title_links],
        "subtitle": subtitle, "blocks": out_blocks, "tables": tables, "charts": [],
        "pictures": pictures, "visuals": visuals,
        "notes": "", "items": [], "has_center_title": False, "footer": "", "comments": [],
        "_slide_like": slide_like, "_width_pt": W, "_height_pt": H,
    }


def read_pdf(path, pic_dir=None, say=None, ocr_scanned=False):
    """A .pdf -> the pptread.read_deck shape: {"width", "height", "title", "sections", "slides": [...]}, plus
    "_originals": each page rendered once (for convert.py to crop a visual's exact picture from, and to show
    as the side-by-side original). ocr_scanned: read a scanned page's text with OCR."""
    import pdfplumber
    import pypdfium2 as pdfium
    say = say or (lambda m: None)
    pic_dir = Path(pic_dir) if pic_dir else Path(tempfile.mkdtemp(prefix="u2p_pdfpics_"))
    pic_dir.mkdir(parents=True, exist_ok=True)
    doc = pdfium.PdfDocument(str(path))
    try:
        with pdfplumber.open(str(path)) as pdf:
            n = len(pdf.pages)
            slides, originals = [], []
            for i, page in enumerate(pdf.pages, 1):
                say(f"Reading page {i} of {n}...")
                pil = doc[i - 1].render(scale=RENDER_SCALE).to_pil()
                orig_path = pic_dir / f"page{i:02d}_original.png"
                pil.save(orig_path)
                originals.append(str(orig_path))
                slides.append(read_page(page, i, pil, pic_dir, ocr_scanned, say))
            W = emu(max((s["_width_pt"] for s in slides), default=720))
            H = emu(max((s["_height_pt"] for s in slides), default=405))
    finally:
        doc.close()
    n_slide_like = sum(1 for s in slides if s["_slide_like"])
    file_slide_like = n_slide_like >= len(slides) / 2
    note = ("Read as a slide deck (one page became one slide)." if file_slide_like else
            "Read as a document (long pages were split across slides, like long text in a converted "
            "PowerPoint).")
    for s in slides:
        s["items"] = ([note] if s is slides[0] else []) + s["items"]
        # the deck is one size (the largest page), but each page keeps its own so a picture is cropped
        # out of that page's render with that page's scale, not the deck's
        s["page_w"], s["page_h"] = emu(s["_width_pt"]), emu(s["_height_pt"])
        s.pop("_slide_like", None)
        s.pop("_width_pt", None)
        s.pop("_height_pt", None)
    return {"width": W, "height": H, "title": "", "slides": slides, "sections": [],
            "_file_slide_like": file_slide_like, "_originals": originals}
