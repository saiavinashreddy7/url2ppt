"""Build the deck inside ANY uploaded .pptx template.

The template's title slide is kept (its text replaced), its sample slides are removed, and the
content slides are added using the template's own layouts, fonts, theme colours and slide size.
Positions are computed from the slide size, so 4:3 and 16:9 templates both work.

Slide types: bullets, section, two_column, table, chart, quote (see schema.py).
The template's own layouts are used where it has them (Section Header, Two Content / Comparison);
otherwise the slide is drawn inside the content area with theme colours.

Design rules applied everywhere: one content area with fixed margins, text sized to fit its box
(24 -> 14 pt), pictures never stretched or cropped, theme colours only, agenda slide for longer
decks, slide numbers where the template has a slide-number placeholder.
"""
import copy, math

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

TITLE_TYPES = (PH.TITLE, PH.CENTER_TITLE)
BODY_TYPES = (PH.BODY, PH.OBJECT)
SUB_TYPES = (PH.SUBTITLE, PH.BODY)
SKIP_NAMES = ("section", "title slide", "header", "blank", "divider", "agenda", "closing", "end", "thank")
BULLET_SIZES = (24, 22, 20, 18, 16, 14)  # largest that fits wins; 24 pt reads well from the back of a room


# ---------- text size estimate (also used by qa.py when PowerPoint is not available) ----------
def text_height_pt(lines, width_emu, size_pt, line_spacing=1.2, space_after=0.5, prefix=0):
    """Rough height in points that `lines` need in a box `width_emu` wide at `size_pt`."""
    width_pt = max(1.0, width_emu / 12700 - 14.4)          # minus the default left/right insets
    per_line = max(1, int(width_pt / (size_pt * 0.52)))     # average character is about half the font size
    n = sum(max(1, math.ceil((len(l) + prefix) / per_line)) for l in lines)
    return n * size_pt * line_spacing + len(lines) * size_pt * space_after + 14.4


def fit_size(lines, w, h, sizes=BULLET_SIZES, prefix=0):
    """The largest size from `sizes` at which the lines fit the box (or the smallest one)."""
    for s in sizes:
        if text_height_pt(lines, w, s, prefix=prefix) <= h / 12700:
            return s
    return sizes[-1]


# ---------- layouts ----------
def _ph_types(layout):
    return [p.placeholder_format.type for p in layout.placeholders]


def _has(layout, types):
    return any(t in types for t in _ph_types(layout))


def _pick_content_layout(prs):
    """Prefer 'Title and Content', then 'Title Only', then any title+body layout."""
    layouts = list(prs.slide_layouts)
    for l in layouts:
        n = l.name.lower()
        if "title and content" in n or n.strip() == "content":
            return l
    for l in layouts:
        if "title only" in l.name.lower() and _has(l, TITLE_TYPES):
            return l
    for l in layouts:
        n = l.name.lower()
        if _has(l, TITLE_TYPES) and _has(l, BODY_TYPES) and not any(w in n for w in SKIP_NAMES):
            return l
    for l in layouts:
        if _has(l, TITLE_TYPES) and not any(w in l.name.lower() for w in ("title slide", "blank")):
            return l
    return layouts[min(1, len(layouts) - 1)]


def _pick_title_layout(prs):
    for l in prs.slide_layouts:
        if "title slide" in l.name.lower():
            return l
    for l in prs.slide_layouts:
        if _has(l, (PH.CENTER_TITLE,)):
            return l
    return prs.slide_layouts[0]


def _pick_section_layout(prs):
    for l in prs.slide_layouts:
        if any(w in l.name.lower() for w in ("section", "divider")) and _has(l, TITLE_TYPES):
            return l
    return None


def _pick_two_layout(prs):
    for l in prs.slide_layouts:
        n = l.name.lower()
        bodies = [t for t in _ph_types(l) if t in BODY_TYPES]
        if ("two content" in n or "comparison" in n) and len(bodies) >= 2 and _has(l, TITLE_TYPES):
            return l
    return None


def layout_support(prs):
    """Which template layout each slide type uses (None = drawn on the content layout)."""
    sec, two = _pick_section_layout(prs), _pick_two_layout(prs)
    return {"bullets": _pick_content_layout(prs).name, "section": sec.name if sec else None,
            "two_column": two.name if two else None}


# ---------- small helpers ----------
def _drop_slide(prs, idx):
    sld = prs.slides._sldIdLst[idx]
    prs.part.drop_rel(sld.rId)
    prs.slides._sldIdLst.remove(sld)


def _set_text(shape, text):
    """Replace text but keep the first run's formatting. Each line of `text` becomes its own paragraph."""
    tf = shape.text_frame
    lines = (text or "").split("\n")
    runs = tf.paragraphs[0].runs
    if runs:
        runs[0].text = lines[0]
        for r in runs[1:]:
            r._r.getparent().remove(r._r)
        for extra in tf.paragraphs[1:]:
            extra._p.getparent().remove(extra._p)
        first = tf.paragraphs[0]._p
        for line in reversed(lines[1:]):  # copies of the first paragraph, same formatting
            p = copy.deepcopy(first)
            first.addnext(p)
            r = p.find(qn("a:r"))
            r.find(qn("a:t")).text = line
    else:
        tf.text = "\n".join(lines)


def _numbering(p, level, start=1):
    """Numbered paragraph (1. 2. 3.) at this indent level; top-level numbers start at `start`."""
    pPr = p._p.get_or_add_pPr()
    for tag in ("a:buNone", "a:buChar", "a:buAutoNum", "a:buBlip"):
        for el in pPr.findall(qn(tag)):
            pPr.remove(el)
    attrs = {"type": "arabicPeriod" if level == 0 else "alphaLcPeriod"}
    if level == 0 and start > 1:
        attrs["startAt"] = str(start)
    num = pPr.makeelement(qn("a:buAutoNum"), attrs)
    pPr.append(num)


def _fill_body(shape, lines, levels=None, numbered=False, start=1):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    levels = list(levels or [])
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        lv = levels[i] if i < len(levels) else 0
        if lv:
            p.level = lv
        if numbered:
            _numbering(p, lv, start)


MONO_FONT = "Consolas"


def _textbox(slide, x, y, w, h, lines, size, bold=False, accent=False, bullet=False, italic=False,
             align=None, anchor=None, levels=None, numbered=False, start=1, mono=None):
    tb = slide.shapes.add_textbox(Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    tf = tb.text_frame
    tf.word_wrap = True
    if anchor is not None:
        tf.vertical_anchor = anchor
    levels = list(levels or [])
    mono = list(mono or [])
    counters = [start - 1] + [0] * 4
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align is not None:
            p.alignment = align
        m = mono[i] if i < len(mono) else 0
        if m:  # a code line: monospace, no bullet, its own indent kept
            r = p.add_run()
            r.text = " " * (m - 1) + line
            r.font.size = Pt(max(10, round(size * 0.8)))
            r.font.name = MONO_FONT
            r.font.color.theme_color = MSO_THEME_COLOR.TEXT_1
            p.space_after = Pt(0)
            continue
        lv = levels[i] if i < len(levels) else 0
        if lv:  # sub-point: indented
            p._p.get_or_add_pPr().set("marL", str(int(Pt(24) * lv)))
        prefix = ""
        if numbered:
            counters[lv] += 1
            counters[lv + 1:] = [0] * (4 - lv)
            prefix = f"{counters[lv]}. " if lv == 0 else f"{chr(96 + min(counters[lv], 26))}. "
        elif bullet:
            prefix = "→  " if lv == 0 else "–  "
        r = p.add_run()
        r.text = prefix + line
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1 if accent else MSO_THEME_COLOR.TEXT_1
        p.space_after = Pt(size * 0.5)
    return tb


def _title_placeholder(slide):
    for p in slide.placeholders:
        if p.placeholder_format.type in TITLE_TYPES:
            return p
    return slide.shapes.title


def _body_placeholders(slide):
    return [p for p in slide.placeholders if p.placeholder_format.type in BODY_TYPES]


def _remove(shape):
    shape._element.getparent().remove(shape._element)


def _geom(shape):
    try:
        if shape.width or shape.height:  # lines have one side 0: count them as 3 pt thick
            return (int(shape.left or 0), int(shape.top or 0), max(int(shape.width or 0), 38100),
                    max(int(shape.height or 0), 38100))
    except (AttributeError, ValueError):
        pass
    return None


FOOT_TYPES = (PH.FOOTER, PH.DATE, PH.SLIDE_NUMBER)


def template_frame(slide, W, H):
    """Free area for drawn content on a slide, taken from the template itself:
    the left edge follows the title (same margin on the right), the top is under the title, and the bottom (and sides) stop
    before the template's own decorations: footer bars, lines, logos, page numbers.
    Returns (left, top, right, bottom, avoided) in EMU; avoided = names of the shapes it kept clear of."""
    title = _title_placeholder(slide)
    g = _geom(title) if title is not None else None
    left, right = W * 0.07, W * 0.93
    title_bottom = H * 0.2
    if g:
        tl, tt, _tw, th = g
        if W * 0.02 <= tl <= W * 0.2:
            left = tl
        right = W - left  # same margin on both sides; side decorations narrow it below
        title_bottom = tt + th
    top = max(title_bottom + H * 0.09, H * 0.2)  # room for the topic label under the title
    bottom = H * 0.93
    layout = slide.slide_layout
    shapes = [sh for sh in layout.shapes if not sh.is_placeholder or sh.placeholder_format.type in FOOT_TYPES]
    shapes += [sh for sh in layout.slide_master.shapes if not sh.is_placeholder]
    avoided = []
    for sh in shapes:
        sg = _geom(sh)
        if not sg:
            continue
        x, y, w, h = sg
        if w * h > W * H * 0.5 or y + h <= title_bottom + H * 0.01:  # background picture, or in the header
            continue
        if x + w <= left or x >= right:  # beside the content area
            continue
        if y >= H * 0.55 and h < H * 0.3:  # footer zone: stop the content above it
            if y - H * 0.02 < bottom:
                bottom = y - H * 0.02
                avoided.append(sh.name)
        elif w < W * 0.25 and y < bottom and y + h > top:  # side decoration: keep clear of it
            if x + w / 2 < W / 2 and x + w > left:
                left = x + w + W * 0.02
                avoided.append(sh.name)
            elif x + w / 2 >= W / 2 and x < right:
                right = x - W * 0.02
                avoided.append(sh.name)
    if bottom - top < H * 0.4 or right - left < W * 0.5:  # template too crowded: use safe defaults
        return W * 0.07, max(title_bottom + H * 0.09, H * 0.2), W * 0.93, H * 0.9, []
    return left, top, right, bottom, avoided


def _content_area(slide, W, H, body):
    """(left, top, width, height) where the content goes: the template's body placeholder when the layout
    has one, otherwise the free area of the template (template_frame)."""
    left, top, right, bottom, _ = template_frame(slide, W, H)
    if body is not None and body.width and body.height:  # the template's own text area, kept clear of
        bl, bt = max(body.left, left), body.top           # its footer and side decorations
        br, bb = min(body.left + body.width, right), min(body.top + body.height, bottom)
        if br - bl > W * 0.4 and bb - bt > H * 0.3:
            return bl, bt, br - bl, bb - bt
        return body.left, body.top, body.width, body.height
    return left, top, right - left, bottom - top


def _add_slide_number(slide):
    """Copy the layout's slide-number placeholder (python-pptx leaves it out) so numbers follow the template."""
    for ph in slide.slide_layout.placeholders:
        if ph.placeholder_format.type == PH.SLIDE_NUMBER:
            slide.shapes._spTree.append(copy.deepcopy(ph._element))
            return True
    return False


def _accent_bar(slide, x, y, w):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Emu(int(x)), Emu(int(y)), Emu(int(w)), Pt(2.5))
    bar.fill.solid()
    bar.fill.fore_color.theme_color = MSO_THEME_COLOR.ACCENT_1
    bar.line.fill.background()
    return bar


def _picture_box(img, left, top, width, height, has_text, n_lines=0):
    """Fit a picture to its shape: no stretching, no cropping.
    Returns (text_box, picture_rect) where text_box=(x, y, w, h) and picture_rect=(x, y, w, h)."""
    from PIL import Image
    with Image.open(img) as im:
        iw, ih = im.size
    ar = iw / ih
    gap = width * 0.04
    if not has_text:                       # picture only: use the whole content area
        text = (left, top, 0, 0)
        box = (left, top, width, height)
    elif ar >= 2.2 and n_lines <= 4:       # very wide (banner, timeline) and little text: text on top, picture below
        th = height * 0.38
        text = (left, top, width, th)
        box = (left, top + th + gap / 2, width, height - th - gap / 2)
    else:                                  # side by side; the column width follows the picture's shape
        frac = 0.52 if ar >= 1.3 else 0.42 if ar >= 0.8 else 0.32
        bw = width * frac
        text = (left, top, width - bw - gap, height)
        box = (left + width - bw, top, bw, height)
    bx, by, bw, bh = box
    scale = min(bw / iw, bh / ih)
    pw, ph = iw * scale, ih * scale
    return text, (bx + (bw - pw) / 2, by + (bh - ph) / 2, pw, ph)


# ---------- slide bodies by type ----------
def _bullets(s, body, rect, bullets, levels=None, numbered=False, start=1, mono=None):
    x, y, w, h = rect
    if mono and any(mono):  # code lines need their own font and indents: drawn text box
        if body is not None:
            _remove(body)
        lv = list(levels or [])
        sized = [(" " * (mono[i] - 1) if i < len(mono) and mono[i] else "    " * (lv[i] if i < len(lv) else 0)) + b
                 for i, b in enumerate(bullets)]
        _textbox(s, x, y, w, h, bullets, fit_size(sized, w, h, sizes=(20, 18, 16, 14, 12), prefix=3), bullet=True,
                 levels=levels, numbered=numbered, start=start, mono=mono)
        return
    if body is not None:
        body.left, body.top, body.width, body.height = int(x), int(y), int(w), int(h)
        _fill_body(body, bullets, levels, numbered, start)
    else:
        lv = list(levels or [])
        sized = [("    " * (lv[i] if i < len(lv) else 0)) + b for i, b in enumerate(bullets)]  # indents take room
        _textbox(s, x, y, w, h, bullets, fit_size(sized, w, h, prefix=3), bullet=True, levels=levels,
                 numbered=numbered, start=start)


def _two_column(s, rect, sl):
    x, y, w, h = rect
    gap = w * 0.05
    cw = (w - gap) / 2
    cols = [sl.get("left") or {}, sl.get("right") or {}]
    longest = max(cols, key=lambda c: sum(len(b) for b in c.get("bullets") or []))
    size = fit_size(longest.get("bullets") or [""], cw, h * 0.80, sizes=(18, 16, 14), prefix=3)
    for i, col in enumerate(cols):
        cx = x + i * (cw + gap)
        _textbox(s, cx, y, cw, h * 0.12, [col.get("heading") or ""], size + 2, bold=True, accent=True)
        _accent_bar(s, cx, y + h * 0.13, cw)
        _textbox(s, cx, y + h * 0.17, cw, h * 0.83, col.get("bullets") or [], size, bullet=True,
                 levels=col.get("levels"))


def _two_column_layout(s, sl):
    """Fill a template 'Two Content' / 'Comparison' layout: headings go first in each body."""
    bodies = sorted(_body_placeholders(s), key=lambda p: (p.left, p.top))
    for ph, col in zip(bodies[:2], [sl.get("left") or {}, sl.get("right") or {}]):
        lines = ([col["heading"]] if col.get("heading") else []) + (col.get("bullets") or [])
        levels = ([0] if col.get("heading") else []) + list(col.get("levels") or [])
        _fill_body(ph, lines, levels)
        if col.get("heading"):  # heading line: bold, accent colour, no bullet
            para = ph.text_frame.paragraphs[0]
            para._p.get_or_add_pPr().insert(0, para._p.makeelement(qn("a:buNone"), {}))
            for r in para.runs:
                r.font.bold = True
                r.font.color.theme_color = MSO_THEME_COLOR.ACCENT_1
    for extra in bodies[2:]:
        _remove(extra)


def _table(s, rect, tb):
    x, y, w, h = rect
    cols, rows = tb["columns"], tb["rows"]
    n_rows = len(rows) + 1
    size = 14 if n_rows <= 6 else 12 if n_rows <= 9 else 10
    row_h = min(h / n_rows, Pt(size * 2.6))
    shape = s.shapes.add_table(n_rows, len(cols), Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(row_h * n_rows)))
    table = shape.table
    header = tb.get("header", True) is not False
    table.first_row = header
    for r, values in enumerate([cols] + rows):
        table.rows[r].height = Emu(int(row_h))
        for c, v in enumerate(values):
            cell = table.cell(r, c)
            cell.text = str(v)
            cell.margin_left = cell.margin_right = Pt(6)
            cell.margin_top = cell.margin_bottom = Pt(3)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            for p in cell.text_frame.paragraphs:
                for run in p.runs:
                    run.font.size = Pt(size)
                    run.font.bold = header and r == 0
    for r, c, rs, cs in tb.get("merges") or []:  # merged cells of the original
        try:
            table.cell(r, c).merge(table.cell(r + rs - 1, c + cs - 1))
        except Exception:
            pass
    return shape


def layout_names(template):
    """Names of the template's layouts (for the per-slide layout choice)."""
    prs = Presentation(str(template)) if template else Presentation()
    return [l.name for l in prs.slide_layouts]


def _layout_named(prs, name):
    if not name:
        return None
    return next((l for l in prs.slide_layouts if l.name == name), None)


CHART_TYPES = {"column": XL_CHART_TYPE.COLUMN_CLUSTERED, "bar": XL_CHART_TYPE.BAR_CLUSTERED,
               "line": XL_CHART_TYPE.LINE_MARKERS, "pie": XL_CHART_TYPE.PIE,
               "stacked_column": XL_CHART_TYPE.COLUMN_STACKED, "stacked_bar": XL_CHART_TYPE.BAR_STACKED,
               "stacked_column_100": XL_CHART_TYPE.COLUMN_STACKED_100,
               "stacked_bar_100": XL_CHART_TYPE.BAR_STACKED_100, "area": XL_CHART_TYPE.AREA,
               "doughnut": XL_CHART_TYPE.DOUGHNUT}
ROUND = ("pie", "doughnut")


ACCENTS = (MSO_THEME_COLOR.ACCENT_1, MSO_THEME_COLOR.ACCENT_2, MSO_THEME_COLOR.ACCENT_3,
           MSO_THEME_COLOR.ACCENT_4, MSO_THEME_COLOR.ACCENT_5, MSO_THEME_COLOR.ACCENT_6)


def distinct_accents(prs):
    """The template's accent colours with repeats left out (some themes use one colour twice)."""
    import re
    from pptx.opc.constants import RELATIONSHIP_TYPE as RT
    try:
        part = next(r.target_part for r in prs.slide_masters[0].part.rels.values() if r.reltype == RT.THEME)
        xml = part.blob.decode("utf-8", "ignore")
    except Exception:
        return list(ACCENTS)
    seen, out = set(), []
    for i, tc in enumerate(ACCENTS, 1):
        m = re.search(rf"<a:accent{i}>\s*<a:\w+ (?:val|lastClr)=\"(\w+)\"", xml)
        v = m.group(1).upper() if m else f"#{i}"
        if v not in seen:
            seen.add(v)
            out.append(tc)
    return out or list(ACCENTS)


def _chart(s, rect, ch, accents=ACCENTS):
    x, y, w, h = rect
    data = CategoryChartData()
    data.categories = ch["categories"]
    for ser in ch["series"]:
        data.add_series(ser.get("name") or "Value", ser["values"])
    gf = s.shapes.add_chart(CHART_TYPES[ch["kind"]], Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)), data)
    chart = gf.chart
    chart.font.size = Pt(12)
    chart.font.color.theme_color = MSO_THEME_COLOR.TEXT_1  # readable on dark templates too
    round_ = ch["kind"] in ROUND
    if ch.get("title"):  # a converted chart keeps its own title
        chart.has_title = True
        chart.chart_title.text_frame.text = ch["title"]
        for p in chart.chart_title.text_frame.paragraphs:
            for r in p.runs:
                r.font.size = Pt(14)
                r.font.color.theme_color = MSO_THEME_COLOR.TEXT_1
    else:
        chart.has_title = False  # the slide title already says what the chart shows
    multi = len(ch["series"]) > 1
    chart.has_legend = multi or round_
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.RIGHT if round_ else XL_LEGEND_POSITION.BOTTOM
        chart.legend.include_in_layout = False
    plot = chart.plots[0]
    if not round_:
        plot.vary_by_categories = False  # one colour per series, not a rainbow
        if multi:  # each series its own theme colour, so they can be told apart
            for i, ser in enumerate(plot.series):
                color = accents[i % len(accents)]
                if ch["kind"] == "line":
                    ser.format.line.color.theme_color = color
                    ser.marker.format.fill.solid()
                    ser.marker.format.fill.fore_color.theme_color = color
                else:
                    ser.format.fill.solid()
                    ser.format.fill.fore_color.theme_color = color
    if round_:
        for i, point in enumerate(plot.series[0].points):  # each slice its own theme colour
            point.format.fill.solid()
            point.format.fill.fore_color.theme_color = accents[i % len(accents)]
        plot.has_data_labels = True
        plot.data_labels.show_percentage = True
        plot.data_labels.show_value = False
        plot.data_labels.number_format = "0%"
        plot.data_labels.number_format_is_linked = False
    elif not multi and len(ch["categories"]) <= 8:
        plot.has_data_labels = True
        plot.data_labels.show_value = True
        if ch["kind"] in ("column", "bar"):
            plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    if not round_:
        chart.value_axis.has_major_gridlines = True
        if ch.get("unit"):
            chart.value_axis.has_title = True
            chart.value_axis.axis_title.text_frame.text = ch["unit"]
        if ch.get("category_label"):
            chart.category_axis.has_title = True
            chart.category_axis.axis_title.text_frame.text = ch["category_label"]
    return gf


def _quote(s, rect, sl):
    x, y, w, h = rect
    q = sl.get("quote") or ""
    size = fit_size([q], w * 0.8, h * 0.6, sizes=(32, 28, 24, 20))
    _textbox(s, x + w * 0.1, y + h * 0.05, w * 0.8, h * 0.65, [f"“{q}”"], size, italic=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    if sl.get("author"):
        _textbox(s, x + w * 0.1, y + h * 0.74, w * 0.8, h * 0.12, [f"— {sl['author']}"], 18, accent=True,
                 align=PP_ALIGN.RIGHT)


def _section(prs, layout, content_layout, sl, W, H):
    sub = (sl.get("bullets") or [sl.get("takeaway") or ""])[0]
    if layout is not None:
        s = prs.slides.add_slide(layout)
        tp = _title_placeholder(s)
        if tp is not None:
            tp.text_frame.text = sl.get("title") or ""
        bodies = _body_placeholders(s)
        if bodies:
            if sub:
                bodies[0].text_frame.text = sub
            else:
                _remove(bodies[0])
            for extra in bodies[1:]:
                _remove(extra)
        return s
    s = prs.slides.add_slide(content_layout)  # no section layout: big centred title on the content layout
    tp = _title_placeholder(s)
    if tp is not None:
        tp.text_frame.text = sl.get("section") or sl.get("title") or ""
    for b in _body_placeholders(s):
        _remove(b)
    _textbox(s, W * 0.1, H * 0.38, W * 0.8, H * 0.14, [sl.get("title") or ""], 36, bold=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    if sub:
        _accent_bar(s, W * 0.42, H * 0.54, W * 0.16)
        _textbox(s, W * 0.15, H * 0.57, W * 0.7, H * 0.1, [sub], 18, accent=True, align=PP_ALIGN.CENTER)
    return s


def _agenda(slides):
    """Agenda lines: the deck's topic labels in order, or the slide titles when there are few labels."""
    seen, sections = set(), []
    for sl in slides:
        sec = (sl.get("section") or "").strip()
        if sec and sec.upper() not in seen and sec.upper() != "AGENDA":
            seen.add(sec.upper())
            sections.append(sec.title() if sec.isupper() else sec)
    if 3 <= len(sections) <= 8:
        return sections
    titles = [sl.get("title") or "" for sl in slides if sl.get("type") == "section"]
    if 3 <= len(titles) <= 8:
        return titles
    titles = [sl.get("title") or "" for sl in slides if sl.get("type", "bullets") != "section"]
    return titles if len(titles) <= 8 else []


# ---------- main ----------
def build_ppt(outline, shots, template, out_path, agenda=True, brand=None, alts=None):
    """brand: brand rules from brand.py (logo, fonts, accent colour), applied to the whole deck.
    agenda=False never adds a slide of its own (used for converted decks).
    alts: {picture key (slide timestamp): alt text} for the pictures (accessibility).
    A slide's "layout" (a layout name of the template) replaces the automatic layout choice."""
    alts = alts or {}
    prs = Presentation(str(template)) if template else Presentation()
    W, H = prs.slide_width, prs.slide_height
    content_layout = _pick_content_layout(prs)
    section_layout = _pick_section_layout(prs)
    two_layout = _pick_two_layout(prs)
    accents = distinct_accents(prs)

    # title slide: reuse the template's first slide when it has one
    if template and len(prs.slides) > 0:
        for i in range(len(prs.slides) - 1, 0, -1):
            _drop_slide(prs, i)
        t = prs.slides[0]
    else:
        t = prs.slides.add_slide(_pick_title_layout(prs))
    phs = list(t.placeholders)
    title_ph = next((p for p in phs if p.placeholder_format.type in TITLE_TYPES), None)
    sub_ph = next((p for p in phs if p is not title_ph and p.placeholder_format.type in SUB_TYPES), None)
    title_text = outline.get("title") or "Untitled"
    if title_ph is not None:
        _set_text(title_ph, title_text)
    else:
        text_shapes = [s for s in t.shapes if s.has_text_frame]
        if text_shapes:
            _set_text(text_shapes[0], title_text)
            if len(text_shapes) > 1:
                sub_ph = text_shapes[1]
    if sub_ph is not None:
        _set_text(sub_ph, outline.get("subtitle") or "")

    slides = list(outline.get("slides") or [])
    content_count = sum(1 for sl in slides if sl.get("type", "bullets") != "section")
    if agenda and content_count >= 6:
        items = _agenda(slides)
        if items:
            slides.insert(0, {"type": "bullets", "section": "AGENDA", "title": "Agenda", "bullets": items,
                              "timestamp": "__agenda__"})

    for sl in slides:
        kind = sl.get("type") or "bullets"
        chosen = _layout_named(prs, sl.get("layout"))
        if kind == "section":
            s = _section(prs, chosen or section_layout, content_layout, sl, W, H)
            _add_slide_number(s)
            if sl.get("notes"):
                s.notes_slide.notes_text_frame.text = sl["notes"]
            continue

        img = shots.get(sl.get("timestamp"))
        use_two_layout = kind == "two_column" and two_layout is not None and not img  # a picture needs the drawn version
        if chosen is not None:
            use_two_layout = kind == "two_column" and chosen is two_layout and not img
        s = prs.slides.add_slide(chosen or (two_layout if use_two_layout else content_layout))
        tp = _title_placeholder(s)
        if tp is not None:
            tp.text_frame.text = sl.get("title") or ""
        elif sl.get("title"):  # a chosen layout without a title area: the title is drawn at the top
            _textbox(s, W * 0.05, H * 0.04, W * 0.9, H * 0.12, [sl["title"]], 28, bold=True,
                     anchor=MSO_ANCHOR.MIDDLE)
        pic_ph = next((p for p in s.placeholders if p.placeholder_format.type == PH.PICTURE), None)
        bodies = _body_placeholders(s)
        body = bodies[0] if bodies and not use_two_layout else None
        left, top, width, height = _content_area(s, W, H, body)
        takeaway = sl.get("takeaway") or ""
        if takeaway:  # keep room for the takeaway line under the content
            height -= H * 0.07
        bullets = sl.get("bullets") or []

        if body is None and not use_two_layout and sl.get("section") \
                and sl["section"].strip().lower() != (sl.get("title") or "").strip().lower():
            _textbox(s, left, top - H * 0.065, width, H * 0.05, [sl["section"].upper()], 14, True, accent=True)

        has_content = bool(bullets) if kind == "bullets" else True
        rect = (left, top, width, height)
        if img and pic_ph is not None:  # the layout's own picture area: the picture fits inside it (not cropped)
            from PIL import Image
            with Image.open(img) as im:
                iw, ih = im.size
            bx, by, bw, bh = pic_ph.left, pic_ph.top, pic_ph.width, pic_ph.height
            sc = min(bw / iw, bh / ih)
            px, py, pw, ph = bx + (bw - iw * sc) / 2, by + (bh - ih * sc) / 2, iw * sc, ih * sc
            _remove(pic_ph)
            if body is None:  # text beside the picture area
                if bx > left + width / 2:
                    width = bx - left - W * 0.02
                elif bx + bw < left + width / 2:
                    width, left = left + width - (bx + bw) - W * 0.02, bx + bw + W * 0.02
            rect = (left, top, width, height)
        elif img:
            n_lines = len(bullets) + sum(len((sl.get(c) or {}).get("bullets") or []) for c in ("left", "right"))
            rect, (px, py, pw, ph) = _picture_box(img, left, top, width, height, has_content, n_lines)
        elif pic_ph is not None:
            _remove(pic_ph)

        if use_two_layout:
            _two_column_layout(s, sl)
        elif kind == "bullets":
            if bullets:
                _bullets(s, body, rect, bullets, sl.get("levels"), sl.get("numbered"), sl.get("number_start") or 1,
                         sl.get("mono"))
            elif body is not None:
                _remove(body)
        else:
            if body is not None:
                _remove(body)
            if kind == "two_column":
                _two_column(s, rect, sl)
            elif kind == "table":
                _table(s, rect, sl["table"])
            elif kind == "chart":
                _chart(s, rect, sl["chart"], accents)
            elif kind == "quote":
                _quote(s, rect, sl)

        if img:
            pic = s.shapes.add_picture(str(img), Emu(int(px)), Emu(int(py)), Emu(int(pw)), Emu(int(ph)))
            pic.line.color.theme_color = MSO_THEME_COLOR.ACCENT_1
            pic.line.width = Pt(2)
            pic.name = f"Slide picture {sl.get('timestamp')}"
            alt = alts.get(sl.get("timestamp")) or sl.get("alt") or ""
            if alt:
                pic._element.nvPicPr.cNvPr.set("descr", alt[:2000])
        if takeaway:
            _textbox(s, left, top + height + H * 0.015, width, H * 0.055, [takeaway], 14, True, accent=True)
        _add_slide_number(s)
        if sl.get("notes"):
            s.notes_slide.notes_text_frame.text = sl["notes"]

    hidden = [bool(sl.get("hidden")) for sl in slides]
    for sld, hide in zip(list(prs.slides)[1:], hidden):  # slide 1 is the cover
        if hide:
            sld._element.set("show", "0")

    resources = outline.get("resources") or []
    if resources:
        s = prs.slides.add_slide(content_layout)
        tp = _title_placeholder(s)
        if tp is not None:
            tp.text_frame.text = "Resources"
        bodies = _body_placeholders(s)
        body = bodies[0] if bodies else None
        left, top, width, height = _content_area(s, W, H, body)
        _bullets(s, body, (left, top, width, height), resources[:12])
        _add_slide_number(s)

    if brand:
        from . import brand as brand_rules
        brand_rules.apply(prs, brand)
    prs.save(str(out_path))
    return out_path
