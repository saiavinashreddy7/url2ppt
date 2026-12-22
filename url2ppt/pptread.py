"""Read everything out of a user's PowerPoint, exactly as it is, for conversion into another template.

For each slide: the title, text blocks with their paragraphs (indent level, numbering, links), tables
(every cell), charts (type, categories, series names and values, titles), pictures (with their crop
applied), speaker notes, hidden flag, and "visuals": parts that cannot be rebuilt from data (SmartArt,
diagrams made of shapes and connectors, embedded objects, unsupported charts). Visuals are later copied
as an exact picture of that part of the original slide.

Also read: bold/italic/underline/colour inside a line and each line's font (re-applied after the build),
alt text of pictures, merged table cells, footer text, PowerPoint sections, comments (listed in the report),
charts stored as embedded objects (embedded.py), and an editable version of every visual (its text with
levels, code lines with their indents) for when the user prefers text over the exact picture.

Nothing here uses an AI: the text is copied character for character.
"""
import io
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.dml import MSO_COLOR_TYPE
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.oxml.ns import qn

TITLE_PH = (PH.TITLE, PH.CENTER_TITLE, PH.VERTICAL_TITLE)
SKIP_PH = (PH.FOOTER, PH.DATE, PH.SLIDE_NUMBER, PH.HEADER)
DIAGRAM_URI = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
SMALL_PICTURE = 0.012   # pictures under 1.2% of the slide are icons/bullets
NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}

# chart type name (python-pptx XL_CHART_TYPE) -> our chart kind
CHART_MAP = [("COLUMN_STACKED_100", "stacked_column_100"), ("BAR_STACKED_100", "stacked_bar_100"),
             ("COLUMN_STACKED", "stacked_column"), ("BAR_STACKED", "stacked_bar"),
             ("COLUMN", "column"), ("BAR", "bar"), ("LINE", "line"), ("PIE", "pie"), ("DOUGHNUT", "doughnut"),
             ("AREA", "area")]
THREE_D = "THREE_D_"


def clean(text):
    """Text as shown: line breaks inside a paragraph become spaces, outer spaces removed."""
    return " ".join((text or "").replace("\v", " ").replace("\x0b", " ").split())


def fmt_num(v):
    return f"{v:g}" if isinstance(v, (int, float)) else str(v)


def _rect(sh):
    try:
        return [int(sh.left or 0), int(sh.top or 0), int(sh.width or 0), int(sh.height or 0)]
    except (AttributeError, ValueError, TypeError):
        return [0, 0, 0, 0]


def _ph_type(sh):
    try:
        return sh.placeholder_format.type if sh.is_placeholder else None
    except (AttributeError, ValueError):
        return None


def _font_name(r):
    face = r.font.name
    if face is None:
        latin = r._r.find(qn("a:rPr") + "/" + qn("a:latin"))
        face = latin.get("typeface") if latin is not None else None
    return face if face and not face.startswith("+") else None  # "+mn-lt" = the theme font: not a choice


def _run_style(r):
    """Explicit formatting of a run that carries meaning: bold, italic, underline, strike, colour, super/sub."""
    st = {}
    f = r.font
    if f.bold:
        st["b"] = 1
    if f.italic:
        st["i"] = 1
    if f.underline:
        st["u"] = 1
    rPr = r._r.find(qn("a:rPr"))
    if rPr is not None:
        if rPr.get("strike") in ("sngStrike", "dblStrike"):
            st["s"] = 1
        try:
            base = int(rPr.get("baseline") or 0)
        except ValueError:
            base = 0
        if base:
            st["sup"] = 30000 if base > 0 else -25000
    try:
        if f.color and f.color.type == MSO_COLOR_TYPE.RGB:
            rgb = str(f.color.rgb)
            ch = [int(rgb[i:i + 2], 16) for i in (0, 2, 4)]
            if max(ch) - min(ch) >= 40:  # a real colour, not black/grey/white (the template sets those)
                st["c"] = rgb
    except Exception:
        pass
    return st


def _styles_and_font(p):
    """([[phrase, style], ...], font) of a paragraph: runs with the same explicit style are joined."""
    groups, fonts = [], {}
    for r in p.runs:
        if not r.text:
            continue
        st = _run_style(r)
        if groups and groups[-1][1] == st:
            groups[-1][0] += r.text
        else:
            groups.append([r.text, st])
        face = _font_name(r)
        if face and r.text.strip():
            fonts[face] = fonts.get(face, 0) + len(r.text.strip())
    styles = [[clean(t), st] for t, st in groups if st and len(clean(t)) >= 1]
    font = max(fonts, key=fonts.get) if fonts else ""
    return styles, font


def _paras(tf):
    """Paragraphs of a text frame: [{"text", "level", "numbered", "plain", "links": [(text, url)],
    "styles": [[phrase, style]], "font"}] (empty ones skipped)."""
    out = []
    for p in tf.paragraphs:
        lines = [clean(x) for x in p.text.replace("\x0b", "\v").split("\v")]
        lines = [x for x in lines if x]
        if not lines:
            continue
        pPr = p._p.pPr
        numbered = pPr is not None and pPr.find(qn("a:buAutoNum")) is not None
        plain = pPr is not None and pPr.find(qn("a:buNone")) is not None  # explicitly no bullet (a heading line)
        links = []
        for r in p.runs:
            try:
                url = r.hyperlink.address
            except Exception:
                url = None
            if url and clean(r.text):
                links.append([clean(r.text), url])
        styles, font = _styles_and_font(p)
        for i, line in enumerate(lines):  # a line break inside a paragraph starts a new line on the slide
            out.append({"text": line, "level": int(p.level or 0), "numbered": numbered and i == 0,
                        "plain": plain or i > 0, "links": links if i == 0 else [],
                        "styles": [s for s in styles if s[0] in line], "font": font})
    return out


def _code_paras(tf):
    """Code lines with their indents kept: same lines as _paras, each with "mono" = leading spaces + 1."""
    out = []
    for p in tf.paragraphs:
        for raw in p.text.replace("\x0b", "\v").split("\v"):
            raw = raw.replace("\t", "    ").replace("\xa0", " ").rstrip()
            if clean(raw):
                out.append({"text": clean(raw), "level": 0, "mono": len(raw) - len(raw.lstrip(" ")) + 1,
                            "links": [], "styles": [], "font": ""})
    return out


MONO = ("courier", "consolas", "lucida console", "monaco", "menlo", "mono", "source code", "fira code",
        "cascadia", "inconsolata", "andale")


def _is_code(tf):
    """Text set in a monospace font (code samples): its line breaks and indents matter, so it is copied
    as an exact picture."""
    total = mono = 0
    for p in tf.paragraphs:
        for r in p.runs:
            n = len(r.text.strip())
            if not n:
                continue
            total += n
            face = r.font.name
            if face is None:
                latin = r._r.find(qn("a:rPr") + "/" + qn("a:latin"))
                face = latin.get("typeface") if latin is not None else ""
            if any(m in (face or "").lower() for m in MONO):
                mono += n
    return total > 0 and mono / total >= 0.6


def _columns(tf):
    """Number of text columns set on a text box (Format Shape > Columns)."""
    bp = tf._txBody.find(qn("a:bodyPr"))
    try:
        return int(bp.get("numCol", "1")) if bp is not None else 1
    except ValueError:
        return 1


def _text_rect(rect, tf, paras):
    """The area the text really covers: text that runs past the bottom of its box still counts."""
    from .pptgen import text_height_pt
    size = 18
    for p in tf.paragraphs:
        for r in p.runs:
            if r.font.size:
                size = r.font.size.pt
                break
        else:
            continue
        break
    need = int(text_height_pt([p["text"] for p in paras], rect[2], size) * 12700)
    return [rect[0], rect[1], rect[2], max(rect[3], need)]


def _is_connector(sh):
    return sh._element.tag == qn("p:cxnSp")


def _is_picture(sh):
    try:
        sh.image  # Picture, PlaceholderPicture
        return True
    except Exception:
        return False


def _graphic_uri(sh):
    gd = sh._element.find(".//" + qn("a:graphicData"))
    return gd.get("uri") if gd is not None else ""


DGM = "{http://schemas.openxmlformats.org/drawingml/2006/diagram}"


def _smartart_paras(slide, sh):
    """Text inside a SmartArt diagram (stored in its data part), in the diagram's own order, with levels
    from its tree (a sub-item of an item is one level deeper)."""
    rel = sh._element.find(f".//{DGM}relIds")
    if rel is None:
        return []
    rid = rel.get(qn("r:dm"))
    try:
        root = etree.fromstring(slide.part.related_part(rid).blob)
    except Exception:
        return []

    def texts_of(pt):
        out = []
        for p in pt.iter(qn("a:p")):
            t = clean("".join(x.text or "" for x in p.iter(qn("a:t"))))
            if t:
                out.append(t)
        return out

    pts = {pt.get("modelId"): pt for pt in root.iter(f"{DGM}pt")}
    kids = {}
    for c in root.iter(f"{DGM}cxn"):
        if (c.get("type") or "parOf") == "parOf":
            kids.setdefault(c.get("srcId"), []).append((int(c.get("srcOrd") or 0), c.get("destId")))
    doc = next((k for k, pt in pts.items() if pt.get("type") == "doc"), None)
    out, seen = [], set()

    def walk(mid, depth):
        for _, child in sorted(kids.get(mid, [])):
            pt = pts.get(child)
            if pt is None or child in seen or (pt.get("type") or "node") not in ("node", "asst"):
                continue
            seen.add(child)
            for t in texts_of(pt):
                out.append({"text": t, "level": max(0, min(4, depth)), "links": [], "styles": [], "font": ""})
            walk(child, depth + 1)

    if doc:
        walk(doc, 0)
    if not out:  # no tree: every text in order
        for pt in pts.values():
            if (pt.get("type") or "node") in ("node", "asst"):
                out += [{"text": t, "level": 0, "links": [], "styles": [], "font": ""} for t in texts_of(pt)]
    return out


def _all_paras(sh):
    """Every paragraph of text inside a shape or group (for visuals), in reading order."""
    out = []
    if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
        for c in sorted(sh.shapes, key=lambda x: (_rect(x)[1], _rect(x)[0])):
            out += _all_paras(c)
    elif getattr(sh, "has_text_frame", False) and sh.has_text_frame:
        out += _code_paras(sh.text_frame) if _is_code(sh.text_frame) else _paras(sh.text_frame)
    elif getattr(sh, "has_table", False) and sh.has_table:
        out += [{"text": clean(c.text), "level": 0, "links": [], "styles": [], "font": ""}
                for r in sh.table.rows for c in r.cells if clean(c.text)]
    return out


def _visual(rect, why, paras=None, texts=None, editable=True):
    """Something copied as an exact picture. "parts" keeps its text in order for the editable version."""
    paras = paras or []
    return {"rect": rect, "why": why, "texts": texts if texts is not None else [p["text"] for p in paras],
            "parts": [[rect, paras]] if editable and paras else [], "editable": bool(editable and paras)}


def _leaves(group):
    for c in group.shapes:
        if c.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _leaves(c)
        else:
            yield c


def _save_picture(sh, out_dir, stem):
    """Save the picture with its crop applied. Returns the file path, or None if it can't be read."""
    from PIL import Image
    img = sh.image
    blob, ext = img.blob, (img.ext or "png").lower()
    crops = [getattr(sh, a, 0) or 0 for a in ("crop_left", "crop_top", "crop_right", "crop_bottom")]
    try:
        with Image.open(io.BytesIO(blob)) as im:
            im.load()
            if any(abs(c) > 1e-4 for c in crops):
                w, h = im.size
                l, t, r, b = crops
                box = (max(0, int(w * l)), max(0, int(h * t)), min(w, int(w * (1 - r))), min(h, int(h * (1 - b))))
                if box[2] - box[0] > 2 and box[3] - box[1] > 2:
                    im = im.crop(box)
                path = Path(out_dir) / f"{stem}.png"
                im.save(path)
                return str(path)
            if ext not in ("png", "jpg", "jpeg", "gif", "bmp"):
                path = Path(out_dir) / f"{stem}.png"
                im.save(path)
                return str(path)
    except Exception:
        return None  # EMF/WMF/SVG etc.: copied as a picture of the slide instead
    path = Path(out_dir) / f"{stem}.{ext}"
    path.write_bytes(blob)
    return str(path)


def _chart(sh):
    """Chart data, or {"ok": False, "why": ...} when it can't be rebuilt exactly."""
    ch = sh.chart
    info = {"rect": _rect(sh), "ok": False, "why": "", "title": "", "unit": "", "category_label": ""}
    try:
        if ch.has_title and ch.chart_title.has_text_frame:
            info["title"] = clean(ch.chart_title.text_frame.text)
    except Exception:
        pass
    for axis, key in (("value_axis", "unit"), ("category_axis", "category_label")):
        try:
            ax = getattr(ch, axis)
            if ax.has_title:
                info[key] = clean(ax.axis_title.text_frame.text)
        except Exception:
            pass
    plots = list(ch.plots)
    try:
        name = ch.chart_type.name if ch.chart_type is not None else ""
    except Exception:
        name = ""
    info["xl"] = name
    texts = [info["title"], info["unit"], info["category_label"]]
    try:
        cats = plots[0].categories
        labels = [" / ".join(clean(x) for x in t) for t in cats.flattened_labels] if cats.depth > 1 \
            else [clean(str(c)) for c in cats]
        series = [{"name": clean(s.name or ""), "values": list(s.values)} for p in plots for s in p.series]
    except Exception as e:
        info.update(why=f"chart data could not be read ({e.__class__.__name__})", texts=[t for t in texts if t])
        return info
    info["categories"], info["series"] = labels, series
    texts += labels + [s["name"] for s in series] + [fmt_num(v) for s in series for v in s["values"] if v is not None]
    info["texts"] = [t for t in texts if t]
    kind = next((k for prefix, k in CHART_MAP if name.replace(THREE_D, "").startswith(prefix)), None)
    if len(plots) > 1:
        info["why"] = "combined chart (more than one chart type)"
    elif kind is None:
        info["why"] = f"chart type {name or 'unknown'} has no equal in the builder"
    elif len(labels) < 2:
        info["why"] = "chart with fewer than 2 categories"
    elif any(v is None for s in series for v in s["values"]):
        info["why"] = "chart with empty values"
    elif any(len(s["values"]) != len(labels) for s in series):
        info["why"] = "chart series of different lengths"
    elif kind in ("pie", "doughnut") and len(series) > 1:
        info["why"] = "pie chart with more than one series"
    else:
        info.update(ok=True, kind=kind, three_d=name.startswith(THREE_D))
    return info


def _table(sh):
    rows, merges = [], []
    for ri, r in enumerate(sh.table.rows):
        row = []
        for ci, c in enumerate(r.cells):
            if c.is_merge_origin:
                merges.append([ri, ci, int(c.span_height), int(c.span_width)])
            row.append(clean(c.text_frame.text.replace("\n", " ")) if not c.is_spanned else "")
        rows.append(row)
    try:
        header = bool(sh.table.first_row)
    except Exception:
        header = True
    return {"rect": _rect(sh), "rows": rows, "merged": bool(merges), "merges": merges, "header": header}


def _alt_text(sh):
    el = sh._element.find(".//" + qn("p:cNvPr"))
    if el is None:
        return ""
    return clean(el.get("descr") or el.get("title") or "")


def _sections(prs):
    """PowerPoint sections: [{"name", "slides": [slide numbers]}] ([] when the deck has none)."""
    ids = {int(s.get("id")): n for n, s in enumerate(prs.slides._sldIdLst, 1)}
    out = []
    for sec in prs.part._element.iter("{http://schemas.microsoft.com/office/powerpoint/2010/main}section"):
        nums = [ids[int(x.get("id"))] for x in sec.iter("{http://schemas.microsoft.com/office/powerpoint/2010/main}sldId")
                if int(x.get("id")) in ids]
        out.append({"name": sec.get("name") or "", "slides": nums})
    return out


def _local(el):
    return el.tag.split("}")[-1] if isinstance(el.tag, str) else ""


def _comment_authors(prs):
    names = {}
    for rel in prs.part.rels.values():
        if rel.reltype.endswith(("/commentAuthors", "/authors")):
            try:
                root = etree.fromstring(rel.target_part.blob)
            except Exception:
                continue
            for a in root.iter():
                if _local(a) in ("cmAuthor", "author") and a.get("id") is not None:
                    names[a.get("id")] = a.get("name") or a.get("initials") or ""
    return names


def _comments(slide, authors):
    """Comments on a slide (old and new PowerPoint comments): [{"author", "text"}]."""
    out = []
    for rel in slide.part.rels.values():
        if not rel.reltype.endswith("/comments"):
            continue
        try:
            root = etree.fromstring(rel.target_part.blob)
        except Exception:
            continue
        for cm in root.iter():
            if _local(cm) != "cm":
                continue
            parts = [t.text or "" for t in cm.iter() if _local(t) in ("text", "t") and t.text]
            text = clean(" ".join(parts))
            if text:
                out.append({"author": authors.get(cm.get("authorId"), ""), "text": text})
            for reply in cm.iter():  # replies of new comments
                if _local(reply) == "reply":
                    rt = clean(" ".join(t.text or "" for t in reply.iter() if _local(t) == "t"))
                    if rt:
                        out.append({"author": authors.get(reply.get("authorId"), ""), "text": "Reply: " + rt})
    return out


P14_MEDIA = "{http://schemas.microsoft.com/office/powerpoint/2010/main}media"
MIME_EXT = {"video/mp4": ".mp4", "video/x-msvideo": ".avi", "video/quicktime": ".mov",
           "video/x-ms-wmv": ".wmv", "audio/mpeg": ".mp3", "audio/wav": ".wav", "audio/x-wav": ".wav"}


def _read_media(sh, media_dir, tag):
    """An embedded video/audio's (own file, poster picture) saved under media_dir, or None (no poster, or the
    media is only linked to an external file, not embedded -- nothing to carry over)."""
    try:
        poster = sh.poster_frame
        if poster is None:
            return None
        el = sh._element
        ext_media = el.find(".//" + P14_MEDIA)
        rId = ext_media.get(qn("r:embed")) if ext_media is not None else None
        if rId is None:
            vf = el.find(".//" + qn("a:videoFile")) or el.find(".//" + qn("a:audioFile")) \
                or el.find(".//" + qn("a:wavAudioFile"))
            rId = vf.get(qn("r:link")) if vf is not None else None
        if not rId:
            return None
        rel = sh.part.rels[rId]
        if rel.is_external:
            return None
        part = rel.target_part
        media_dir.mkdir(parents=True, exist_ok=True)
        vpath = media_dir / f"{tag}{MIME_EXT.get(part.content_type, '.bin')}"
        vpath.write_bytes(part.blob)
        ppath = media_dir / f"{tag}_poster.{poster.ext or 'png'}"
        ppath.write_bytes(poster.blob)
        return {"video": str(vpath), "poster": str(ppath), "mime": part.content_type}
    except Exception:
        return None


def read_deck(path, pic_dir, say=None):
    """Read a .pptx. Returns {"width", "height", "title", "sections", "slides": [...]} (see module doc).
    say: progress callback ("Reading slide 3 of 40..."); it may raise to cancel."""
    say = say or (lambda m: None)
    prs = Presentation(str(path))
    W, H = prs.slide_width, prs.slide_height
    Path(pic_dir).mkdir(parents=True, exist_ok=True)
    media_dir = Path(pic_dir).parent / "media"
    authors = _comment_authors(prs)
    slides = []
    total = len(prs.slides)
    for n, slide in enumerate(prs.slides, 1):
        say(f"Reading slide {n} of {total}...")
        s = {"n": n, "layout": slide.slide_layout.name, "hidden": slide._element.get("show") == "0",
             "title": "", "subtitle": [], "blocks": [], "tables": [], "charts": [], "pictures": [], "visuals": [],
             "notes": "", "items": [], "has_center_title": False, "footer": "", "comments": _comments(slide, authors)}
        el = slide._element
        timing = el.find(qn("p:timing"))
        if timing is not None and timing.find(".//" + qn("p:par")) is not None:
            s["items"].append("Animations are not carried over.")
        trans = el.find(qn("p:transition"))
        if trans is None:  # transitions can sit inside mc:AlternateContent
            trans = el.find(".//" + qn("p:transition"))
        if trans is not None:
            s["transition_xml"] = etree.tostring(trans).decode("utf-8")
        shape_texts, connectors, pic_no = [], [], 0
        for sh in slide.shapes:
            pht = _ph_type(sh)
            if pht == PH.FOOTER and sh.has_text_frame:
                s["footer"] = clean(sh.text_frame.text)
                continue
            if pht in SKIP_PH:
                continue
            rect = _rect(sh)
            if pht in TITLE_PH and sh.has_text_frame:
                t = " ".join(p["text"] for p in _paras(sh.text_frame))
                if t and not s["title"]:
                    s["title"] = t
                    s["title_links"] = [l for p in _paras(sh.text_frame) for l in p["links"]]
                    s["has_center_title"] = s["has_center_title"] or pht == PH.CENTER_TITLE
                    continue
            if pht == PH.SUBTITLE and sh.has_text_frame:
                s["has_center_title"] = True
                s["subtitle"] += _paras(sh.text_frame)
                s["subtitle_rect"] = rect
                continue
            if getattr(sh, "has_chart", False) and sh.has_chart:
                c = _chart(sh)
                if c["ok"]:
                    s["charts"].append(c)
                else:
                    s["visuals"].append(_visual(rect, c["why"], texts=c.get("texts", []), editable=False))
                continue
            if getattr(sh, "has_table", False) and sh.has_table:
                s["tables"].append(_table(sh))
                continue
            if _graphic_uri(sh) == DIAGRAM_URI:
                s["visuals"].append(_visual(rect, "SmartArt diagram", _smartart_paras(slide, sh)))
                continue
            if sh.shape_type in (MSO_SHAPE_TYPE.EMBEDDED_OLE_OBJECT, MSO_SHAPE_TYPE.LINKED_OLE_OBJECT):
                c = None
                try:
                    from .embedded import read_chart
                    c = read_chart(sh.ole_format.blob)
                except Exception:
                    c = None
                if c and c["ok"]:
                    c["rect"] = rect
                    s["charts"].append(c)
                    s["items"].append("A chart stored as an embedded object was rebuilt as an editable chart "
                                      "from its own data.")
                else:
                    why = c["why"] if c and c.get("why") else "embedded object"
                    s["visuals"].append(_visual(rect, why, texts=(c or {}).get("texts", []), editable=False))
                continue
            if sh.shape_type == MSO_SHAPE_TYPE.MEDIA:
                media = _read_media(sh, media_dir, f"s{s['n']:02d}") if "media" not in s else None
                if media:
                    s["media"] = media
                    s["items"].append("A video or sound is kept, playable, in place of its preview picture.")
                else:
                    s["items"].append("A video or sound is not carried over (its preview picture is kept).")
                s["visuals"].append(_visual(rect, "video or sound (preview picture)", editable=False))
                continue
            if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
                leaves = list(_leaves(sh))
                plain = all((l.shape_type == MSO_SHAPE_TYPE.TEXT_BOX or _ph_type(l) is not None) for l in leaves)
                if plain:
                    paras = []
                    for l in sorted(leaves, key=lambda x: (_rect(x)[1], _rect(x)[0])):
                        if l.has_text_frame:
                            paras += _paras(l.text_frame)
                    if paras:
                        s["blocks"].append({"rect": rect, "paras": paras, "name": sh.name})
                else:
                    gp = _all_paras(sh)
                    pics = any(_is_picture(l) for l in leaves)
                    s["visuals"].append(_visual(rect, "grouped drawing", gp, editable=not pics))
                continue
            if _is_connector(sh):
                connectors.append(rect)
                continue
            if _is_picture(sh):
                area = rect[2] * rect[3] / (W * H)
                pic_no += 1
                if area < SMALL_PICTURE:
                    s["items"].append(f"A small icon ({sh.name}) is left out.")
                    s.setdefault("icons", []).append(rect)
                    continue
                p = _save_picture(sh, pic_dir, f"s{n:02d}_p{pic_no}")
                if p:
                    s["pictures"].append({"rect": rect, "path": p, "alt": _alt_text(sh)})
                else:
                    v = _visual(rect, "picture format (EMF/WMF/SVG)", editable=False)
                    v["alt"] = _alt_text(sh)
                    s["visuals"].append(v)
                continue
            if sh.has_text_frame:
                paras = _paras(sh.text_frame)
                if not paras:
                    continue
                if _is_code(sh.text_frame):
                    s["visuals"].append(_visual(rect, "code sample (keeps its line breaks and indents)",
                                                _code_paras(sh.text_frame)))
                    continue
                if _columns(sh.text_frame) >= 3:  # text laid out in 3+ columns: the layout carries meaning
                    s["visuals"].append(_visual(rect, "text set in columns", paras))
                    continue
                if pht is None and sh.shape_type in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.FREEFORM):
                    shape_texts.append({"rect": rect, "paras": paras, "name": sh.name})
                else:
                    s["blocks"].append({"rect": rect, "paras": paras, "name": sh.name, "ph": bool(pht),
                                        "columns": _columns(sh.text_frame),
                                        "area": _text_rect(rect, sh.text_frame, paras)})
        # shapes with text joined by connectors, or 3+ text shapes: a diagram -> exact picture
        if connectors or len(shape_texts) >= 3:
            rects = [b["rect"] for b in shape_texts] + connectors
            if rects:
                v = _visual(_union(rects), "diagram drawn with shapes",
                            texts=[p["text"] for b in shape_texts for p in b["paras"]])
                v["parts"] = [[b["rect"], b["paras"]] for b in shape_texts]
                v["editable"] = bool(shape_texts)
                s["visuals"].append(v)
        else:
            s["blocks"] += shape_texts
        # a text box repeating the title at the top (laid over the title) is the title itself
        if s["title"]:
            dup = [b for b in s["blocks"] if b["rect"][1] < H * 0.25
                   and " ".join(p["text"] for p in b["paras"]) == s["title"]]
            for b in dup:
                s["blocks"].remove(b)
            if dup:
                s["items"].append("A second copy of the title (a text box over it) is shown once.")
        # text lying on top of a diagram belongs to it (labels, callouts): copy it with the diagram
        changed = True
        while changed and s["visuals"]:
            changed = False
            for v in s["visuals"]:
                vr = v["rect"]
                if vr[2] * vr[3] > W * H * 0.7:  # a full-slide drawing: don't swallow the slide's text
                    continue
                for b in list(s["blocks"]):
                    br = b.get("area") or b["rect"]
                    ov = _overlap(br, vr)
                    # the text lies on the drawing, or the drawing sits inside the text area (text around it)
                    if ov > 0.15 * max(1, br[2] * br[3]) or ov > 0.5 * max(1, vr[2] * vr[3]):
                        s["blocks"].remove(b)
                        v["texts"] = v["texts"] + [p["text"] for p in b["paras"]]
                        v["parts"] = v["parts"] + [[br, b["paras"]]]
                        v["rect"] = _union([vr, br])
                        changed = True
                        break
                if changed:
                    break
        # text and drawings stacked in reading order (text, code, text, ...): one exact picture of the whole
        # area, so the order is kept (bullets beside a picture would change it)
        if s["visuals"] and s["blocks"]:
            vt = min(v["rect"][1] for v in s["visuals"])
            vb = max(v["rect"][1] + v["rect"][3] for v in s["visuals"])
            tol = H * 0.02
            def _ys(b):
                r = b.get("area") or b["rect"]
                return r[1], r[1] + r[3]
            above = any(_ys(b)[1] <= vt + tol for b in s["blocks"])
            below = any(_ys(b)[0] >= vb - tol for b in s["blocks"])
            between = any(vt + tol < (_ys(b)[0] + _ys(b)[1]) / 2 < vb - tol for b in s["blocks"])
            if between or (above and below):
                rects = [v["rect"] for v in s["visuals"]] + [b.get("area") or b["rect"] for b in s["blocks"]]
                texts = [t for v in s["visuals"] for t in v["texts"]] + [p["text"] for b in s["blocks"] for p in b["paras"]]
                whys = sorted({v["why"] for v in s["visuals"]})
                s["visuals"] = [{"rect": _union(rects), "texts": texts,
                                 "why": "text and " + ", ".join(whys) + " in reading order",
                                 "parts": [pt for v in s["visuals"] for pt in v["parts"]]
                                 + [[b.get("area") or b["rect"], b["paras"]] for b in s["blocks"]],
                                 "editable": all(v["editable"] for v in s["visuals"])}]
                s["blocks"] = []
        # no title placeholder: a single short line at the top is the title
        if not s["title"]:
            tops = [b for b in s["blocks"] if b["rect"][1] < H * 0.2 and len(b["paras"]) == 1
                    and len(b["paras"][0]["text"]) <= 150]
            if tops:
                b = min(tops, key=lambda b: b["rect"][1])
                s["title"] = b["paras"][0]["text"]
                s["title_links"] = b["paras"][0]["links"]
                s["blocks"].remove(b)
        s["blocks"].sort(key=lambda b: (round(b["rect"][1] / (H * 0.04)), b["rect"][0]))
        for v in s["visuals"]:  # editable version: the text of every part in reading order
            v["paras"] = [p for _, ps in sorted(v["parts"], key=lambda x: (round(x[0][1] / (H * 0.04)), x[0][0]))
                          for p in ps]
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            s["notes"] = slide.notes_slide.notes_text_frame.text.strip()
        for t in s["tables"]:
            if t["merged"]:
                s["items"].append("Merged table cells are kept.")
        for c in s["charts"]:
            if c.get("three_d"):
                s["items"].append("A 3-D chart is shown as a flat chart (same numbers).")
            c.pop("three_d", None)
        slides.append(s)
    title = clean(prs.core_properties.title or "")
    return {"width": W, "height": H, "title": title, "slides": slides, "sections": _sections(prs)}


def _overlap(a, b):
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(0, w) * max(0, h)


def _union(rects):
    x0 = min(r[0] for r in rects)
    y0 = min(r[1] for r in rects)
    x1 = max(r[0] + r[2] for r in rects)
    y1 = max(r[1] + r[3] for r in rects)
    return [x0, y0, x1 - x0, y1 - y0]


def deck_text(path):
    """Everything readable in a built deck, per slide: [[text, ...], ...] (cover first). Used by the check."""
    prs = Presentation(str(path))
    out = []

    def walk(sh, acc):
        if _ph_type(sh) in SKIP_PH or sh.name.startswith("Footer (from the original)"):
            return
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            for c in sh.shapes:
                walk(c, acc)
            return
        if getattr(sh, "has_text_frame", False) and sh.has_text_frame:
            acc += [clean(p.text) for p in sh.text_frame.paragraphs if clean(p.text)]
        if getattr(sh, "has_table", False) and sh.has_table:
            acc += [clean(c.text_frame.text.replace("\n", " ")) for r in sh.table.rows for c in r.cells]
        if getattr(sh, "has_chart", False) and sh.has_chart:
            c = _chart(sh)
            acc += c.get("texts", [])

    for slide in prs.slides:
        acc = []
        for sh in slide.shapes:
            walk(sh, acc)
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            notes = slide.notes_slide.notes_text_frame.text
        out.append({"text": [t for t in acc if t], "notes": notes, "hidden": slide._element.get("show") == "0"})
    return out
