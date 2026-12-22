"""Read an uploaded Word document into the same shape url2ppt/pptread.py reads a PowerPoint into, so everything
downstream (template fitting, long-text continuation, the nothing-lost check, merging, AI polish/rewrite,
review/edit) works unchanged on a Word document too.

Unlike a PDF, a Word document knows its own structure, so nothing here is guessed from geometry:
- Headings make the slides. With two or more heading levels the top one becomes a PowerPoint section (and a
  section slide when nothing sits directly under it) and the next one becomes the slides; deeper headings stay
  on their slide as a bold line. With one level, each heading is a slide. A document with no heading styles at
  all uses its short lines set entirely in bold as headings instead (said in the report).
- A "Title" paragraph, with its "Subtitle" and a few short lines under it, is the cover.
- Lists keep their levels and whether they are numbered. A slide only ever holds one kind -- a numbered list,
  or bullets and paragraphs -- because PowerPoint numbers a whole text box: an intro line never gets a number.
- Tables are rebuilt as real tables (merged cells kept); charts as real charts from their own data, or as a
  table of that data when the builder has no equal; pictures are copied as they are (crop applied); text boxes
  and shapes keep their text; SmartArt keeps its text as an indented list; equations keep their text.
- Reading order is the document's own: a section is cut into consecutive parts at every table, chart and
  picture, because convert.py shows a part's text before its table or chart.
- Bold, italic, underline, strike-through, colour, super/subscript, fonts and links are kept per phrase; code
  (a monospace font or a code style) keeps its line breaks and indents.
- Footnotes and endnotes go into the speaker notes of the slide that refers to them; comments into the notes and
  the report. Tracked changes are read as accepted (insertions kept, deletions left out), hidden text and a table
  of contents are left out -- each said in the report. Page headers and footers are not carried over (slides
  have no pages); their text is listed in the report.

Nothing is ever run or opened in Word: the file is read as XML with entity expansion and network access off. (An
old .doc/.rtf/.odt is first saved as .docx by Word or LibreOffice, with macros disabled, in convert.py.)
"""
import io
import posixpath
import re
import tempfile
import zipfile
from pathlib import Path

from lxml import etree

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "pic": "http://schemas.openxmlformats.org/drawingml/2006/picture",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "dgm": "http://schemas.openxmlformats.org/drawingml/2006/diagram",
    "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    "mc": "http://schemas.openxmlformats.org/markup-compatibility/2006",
    "v": "urn:schemas-microsoft-com:vml",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
}
STRICT_W = "http://purl.oclc.org/ooxml/wordprocessingml/main"  # ISO "strict" Word: saved as .docx by Word first


def _q(name):
    prefix, local = name.split(":")
    return f"{{{NS[prefix]}}}{local}"


def W(local):
    return f"{{{NS['w']}}}{local}"


VAL = W("val")
W_EMU, H_EMU = 12192000, 6858000   # the deck is 16:9; a document has no slide size of its own
CONT = " (continued)"              # same as convert.CONT (not imported: convert imports this module)
MAX_LEVEL = 4
LONG_PARA = 600       # a paragraph longer than this is broken at sentence ends so each part fits a slide
CHUNK = 400           # ...into parts of about this many characters
SMALL_PIC = 365760    # pictures under 0.4" (1 cm) in both directions are inline icons, not content
COVER_LINES, COVER_LINE_CHARS, COVER_CHARS = 4, 120, 300   # what still fits on a cover (mirrors convert._is_cover)
HEADING_CHARS = 100   # a bold line longer than this is emphasis, not a heading (documents without heading styles)
CODE_STYLES = ("code", "source code", "html preformatted", "macro text", "code block")
OFF = ("0", "false", "off")
SENTENCE_END = re.compile(r"(?<=[.!?])\s+(?=[\"“(\[A-Z0-9])")


class NeedsWord(ValueError):
    """The file is a Word document this reader can't read as it is (ISO strict); Word can save it as .docx."""


def clean(text):
    return " ".join((text or "").replace("\xa0", " ").split())


def _int(v, default):
    try:
        return int(v)
    except (TypeError, ValueError):
        return default


def _parser():
    # no DTDs, no entity expansion, no network: an uploaded file can't make the reader fetch or expand anything
    return etree.XMLParser(resolve_entities=False, no_network=True, load_dtd=False, huge_tree=False)


# ---------- package ----------
class _Package:
    def __init__(self, path):
        self.zip = zipfile.ZipFile(path)
        self.names = set(self.zip.namelist())
        self._rels = {}

    def xml(self, name):
        if not name or name not in self.names:
            return None
        return etree.fromstring(self.zip.read(name), _parser())

    def read(self, name):
        return self.zip.read(name)

    def rels(self, part):
        """{rId: {"type", "target", "external"}} of a part ("" = the package itself)."""
        if part in self._rels:
            return self._rels[part]
        folder, base = posixpath.split(part)
        root = self.xml(posixpath.join(folder, "_rels", base + ".rels"))
        out = {}
        for r in (root if root is not None else []):
            if not isinstance(r.tag, str):
                continue
            target, external = r.get("Target") or "", (r.get("TargetMode") or "") == "External"
            if not external:
                target = target.lstrip("/") if target.startswith("/") else \
                    posixpath.normpath(posixpath.join(folder, target))
            out[r.get("Id")] = {"type": (r.get("Type") or "").rsplit("/", 1)[-1], "target": target,
                                "external": external}
        self._rels[part] = out
        return out

    def related(self, part, kind):
        return [r["target"] for r in self.rels(part).values() if r["type"] == kind and not r["external"]]

    def close(self):
        self.zip.close()


# ---------- styles and numbering ----------
def _numpr(el):
    """(numId, ilvl) of a w:numPr; either may be None (inherited from the paragraph's style)."""
    nid, lvl = el.find(W("numId")), el.find(W("ilvl"))
    return (nid.get(VAL) if nid is not None else None), (_int(lvl.get(VAL), 0) if lvl is not None else None)


class _Styles:
    def __init__(self, root):
        self.s, self.default_para = {}, None
        for st in (root.findall(W("style")) if root is not None else []):
            sid = st.get(W("styleId")) or ""
            nm, based = st.find(W("name")), st.find(W("basedOn"))
            self.s[sid] = {"name": ((nm.get(VAL) if nm is not None else "") or sid).lower(),
                           "based": based.get(VAL) if based is not None else None,
                           "ppr": st.find(W("pPr")), "rpr": st.find(W("rPr"))}
            if st.get(W("type")) == "paragraph" and (st.get(W("default")) or "").lower() in ("1", "true", "on"):
                self.default_para = sid

    def chain(self, sid):
        seen = set()
        while sid and sid in self.s and sid not in seen:
            seen.add(sid)
            yield self.s[sid]
            sid = self.s[sid]["based"]

    def name(self, sid):
        return self.s[sid]["name"] if sid in self.s else (sid or "").lower()

    def outline_level(self, sid):
        for st in self.chain(sid):
            el = st["ppr"].find(W("outlineLvl")) if st["ppr"] is not None else None
            if el is not None:
                v = _int(el.get(VAL), 9)
                return v if v < 9 else None
        m = re.match(r"heading\s*(\d)$", self.name(sid))
        return int(m.group(1)) - 1 if m else None

    def num(self, sid):
        for st in self.chain(sid):
            el = st["ppr"].find(W("numPr")) if st["ppr"] is not None else None
            if el is not None:
                return _numpr(el)
        return None

    def rprs(self, sid):
        return [st["rpr"] for st in self.chain(sid) if st["rpr"] is not None]


class _Numbering:
    def __init__(self, root, styles):
        self.abstract, self.nums, self.styles = {}, {}, styles
        if root is None:
            return
        for an in root.findall(W("abstractNum")):
            levels = {}
            for lv in an.findall(W("lvl")):
                f = lv.find(W("numFmt"))
                levels[_int(lv.get(W("ilvl")), 0)] = f.get(VAL) if f is not None else "decimal"
            link = an.find(W("numStyleLink"))
            self.abstract[an.get(W("abstractNumId"))] = {"levels": levels,
                                                          "link": link.get(VAL) if link is not None else None}
        for n in root.findall(W("num")):
            a, over = n.find(W("abstractNumId")), {}
            for o in n.findall(W("lvlOverride")):
                f = o.find(W("lvl") + "/" + W("numFmt"))
                if f is not None:
                    over[_int(o.get(W("ilvl")), 0)] = f.get(VAL)
            self.nums[n.get(W("numId"))] = (a.get(VAL) if a is not None else None, over)

    def fmt(self, num_id, ilvl, depth=0):
        """The list marker kind at this level: "bullet", "none", or a numbering format ("decimal", ...)."""
        if num_id in (None, "0") or num_id not in self.nums or depth > 5:
            return None
        aid, over = self.nums[num_id]
        if ilvl in over:
            return over[ilvl]
        a = self.abstract.get(aid)
        if not a:
            return None
        if a["link"] and not a["levels"]:  # the list's levels are defined by a list style
            np_ = self.styles.num(a["link"])
            return self.fmt(np_[0], ilvl, depth + 1) if np_ else None
        return a["levels"].get(ilvl) or a["levels"].get(0) or "bullet"


# ---------- run formatting ----------
def _first(rprs, tag):
    for rpr in rprs:
        el = rpr.find(tag)
        if el is not None:
            return el
    return None


def _flag(rprs, tag):
    """A toggle property (bold, italic, ...): the first explicit setting wins (the run, then its character style)."""
    el = _first(rprs, tag)
    return el is not None and (el.get(VAL) or "1").lower() not in OFF


def _run_style(rprs, in_link):
    st = {}
    if _flag(rprs, W("b")):
        st["b"] = 1
    if _flag(rprs, W("i")):
        st["i"] = 1
    if not in_link:  # a link's blue underline is the link itself, which is put back on its own
        u = _first(rprs, W("u"))
        if u is not None and (u.get(VAL) or "single").lower() != "none":
            st["u"] = 1
    if _flag(rprs, W("strike")) or _flag(rprs, W("dstrike")):
        st["s"] = 1
    va = _first(rprs, W("vertAlign"))
    if va is not None and va.get(VAL) in ("superscript", "subscript"):
        st["sup"] = 30000 if va.get(VAL) == "superscript" else -25000
    c = _first(rprs, W("color"))
    val = c.get(VAL) if c is not None else None
    if not in_link and val and re.fullmatch(r"[0-9A-Fa-f]{6}", val):
        ch = [int(val[i:i + 2], 16) for i in (0, 2, 4)]
        if max(ch) - min(ch) >= 40:  # a real colour, not black/grey/white (the template sets those)
            st["c"] = val.upper()
    return st


def _font(rprs):
    f = _first(rprs, W("rFonts"))
    return (f.get(W("ascii")) or f.get(W("hAnsi")) or "") if f is not None else ""  # theme fonts: not a choice


# ---------- turning a paragraph's text into pptread-shaped paragraphs ----------
def _lines(segs, level, numbered, plain, code):
    """Segments ({"text", "st", "url", "font"} or {"br": True}) -> pptread paragraphs; a line break starts a new line."""
    lines = [[]]
    for s in segs:
        if s.get("br"):
            lines.append([])
        else:
            lines[-1].append(s)
    out, first = [], True
    for line in lines:
        raw = "".join(s["text"] for s in line)
        if code:
            raw = raw.replace("\t", "    ").replace("\xa0", " ").rstrip()
            if clean(raw):
                out.append({"text": clean(raw), "level": 0, "mono": len(raw) - len(raw.lstrip(" ")) + 1,
                            "numbered": False, "plain": True, "links": [], "styles": [], "font": ""})
            continue
        text = clean(raw)
        if not text:
            continue
        links, styles, fonts = [], [], {}
        for s in line:
            if s["url"] and links and links[-1][1] == s["url"]:
                links[-1][0] += s["text"]
            elif s["url"]:
                links.append([s["text"], s["url"]])
            if s["text"].strip():
                if styles and styles[-1][1] == s["st"]:
                    styles[-1][0] += s["text"]
                else:
                    styles.append([s["text"], s["st"]])
                if s["font"]:
                    fonts[s["font"]] = fonts.get(s["font"], 0) + len(s["text"].strip())
            elif styles:
                styles[-1][0] += s["text"]
        out.append({"text": text, "level": level, "numbered": numbered and first, "plain": plain or not first,
                    "links": [[clean(t), u] for t, u in links if clean(t)],
                    "styles": [[clean(t), st] for t, st in styles if st and clean(t) and clean(t) in text],
                    "font": max(fonts, key=fonts.get) if fonts else ""})
        first = False
    return out


def _break_long(p):
    """A paragraph too long for one slide -> parts of about CHUNK characters, cut only at sentence ends."""
    if len(p["text"]) <= LONG_PARA or p.get("mono"):
        return [p]
    parts, cur = [], ""
    for sentence in SENTENCE_END.split(p["text"]):
        if cur and len(cur) + 1 + len(sentence) > CHUNK:
            parts.append(cur)
            cur = sentence
        else:
            cur = (cur + " " + sentence).strip()
    if cur:
        parts.append(cur)
    if len(parts) < 2:
        return [p]
    return [dict(p, text=t, numbered=p["numbered"] and i == 0, plain=p["plain"] or i > 0,
                 links=[l for l in p["links"] if l[0] in t], styles=[s for s in p["styles"] if s[0] in t])
            for i, t in enumerate(parts)]


def _all_bold(segs):
    texts = [s for s in segs if not s.get("br") and s["text"].strip()]
    return bool(texts) and all(s["st"].get("b") for s in texts)


# ---------- the reader ----------
class _Reader:
    def __init__(self, pkg, part, pic_dir):
        self.pkg, self.part, self.pic_dir = pkg, part, Path(pic_dir)
        self.rels = pkg.rels(part)
        self.styles = _Styles(pkg.xml(next(iter(pkg.related(part, "styles")), None)))
        self.numbering = _Numbering(pkg.xml(next(iter(pkg.related(part, "numbering")), None)), self.styles)
        self.fields = []   # open fields (they can run over several paragraphs: a table of contents does)
        self.flags = {}
        self.n_pics = 0

    def flag(self, key, n=1):
        self.flags[key] = self.flags.get(key, 0) + n

    # --- plain text of a footnote, comment, header ... ---
    def plain(self, el):
        out = []

        def walk(node):
            for ch in node:
                tag = ch.tag
                if not isinstance(tag, str) or tag in (W("del"), W("moveFrom"), W("instrText"), W("delText")):
                    continue
                if tag == W("t"):
                    out.append(ch.text or "")
                elif tag in (W("tab"), W("br"), W("cr")):
                    out.append(" ")
                elif tag == W("p"):
                    walk(ch)
                    out.append(" ")
                elif tag == _q("mc:AlternateContent"):
                    choice = ch.find(_q("mc:Choice"))
                    if choice is not None:
                        walk(choice)
                else:
                    walk(ch)
        walk(el)
        return clean("".join(out))

    def notes_of(self, kind):
        """{id: text} of footnotes or endnotes; separators skipped."""
        out = {}
        for part in self.pkg.related(self.part, kind):
            root = self.pkg.xml(part)
            for n in (root if root is not None else []):
                if isinstance(n.tag, str) and n.get(W("type")) not in ("separator", "continuationSeparator",
                                                                       "continuationNotice"):
                    text = self.plain(n)
                    if text:
                        out[n.get(W("id"))] = text
        return out

    def comments_of(self):
        out = {}
        for part in self.pkg.related(self.part, "comments"):
            root = self.pkg.xml(part)
            for c in (root.findall(W("comment")) if root is not None else []):
                text = self.plain(c)
                if text:
                    out[c.get(W("id"))] = {"author": clean(c.get(W("author")) or ""), "text": text}
        return out

    def page_furniture(self):
        texts = []
        for kind in ("header", "footer"):
            for part in self.pkg.related(self.part, kind):
                root = self.pkg.xml(part)
                text = self.plain(root) if root is not None else ""
                if text and text not in texts:
                    texts.append(text)
        return texts

    # --- fields (links written as a HYPERLINK field, a table of contents ...) ---
    def _field_link(self):
        for f in reversed(self.fields):
            if f["phase"] == "result":
                m = re.match(r'\s*HYPERLINK\s+(\\l\s+)?"?([^"\s]+)', f["instr"], re.I)
                if m and not m.group(1) and re.match(r"(https?|mailto|ftp):", m.group(2), re.I):
                    return m.group(2)
        return None

    def _in_toc(self):
        return any(f["phase"] == "result" and f["instr"].strip().upper().startswith("TOC") for f in self.fields)

    # --- inline content of a paragraph ---
    def _walk(self, el, out, link=None):
        for ch in el:
            tag = ch.tag
            if not isinstance(tag, str):
                continue
            if tag == W("r"):
                self._run(ch, out, link)
            elif tag == W("hyperlink"):
                rel = self.rels.get(ch.get(_q("r:id")))
                url = rel["target"] if rel and rel["external"] else None
                self._walk(ch, out, url or link)
            elif tag == W("fldSimple"):
                self.fields.append({"instr": ch.get(W("instr")) or "", "phase": "result"})
                self._walk(ch, out, link)
                self.fields.pop()
            elif tag in (W("ins"), W("moveTo")):
                out["tracked"] = True
                self._walk(ch, out, link)
            elif tag in (W("del"), W("moveFrom")):
                out["tracked"] = True
            elif tag == W("sdt"):
                content = ch.find(W("sdtContent"))
                if content is not None:
                    self._walk(content, out, link)
            elif tag in (W("smartTag"), W("customXml"), W("bdo"), W("dir")):
                self._walk(ch, out, link)
            elif tag in (_q("m:oMath"), _q("m:oMathPara")):
                text = "".join(t.text or "" for t in ch.iter(_q("m:t")))
                if text.strip():
                    out["segs"].append({"text": text, "st": {}, "url": None, "font": ""})
                    out["math"] = True
            elif tag == _q("mc:AlternateContent"):
                choice = ch.find(_q("mc:Choice"))
                choice = choice if choice is not None else ch.find(_q("mc:Fallback"))
                if choice is not None:
                    self._walk(choice, out, link)

    def _run(self, r, out, link):
        rpr = r.find(W("rPr"))
        rprs = [rpr] if rpr is not None else []
        rs = rpr.find(W("rStyle")) if rpr is not None else None
        if rs is not None:
            rprs += self.styles.rprs(rs.get(VAL))
        hidden = _flag(rprs, W("vanish"))
        self._run_children(r, rprs, hidden, out, link)

    def _run_children(self, parent, rprs, hidden, out, link):
        for ch in parent:
            tag = ch.tag
            if not isinstance(tag, str):
                continue
            instr = bool(self.fields) and self.fields[-1]["phase"] == "instr"
            toc = self._in_toc()
            url = link or self._field_link()
            shown = not (hidden or instr or toc)
            if tag == W("t") or tag in (W("tab"), W("ptab"), W("noBreakHyphen")):
                text = (ch.text or "") if tag == W("t") else ("-" if tag == W("noBreakHyphen") else " ")
                if shown:
                    out["segs"].append({"text": text, "st": _run_style(rprs, url is not None), "url": url,
                                        "font": _font(rprs)})
                elif hidden and text.strip():
                    out["hidden"] = True
                elif toc and text.strip():
                    out["toc"] = True
            elif tag in (W("br"), W("cr")):
                if shown and ch.get(W("type")) not in ("page", "column"):
                    out["segs"].append({"br": True})
            elif tag == W("fldChar"):
                kind = ch.get(W("fldCharType"))
                if kind == "begin":
                    if len(self.fields) > 20:  # unbalanced fields: start over rather than hide the rest
                        self.fields = []
                    self.fields.append({"instr": "", "phase": "instr"})
                elif kind == "separate" and self.fields:
                    self.fields[-1]["phase"] = "result"
                elif kind == "end" and self.fields:
                    self.fields.pop()
            elif tag == W("instrText"):
                if self.fields and self.fields[-1]["phase"] == "instr":
                    self.fields[-1]["instr"] += ch.text or ""
            elif tag in (W("drawing"), W("pict"), W("object")):
                if not hidden:
                    out["drawings"].append(ch)
            elif tag == _q("mc:AlternateContent"):
                choice = ch.find(_q("mc:Choice"))
                choice = choice if choice is not None else ch.find(_q("mc:Fallback"))
                if choice is not None:
                    self._run_children(choice, rprs, hidden, out, link)
            elif tag == W("footnoteReference"):
                out["footnotes"].append(ch.get(W("id")))
            elif tag == W("endnoteReference"):
                out["endnotes"].append(ch.get(W("id")))
            elif tag == W("commentReference"):
                out["comments"].append(ch.get(W("id")))

    def paragraph(self, p):
        ppr = p.find(W("pPr"))
        ps = ppr.find(W("pStyle")) if ppr is not None else None
        sid = ps.get(VAL) if ps is not None else self.styles.default_para
        out = {"segs": [], "drawings": [], "footnotes": [], "endnotes": [], "comments": [], "tracked": False,
               "hidden": False, "toc": False, "math": False}
        self._walk(p, out)
        ol = ppr.find(W("outlineLvl")) if ppr is not None else None
        if ol is not None:
            v = _int(ol.get(VAL), 9)
            outline = v if v < 9 else None
        else:
            outline = self.styles.outline_level(sid)
        num_id = ilvl = None
        np_ = ppr.find(W("numPr")) if ppr is not None else None
        if np_ is not None:
            num_id, ilvl = _numpr(np_)
        snum = self.styles.num(sid)
        if snum:
            num_id = num_id if num_id is not None else snum[0]
            ilvl = ilvl if ilvl is not None else snum[1]
        fmt = self.numbering.fmt(num_id, ilvl or 0) if num_id else None
        name = self.styles.name(sid)
        out.update(style=sid, name=name, outline=outline, list=(fmt, min(ilvl or 0, MAX_LEVEL)) if fmt else None,
                   code=name in CODE_STYLES or self._mostly_mono(out["segs"]))
        return out

    @staticmethod
    def _mostly_mono(segs):
        from .pptread import MONO
        total = mono = 0
        for s in segs:
            n = len(s.get("text", "").strip())
            total += n
            if n and any(m in (s.get("font") or "").lower() for m in MONO):
                mono += n
        return total > 0 and mono / total >= 0.6

    def paras_of(self, info):
        lst = info["list"]
        level = lst[1] if lst else 0
        numbered = bool(lst) and lst[0] not in ("bullet", "none")
        paras = _lines(info["segs"], level, numbered, not lst or lst[0] == "none", info["code"])
        out = []
        for p in paras:
            parts = _break_long(p)
            if len(parts) > 1:
                self.flag("long_split")
            out += parts
        return out

    # --- pictures, charts, SmartArt, text boxes ---
    def _save_image(self, blob, ext, crop, stem):
        from PIL import Image
        ext = (ext or "png").lower().lstrip(".")
        try:
            with Image.open(io.BytesIO(blob)) as im:
                im.load()
                if crop and any(abs(c) > 1e-4 for c in crop):
                    w, h = im.size
                    l, t, r, b = crop
                    box = (max(0, int(w * l)), max(0, int(h * t)), min(w, int(w * (1 - r))), min(h, int(h * (1 - b))))
                    if box[2] - box[0] > 2 and box[3] - box[1] > 2:
                        im = im.crop(box)
                    path = self.pic_dir / f"{stem}.png"
                    im.save(path)
                    return str(path)
                if ext not in ("png", "jpg", "jpeg", "gif", "bmp"):
                    path = self.pic_dir / f"{stem}.png"
                    im.save(path)
                    return str(path)
        except Exception:
            return None
        path = self.pic_dir / f"{stem}.{ext}"
        path.write_bytes(blob)
        return str(path)

    def _picture(self, pic, cx, cy, alt):
        blip = pic.find(".//" + _q("a:blip"))
        if blip is None:
            return None
        rid = blip.get(_q("r:embed"))
        rel = self.rels.get(rid) if rid else None
        if not rel or rel["external"] or rel["target"] not in self.pkg.names:
            self.flag("linked_pics")
            return None
        if cx and cy and cx < SMALL_PIC and cy < SMALL_PIC:
            self.flag("small_pics")
            return None
        src = pic.find(".//" + _q("a:srcRect"))
        crop = [_int(src.get(k), 0) / 100000 for k in ("l", "t", "r", "b")] if src is not None else None
        self.n_pics += 1
        path = self._save_image(self.pkg.read(rel["target"]), posixpath.splitext(rel["target"])[1], crop,
                                f"w{self.n_pics:03d}")
        if not path:
            self.flag("unreadable_pics")
            return None
        return {"rect": [0, 0, max(cx or 0, 1), max(cy or 0, 1)], "path": path, "alt": alt}

    def _vml_picture(self, imagedata, shape):
        rel = self.rels.get(imagedata.get(_q("r:id")))
        if not rel or rel["external"] or rel["target"] not in self.pkg.names:
            self.flag("linked_pics")
            return None
        style = (shape.get("style") if shape is not None else "") or ""
        size = {}
        for k in ("width", "height"):
            m = re.search(k + r"\s*:\s*([\d.]+)\s*(pt|in|cm|mm|px)?", style)
            if m:
                mult = {"pt": 12700, "in": 914400, "cm": 360000, "mm": 36000, "px": 9525}.get(m.group(2) or "pt")
                size[k] = int(float(m.group(1)) * mult)
        cx, cy = size.get("width", 0), size.get("height", 0)
        if cx and cy and cx < SMALL_PIC and cy < SMALL_PIC:
            self.flag("small_pics")
            return None
        self.n_pics += 1
        path = self._save_image(self.pkg.read(rel["target"]), posixpath.splitext(rel["target"])[1], None,
                                f"w{self.n_pics:03d}")
        if not path:
            self.flag("unreadable_pics")
            return None
        alt = clean((shape.get("alt") if shape is not None else "") or "")
        return {"rect": [0, 0, max(cx, 1), max(cy, 1)], "path": path, "alt": alt}

    def _chart(self, rid, cx, cy):
        from .embedded import _drawingml
        from .pptread import fmt_num
        rel = self.rels.get(rid)
        if not rel or rel["external"] or rel["target"] not in self.pkg.names:
            self.flag("unread_charts")
            return []
        try:
            info = _drawingml(self.pkg.read(rel["target"]))
        except Exception:
            info = None
        if not info:
            self.flag("unread_charts")
            return []
        info["rect"] = [0, 0, cx, cy]
        if info["ok"]:
            return [("chart", info)]
        # the builder has no equal for this chart: every label and value is kept, as a table of its data
        why = info["why"].replace("embedded ", "")
        lead = [t for t in (info.get("title"), info.get("unit")) if t]
        objs = [("paras", [{"text": t, "level": 0, "numbered": False, "plain": True, "links": [], "styles": [],
                            "font": ""} for t in lead])] if lead else []
        cats, series = info.get("categories") or [], info.get("series") or []
        if cats and series:
            rows = [[info.get("category_label") or ""] + [s["name"] for s in series]]
            for i, c in enumerate(cats):
                rows.append([c] + [fmt_num(s["values"][i]) if i < len(s["values"]) and s["values"][i] is not None
                                   else "" for s in series])
            objs.append(("table", {"rect": [0, 0, cx, cy], "rows": rows, "merged": False, "merges": [],
                                   "header": True}))
            objs.append(("item", f"A chart ({why}) is kept as a table of its data: every label and value is "
                                 "there, but it is not drawn as a chart."))
        else:
            objs.append(("item", f"A chart ({why}) has no data that could be read; only its title is kept."))
        return objs

    def _smartart(self, rid):
        rel = self.rels.get(rid)
        root = self.pkg.xml(rel["target"]) if rel and not rel["external"] else None
        if root is None:
            return []
        pts, kinds = {}, {}
        for pt in root.iter(_q("dgm:pt")):
            mid, kind = pt.get("modelId"), pt.get("type") or "node"
            kinds[mid] = kind
            if kind in ("node", "asst"):
                text = clean(" ".join(t.text or "" for t in pt.iter(_q("a:t"))))
                if text:
                    pts[mid] = text
        children = {}
        for c in root.iter(_q("dgm:cxn")):
            if (c.get("type") or "parOf") == "parOf":
                children.setdefault(c.get("srcId"), []).append((_int(c.get("srcOrd"), 0), c.get("destId")))
        order = []

        def walk(mid, depth, seen):
            for _, child in sorted(children.get(mid, [])):
                if child in seen:
                    continue
                seen.add(child)
                if child in pts:
                    order.append((pts[child], depth))
                walk(child, depth + (1 if child in pts else 0), seen)
        doc = next((m for m, k in kinds.items() if k == "doc"), None)
        if doc:
            walk(doc, 0, {doc})
        if len(order) < len(pts):  # no usable tree: every node's text, in the order it is stored
            done = {t for t, _ in order}
            order += [(t, 0) for t in pts.values() if t not in done]
        if not order:
            return []
        paras = [{"text": t, "level": min(d, MAX_LEVEL), "numbered": False, "plain": d == 0, "links": [],
                  "styles": [], "font": ""} for t, d in order]
        return [("paras", paras), ("item", "A SmartArt diagram's text is kept as an indented list (its drawing "
                                           "is not).")]

    def _graphic(self, gd, cx, cy, alt):
        uri = gd.get("uri") or ""
        if uri == NS["c"]:
            ch = gd.find(_q("c:chart"))
            return self._chart(ch.get(_q("r:id")), cx, cy) if ch is not None else []
        if uri == NS["dgm"]:
            ri = gd.find(_q("dgm:relIds"))
            return self._smartart(ri.get(_q("r:dm"))) if ri is not None else []
        out = []
        # a picture, or a shape / group / drawing canvas: its pictures, text boxes and charts, in order
        for x in gd.iter():
            if x.tag == _q("pic:pic"):
                ext = x.find(".//" + _q("a:xfrm") + "/" + _q("a:ext"))
                w = _int(ext.get("cx"), 0) if ext is not None else 0
                h = _int(ext.get("cy"), 0) if ext is not None else 0
                pic = self._picture(x, w or cx, h or cy, alt)
                if pic:
                    out.append(("pic", pic))
            elif x.tag == _q("wps:txbx"):
                content = x.find(W("txbxContent"))
                if content is not None:
                    out.append(("box", content))
            elif x.tag == _q("c:chart"):
                out += self._chart(x.get(_q("r:id")), cx, cy)
            elif x.tag == _q("dgm:relIds"):
                out += self._smartart(x.get(_q("r:dm")))
        if not out and uri != NS["pic"]:
            self.flag("objects")
        return out

    def drawing(self, el):
        """A w:drawing, w:pict (VML) or w:object -> [(kind, thing)]: "pic", "chart", "table", "paras", "box", "item"."""
        out = []
        if el.tag == W("drawing"):
            for holder in el:  # wp:inline or wp:anchor
                if not isinstance(holder.tag, str):
                    continue
                ext = holder.find(_q("wp:extent"))
                cx = _int(ext.get("cx"), 0) if ext is not None else 0
                cy = _int(ext.get("cy"), 0) if ext is not None else 0
                pr = holder.find(_q("wp:docPr"))
                alt = clean((pr.get("descr") or pr.get("title") or "") if pr is not None else "")
                gd = holder.find(_q("a:graphic") + "/" + _q("a:graphicData"))
                if gd is not None:
                    out += self._graphic(gd, cx, cy, alt)
            return out
        found = False
        for x in el.iter():
            if x.tag == _q("v:imagedata"):
                found = True
                pic = self._vml_picture(x, x.getparent())
                if pic:
                    out.append(("pic", pic))
            elif x.tag == W("txbxContent"):
                found = True
                out.append(("box", x))
        if not found and el.tag == W("object"):
            self.flag("objects")
        return out


# ---------- body -> events -> slides ----------
def _is_toc_sdt(sdt):
    gallery = sdt.find(W("sdtPr") + "/" + W("docPartObj") + "/" + W("docPartGallery"))
    return gallery is not None and "contents" in (gallery.get(VAL) or "").lower()


def _events(rd, container, in_box=False):
    """The document in reading order, as events: ("title"|"subtitle"|"heading"|"paras", info, paras),
    ("refs", info), ("pics", [pictures]), ("chart"|"table", thing), ("item", text)."""
    for ch in container:
        tag = ch.tag
        if not isinstance(tag, str):
            continue
        if tag == W("p"):
            yield from _p_events(rd, ch, in_box)
        elif tag == W("tbl"):
            yield from _tbl_events(rd, ch)
        elif tag == W("sdt"):
            if _is_toc_sdt(ch):
                rd.flag("toc")
                continue
            content = ch.find(W("sdtContent"))
            if content is not None:
                yield from _events(rd, content, in_box)
        elif tag == W("customXml"):
            yield from _events(rd, ch, in_box)
        elif tag == _q("mc:AlternateContent"):
            choice = ch.find(_q("mc:Choice"))
            if choice is not None:
                yield from _events(rd, choice, in_box)
        elif tag == W("altChunk"):
            rd.flag("altchunk")


def _p_events(rd, p, in_box):
    info = rd.paragraph(p)
    for key in ("tracked", "hidden", "toc", "math"):
        if info[key]:
            rd.flag(key)
    if info["name"].startswith("toc ") or info["name"] == "toc heading":
        rd.flag("toc")
        return
    paras = rd.paras_of(info)
    if paras:
        if info["name"] == "title" and not in_box:
            yield ("title", info, paras)
        elif info["name"] == "subtitle" and not in_box:
            yield ("subtitle", info, paras)
        elif info["outline"] is not None and not in_box and not info["code"]:
            yield ("heading", info, paras)
        else:
            yield ("paras", info, paras)
    if info["math"]:
        yield ("item", "An equation is kept as plain text (its layout -- fractions, exponents -- is not).")
    if info["footnotes"] or info["endnotes"] or info["comments"]:
        yield ("refs", info)
    pics = []
    for d in info["drawings"]:
        for kind, thing in rd.drawing(d):
            if kind == "pic":
                pics.append(thing)
                continue
            if pics:
                yield ("pics", pics)
                pics = []
            if kind == "box":
                saved, rd.fields = rd.fields, []
                yield from _events(rd, thing, in_box=True)
                rd.fields = saved
            elif kind == "paras":
                yield ("paras", {"list": None}, thing)
            else:
                yield (kind, thing)
    if pics:
        yield ("pics", pics)


def _cell_rows(tbl):
    """w:tr elements of a table, including rows wrapped in content controls."""
    for ch in tbl:
        if ch.tag == W("tr"):
            yield ch
        elif ch.tag in (W("sdt"), W("customXml")):
            content = ch.find(W("sdtContent")) if ch.tag == W("sdt") else ch
            if content is not None:
                yield from _cell_rows(content)


def _cells(tr):
    for ch in tr:
        if ch.tag == W("tc"):
            yield ch
        elif ch.tag in (W("sdt"), W("customXml")):
            content = ch.find(W("sdtContent")) if ch.tag == W("sdt") else ch
            if content is not None:
                yield from _cells(content)


def _block_paras(container):
    """The paragraphs of a cell at block level (nested tables included), never ones inside a run's drawing."""
    for ch in container:
        if ch.tag == W("p"):
            yield ch
        elif ch.tag == W("tbl"):
            for tr in _cell_rows(ch):
                for tc in _cells(tr):
                    yield from _block_paras(tc)
        elif ch.tag in (W("sdt"), W("customXml")):
            content = ch.find(W("sdtContent")) if ch.tag == W("sdt") else ch
            if content is not None:
                yield from _block_paras(content)


def _tbl_events(rd, tbl):
    """A Word table -> the pptread table shape (merged cells as [row, col, rows, cols]); pictures in its cells
    follow it."""
    grid = len(tbl.findall(W("tblGrid") + "/" + W("gridCol")))
    raw, pics = [], []
    for tr in _cell_rows(tbl):
        trpr = tr.find(W("trPr"))
        before = trpr.find(W("gridBefore")) if trpr is not None else None
        row, col = [], _int(before.get(VAL), 0) if before is not None else 0
        for tc in _cells(tr):
            tcpr = tc.find(W("tcPr"))
            span = tcpr.find(W("gridSpan")) if tcpr is not None else None
            vm = tcpr.find(W("vMerge")) if tcpr is not None else None
            span = max(1, _int(span.get(VAL), 1)) if span is not None else 1
            vmerge = None if vm is None else ("restart" if vm.get(VAL) == "restart" else "continue")
            parts = []
            for p in _block_paras(tc):  # nested tables are flattened into their cell's text
                info = rd.paragraph(p)
                if info["tracked"]:
                    rd.flag("tracked")
                text = " ".join(x["text"] for x in rd.paras_of(info))
                if text:
                    parts.append(text)
                for d in info["drawings"]:
                    for k, t in rd.drawing(d):
                        if k == "pic":
                            pics.append(t)
                        elif k == "box" and rd.plain(t):  # a text box in a cell: its words stay in the cell
                            parts.append(rd.plain(t))
            row.append({"col": col, "span": span, "vmerge": vmerge, "text": clean(" ".join(parts))})
            col += span
        raw.append(row)
    width = max([grid] + [c["col"] + c["span"] for r in raw for c in r]) if raw else 0
    if not raw or not width:
        return
    rows = [[""] * width for _ in raw]
    merges = []
    for ri, r in enumerate(raw):
        for c in r:
            if c["vmerge"] == "continue":
                continue
            rows[ri][c["col"]] = c["text"]
            rs = 1
            if c["vmerge"] == "restart":
                for below in raw[ri + 1:]:
                    if any(x["col"] == c["col"] and x["vmerge"] == "continue" for x in below):
                        rs += 1
                    else:
                        break
            if rs > 1 or c["span"] > 1:
                merges.append([ri, c["col"], rs, c["span"]])
    look = tbl.find(W("tblPr") + "/" + W("tblLook"))
    if look is not None and look.get(W("firstRow")) is not None:
        header = look.get(W("firstRow")).lower() not in OFF
    elif look is not None and re.fullmatch(r"[0-9A-Fa-f]{1,4}", look.get(VAL) or ""):
        header = bool(int(look.get(VAL), 16) & 0x20)  # the older hex form: 0x0020 = "header row"
    else:
        header = True
    first_tr = next(_cell_rows(tbl), None)
    if first_tr is not None and first_tr.find(W("trPr") + "/" + W("tblHeader")) is not None:
        header = True
    if any(any(c for c in r) for r in rows):
        yield ("table", {"rect": [0, 0, W_EMU, H_EMU // 2], "rows": rows, "merged": bool(merges),
                         "merges": merges, "header": header})
    if pics:
        yield ("pics", pics)


def _heading_levels(rd, body):
    levels = []

    def scan(container):
        for ch in container:
            if ch.tag == W("p"):
                ppr = ch.find(W("pPr"))
                ps = ppr.find(W("pStyle")) if ppr is not None else None
                sid = ps.get(VAL) if ps is not None else rd.styles.default_para
                name = rd.styles.name(sid)
                if name in ("title", "subtitle") or name.startswith("toc"):
                    continue
                ol = ppr.find(W("outlineLvl")) if ppr is not None else None
                lvl = (_int(ol.get(VAL), 9) if ol is not None else rd.styles.outline_level(sid))
                if lvl is not None and lvl < 9 and "".join(t.text or "" for t in ch.iter(W("t"))).strip():
                    levels.append(lvl)
            elif ch.tag == W("sdt") and not _is_toc_sdt(ch):
                content = ch.find(W("sdtContent"))
                if content is not None:
                    scan(content)
            elif ch.tag == W("customXml"):
                scan(ch)
    scan(body)
    return levels


def _join(paras):
    return " ".join(p["text"] for p in paras), [l for p in paras for l in p["links"]]


def _build(rd, events, levels):
    """Events -> units (one source "slide" each) and sections."""
    present = sorted(set(levels))
    fallback = not present
    section_level = present[0] if len(present) >= 2 else None
    slide_level = present[1] if len(present) >= 2 else (present[0] if present else 0)
    footnotes, endnotes, comments = rd.notes_of("footnotes"), rd.notes_of("endnotes"), rd.comments_of()
    numbers = {"footnote": 0, "endnote": 0}
    units, sections = [], []
    state = {"cur": None, "cover": None, "title": "", "section": None, "pending_pics": []}

    def start(title, links=(), base=None, cover=False):
        u = {"title": title, "title_links": list(links), "paras": [], "tables": [], "charts": [], "pictures": [],
             "notes": [], "comments": [], "items": [], "mode": None, "obj": False, "pic": False,
             "section": state["section"], "cover": cover, "subtitle": [], "base": title if base is None else base}
        units.append(u)
        state["cur"] = u
        return u

    def content_unit():
        """The unit new content goes into: a continued part when the current one can't take more."""
        cur = state["cur"]
        if cur is None or cur["cover"]:
            cur = start(state["title"])
            if state["pending_pics"]:
                cur["pictures"], cur["pic"], state["pending_pics"] = state["pending_pics"], True, []
        return cur

    def cont():
        base = state["cur"]["base"]
        return start(base + CONT if base else "", base=base)

    def add_paras(paras, info):
        cur = state["cur"]
        if cur is not None and cur["cover"]:  # short lines under the title stay on the cover while they fit
            room = cur["subtitle"] + paras
            if (not info.get("list") and not any(p.get("mono") for p in paras) and len(room) <= COVER_LINES
                    and all(len(p["text"]) <= COVER_LINE_CHARS for p in room)
                    and sum(len(p["text"]) for p in room) <= COVER_CHARS):
                cur["subtitle"] += paras
                return
        cur = content_unit()
        if cur["obj"]:
            cur = cont()
        lst = info.get("list")
        if not lst or lst[1] == 0:  # a slide holds one kind: a numbered list, or bullets and paragraphs
            mode = bool(lst) and lst[0] not in ("bullet", "none")
            if cur["mode"] is not None and cur["mode"] != mode and cur["paras"]:
                cur = cont()
            cur["mode"] = mode
        cur["paras"] += paras

    def add_object(kind, thing):
        cur = content_unit()
        if cur["obj"] or cur["pic"]:
            cur = cont()
        cur["tables" if kind == "table" else "charts"].append(thing)
        cur["obj"] = True

    def add_pics(pics):
        cur = state["cur"]
        if cur is None:  # before anything else (a letterhead or logo): the cover's, if a title follows
            state["pending_pics"] += pics
            return
        cur = content_unit()
        if cur["obj"] or cur["pic"]:
            cur = cont()
        x = 0
        for p in pics:  # side by side, as they sat on their line
            p["rect"] = [x, 0, p["rect"][2], p["rect"][3]]
            x += p["rect"][2] + 91440
        cur["pictures"] += pics
        cur["pic"] = True

    for ev in events:
        kind = ev[0]
        if kind == "title" and state["cover"] is None and all(u["cover"] for u in units):
            text, links = _join(ev[2])
            state["title"] = text
            cover = start(text, links, cover=True)
            state["cover"] = cover
            cover["pictures"], state["pending_pics"] = state["pending_pics"], []
        elif kind == "subtitle" and state["cur"] is not None and state["cur"] is state["cover"]:
            state["cover"]["subtitle"] += ev[2]
        elif kind in ("title", "heading") or (kind == "paras" and fallback and len(ev[2]) == 1
                                              and _all_bold(ev[1].get("segs") or []) and not ev[1].get("list")
                                              and not ev[1].get("code") and len(ev[2][0]["text"]) <= HEADING_CHARS
                                              and not ev[2][0]["text"].endswith((".", ",", ";"))):
            text, links = _join(ev[2])
            lvl = ev[1].get("outline") if kind == "heading" else slide_level
            if kind == "paras":
                rd.flag("bold_headings")
            if lvl is not None and lvl > slide_level:  # deeper than a slide: a bold line on the slide
                for p in ev[2]:
                    p["plain"], p["level"], p["numbered"] = True, 0, False
                    p["styles"] = [[p["text"], {"b": 1}]]
                add_paras(ev[2], {"list": None})
                continue
            if state["pending_pics"] and not units:
                start(state["title"])["pictures"] = state["pending_pics"]
                state["pending_pics"] = []
            if section_level is not None and lvl is not None and lvl < slide_level:
                state["section"] = text
                sections.append({"name": text, "slides": []})
            start(text, links)
        elif kind in ("paras", "subtitle"):
            add_paras(ev[2], ev[1])
        elif kind == "pics":
            add_pics(ev[1])
        elif kind in ("table", "chart"):
            add_object(kind, ev[1])
        elif kind == "item":
            (state["cur"] or content_unit())["items"].append(ev[1])
        elif kind == "refs":
            info, cur = ev[1], state["cur"] or content_unit()
            for fid in info["footnotes"]:
                if fid in footnotes:
                    numbers["footnote"] += 1
                    cur["notes"].append(f"Footnote {numbers['footnote']}: {footnotes[fid]}")
            for eid in info["endnotes"]:
                if eid in endnotes:
                    numbers["endnote"] += 1
                    cur["notes"].append(f"Endnote {numbers['endnote']}: {endnotes[eid]}")
            for cid in info["comments"]:
                if cid in comments:
                    cur["comments"].append(comments[cid])
    if state["pending_pics"]:
        content_unit()
    return units, sections, state["title"], fallback


def read_docx(path, pic_dir=None, say=None, stem=""):
    """A .docx (.docm, .dotx, .dotm) -> the pptread.read_deck shape: {"width", "height", "title", "sections",
    "slides": [...]}. Raises NeedsWord for a document only Word can read as it is (ISO strict)."""
    say = say or (lambda m: None)
    pic_dir = Path(pic_dir) if pic_dir else Path(tempfile.mkdtemp(prefix="u2p_docxpics_"))
    pic_dir.mkdir(parents=True, exist_ok=True)
    pkg = _Package(path)
    try:
        main = next((r["target"] for r in pkg.rels("").values() if r["type"] == "officeDocument"), None)
        root = pkg.xml(main)
        if root is None:
            raise ValueError("there is no document part inside")
        if root.tag.startswith("{" + STRICT_W):
            raise NeedsWord("ISO strict Word format")
        body = root.find(W("body"))
        if body is None:
            raise ValueError("the document part has no body")
        say("Reading the Word document...")
        rd = _Reader(pkg, main, pic_dir)
        levels = _heading_levels(rd, body)
        units, sections, title, fallback = _build(rd, list(_events(rd, body)), levels)
        furniture = rd.page_furniture()
    finally:
        pkg.close()

    slides = []
    for n, u in enumerate(units, 1):
        u["n"] = n
        slides.append({
            # "Document body", not "Document section": convert.py reads the layout name and turns a one-line
            # slide into a section divider when the name says "section" or "divider" (right for a PowerPoint
            # Section Header layout). Every Word part used to carry "section", so a heading with one sentence
            # under it became a near-empty divider instead of a slide with that sentence on it.
            "n": n, "layout": "Title Slide" if u["cover"] else "Document body", "hidden": False,
            "title": u["title"], "title_links": u["title_links"], "subtitle": u["subtitle"] if u["cover"] else [],
            "blocks": [{"rect": [0, 0, W_EMU, H_EMU], "paras": u["paras"]}] if u["paras"] else [],
            "tables": u["tables"], "charts": u["charts"], "pictures": u["pictures"], "visuals": [],
            "notes": "\n".join(u["notes"]), "items": list(dict.fromkeys(u["items"])),
            "has_center_title": u["cover"], "footer": "", "comments": u["comments"]})
    out_sections = []
    if sections:
        lead = [u["n"] for u in units if u["section"] is None]
        if lead:  # the cover and anything before the first top-level heading: a section of their own
            out_sections.append({"name": title or stem or "Introduction", "slides": lead})
        for sec in sections:
            sec["slides"] = [u["n"] for u in units if u["section"] == sec["name"]]
            if sec["slides"] and not any(s["name"] == sec["name"] for s in out_sections):
                out_sections.append(sec)

    present = sorted(set(levels))
    if fallback:
        how = ("The document has no heading styles, so short lines set entirely in bold were read as slide "
               "titles." if rd.flags.get("bold_headings") else
               "The document has no headings, so it was read as one run of text (long text continues over "
               "several slides).")
    elif len(present) >= 2:
        how = (f"Read as a document: each Heading {present[0] + 1} became a PowerPoint section, each "
               f"Heading {present[1] + 1} a slide, and deeper headings a bold line on their slide.")
    else:
        how = f"Read as a document: each Heading {present[0] + 1} became a slide."
    notes = [how]
    f = rd.flags
    if f.get("tracked"):
        notes.append("The document has tracked changes; it was read as if they were accepted (insertions kept, "
                     "deletions left out).")
    if f.get("hidden"):
        notes.append("Hidden text in the document was left out (Word doesn't show or print it either).")
    if f.get("toc"):
        notes.append("The table of contents was left out (the slides and their sections replace it).")
    if f.get("long_split"):
        notes.append("Long paragraphs were broken at sentence ends so each part fits a slide (no words changed).")
    if f.get("small_pics"):
        notes.append(f"{f['small_pics']} small inline icon(s) (under 1 cm) were left out.")
    if f.get("unreadable_pics"):
        notes.append(f"{f['unreadable_pics']} picture(s) are in a format that could not be read on this computer "
                     "(for example EMF/WMF) and are not in the deck.")
    if f.get("linked_pics"):
        notes.append(f"{f['linked_pics']} picture(s) are only linked to a file outside the document, so they "
                     "could not be included.")
    if f.get("unread_charts"):
        notes.append(f"{f['unread_charts']} chart(s) could not be read and are not in the deck.")
    if f.get("objects"):
        notes.append(f"{f['objects']} embedded object(s) or drawing(s) have no picture or text that could be "
                     "read, and are not in the deck.")
    if f.get("altchunk"):
        notes.append("Part of the document was imported from another file (an 'altChunk') and could not be read.")
    if furniture:
        notes.append("Page headers and footers are not carried over (slides have no pages): "
                     + "; ".join(f"'{t}'" for t in furniture[:4]) + ".")
    if slides:
        slides[0]["items"] = notes + slides[0]["items"]
    return {"width": W_EMU, "height": H_EMU, "title": title, "slides": slides, "sections": out_sections}
