"""Brand rules: applied to every deck while they are switched on.

Stored in brand/brand.json (the logo next to it), edited in the app's sidebar:
  logo            picture placed on every slide, in a corner that is free on that slide
  logo_position   preferred corner: top-right, top-left, bottom-right, bottom-left
  logo_size       logo height in % of the slide height
  logo_on_cover   also on the cover slide
  heading_font    font for titles (empty = the template's)
  body_font       font for all other text (empty = the template's)
  accent          accent colour "#RRGGBB" for labels, takeaways, bars, frames, charts (empty = template's)
  tone            style instructions for the AI, e.g. "formal, British spelling"
  avoid           words or phrases never to use; "old => new" is replaced automatically

Fonts and the accent colour are written into the deck's theme, so everything that follows the theme
(including charts and the template's own placeholders) changes together.
"""
import copy, json, os, re, winreg
from pathlib import Path

from lxml import etree
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Emu

DIR = Path(os.getenv("BRAND_DIR", "brand"))
FILE = DIR / "brand.json"
CORNERS = ("top-right", "top-left", "bottom-right", "bottom-left")
DEFAULTS = {"enabled": False, "logo": "", "logo_position": "top-right", "logo_size": 8, "logo_on_cover": True,
            "heading_font": "", "body_font": "", "accent": "", "tone": "", "avoid": []}
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
LOGO_NAME = "Brand logo"
TEXT_FIELDS = ("section", "title", "bullets", "takeaway", "notes", "quote", "author")


# ---------- settings ----------
def load():
    b = dict(DEFAULTS)
    if FILE.exists():
        try:
            b.update(json.loads(FILE.read_text(encoding="utf-8")))
        except ValueError:
            pass
    if b["logo"] and not Path(b["logo"]).exists():
        b["logo"] = ""
    return b


def save(b):
    DIR.mkdir(parents=True, exist_ok=True)
    clean = {k: b.get(k, v) for k, v in DEFAULTS.items()}
    clean["avoid"] = [a.strip() for a in clean["avoid"] if a and a.strip()]
    acc = (clean["accent"] or "").strip().lstrip("#")
    clean["accent"] = f"#{acc.upper()}" if re.fullmatch(r"[0-9a-fA-F]{6}", acc) else ""
    clean["logo_size"] = max(3, min(20, int(clean["logo_size"] or 8)))
    if clean["logo_position"] not in CORNERS:
        clean["logo_position"] = "top-right"
    FILE.write_text(json.dumps(clean, indent=2), encoding="utf-8")
    return clean


def save_logo(data, suffix):
    DIR.mkdir(parents=True, exist_ok=True)
    for old in DIR.glob("logo.*"):
        old.unlink()
    p = DIR / f"logo{suffix.lower()}"
    p.write_bytes(data)
    return str(p)


def active():
    """The brand rules when they are switched on, else None."""
    b = load()
    return b if b["enabled"] else None


# ---------- words ----------
def _rules(b):
    """(banned words, {old: new} replacements) from the avoid list."""
    banned, repl = [], {}
    for a in (b or {}).get("avoid") or []:
        if "=>" in a:
            old, new = (x.strip() for x in a.split("=>", 1))
            if old:
                repl[old] = new
        elif a.strip():
            banned.append(a.strip())
    return banned, repl


def _pattern(word):
    return re.compile(r"(?<!\w)" + re.escape(word) + r"(?!\w)", re.I)


def prompt_rules(b=None):
    """Extra instructions for the AI prompts."""
    b = b if b is not None else active()
    if not b:
        return ""
    banned, repl = _rules(b)
    out = []
    if b.get("tone"):
        out.append(f"Style and tone: {b['tone']}.")
    words = banned + list(repl)
    if words:
        out.append("Never use these words or phrases: " + ", ".join(f'"{w}"' for w in words) + ".")
    for old, new in repl.items():
        out.append(f'Write "{new}" instead of "{old}".')
    return ("\n\nBrand rules:\n" + "\n".join(out)) if out else ""


def _map_text(sl, fn):
    for k in TEXT_FIELDS:
        v = sl.get(k)
        if isinstance(v, str):
            sl[k] = fn(v)
        elif isinstance(v, list):
            sl[k] = [fn(x) if isinstance(x, str) else x for x in v]
    for side in ("left", "right"):
        col = sl.get(side)
        if isinstance(col, dict):
            col["heading"] = fn(col.get("heading") or "")
            col["bullets"] = [fn(x) for x in col.get("bullets") or []]
    if isinstance(sl.get("table"), dict):
        t = sl["table"]
        t["columns"] = [fn(c) for c in t.get("columns") or []]
        t["rows"] = [[fn(c) for c in r] for r in t.get("rows") or []]
    if isinstance(sl.get("chart"), dict):
        c = sl["chart"]
        c["categories"] = [fn(x) for x in c.get("categories") or []]
        for ser in c.get("series") or []:
            ser["name"] = fn(ser.get("name") or "")


def apply_replacements(o, b=None):
    """Replace "old => new" words everywhere in the outline (keeps a capital first letter)."""
    b = b if b is not None else active()
    _, repl = _rules(b)
    if not repl:
        return o
    o = copy.deepcopy(o)

    def fn(text):
        for old, new in repl.items():
            text = _pattern(old).sub(lambda m: new[:1].upper() + new[1:] if m.group(0)[:1].isupper() else new, text)
        return text
    for k in ("title", "subtitle"):
        if isinstance(o.get(k), str):
            o[k] = fn(o[k])
    for sl in o.get("slides") or []:
        _map_text(sl, fn)
    return o


def find_banned(o, b=None):
    """Issues for slides that still use a banned word (same format as outline.check_outline)."""
    b = b if b is not None else active()
    banned, _ = _rules(b)
    if not banned:
        return []
    issues = []
    for i, sl in enumerate(o.get("slides") or []):
        found = []

        def fn(text):
            for w in banned:
                if _pattern(w).search(text or "") and w not in found:
                    found.append(w)
            return text
        _map_text(copy.deepcopy(sl), fn)
        if found:
            issues.append({"slide": i, "problem": "uses " + ", ".join(f"'{w}'" for w in found)
                           + " (not allowed by the brand rules; use other words)"})
    return issues


# ---------- fonts ----------
def installed_fonts():
    """Font family names installed on this PC (machine and user fonts)."""
    names = set()
    for root, path in ((winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
                       (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")):
        try:
            with winreg.OpenKey(root, path) as k:
                for i in range(winreg.QueryInfoKey(k)[1]):
                    n = winreg.EnumValue(k, i)[0]
                    n = re.sub(r"\s*\((TrueType|OpenType|All res)\)$", "", n)
                    for part in n.split("&"):
                        part = re.sub(r"\s+(Bold|Italic|Light|Semibold|SemiBold|Black|Regular|Medium|Thin|"
                                      r"Condensed|ExtraLight|ExtraBold|Oblique)\b.*$", "", part.strip())
                        names.add(part.strip().lower())
        except OSError:
            pass
    return names


def font_warnings(b):
    have = installed_fonts()
    out = []
    for key, label in (("heading_font", "Heading font"), ("body_font", "Body font")):
        f = (b.get(key) or "").strip()
        if f and have and f.lower() not in have:
            out.append(f"{label} '{f}' is not installed on this PC: PowerPoint will show a substitute "
                       "and the visual check cannot measure it exactly.")
    return out


# ---------- deck ----------
def _theme_parts(prs):
    seen = []
    for m in prs.slide_masters:
        try:
            part = m.part.part_related_by(RT.THEME)
        except KeyError:
            continue
        if part not in seen:
            seen.append(part)
    return seen


def _edit_theme(prs, b):
    acc = (b.get("accent") or "").lstrip("#")
    for part in _theme_parts(prs):
        root = etree.fromstring(part.blob)
        if acc:
            for el in root.iter(f"{{{A}}}accent1"):
                for child in list(el):
                    el.remove(child)
                etree.SubElement(el, f"{{{A}}}srgbClr", val=acc.upper())
        for tag, key in (("majorFont", "heading_font"), ("minorFont", "body_font")):
            font = (b.get(key) or "").strip()
            if font:
                for el in root.iter(f"{{{A}}}{tag}"):
                    latin = el.find(f"{{{A}}}latin")
                    if latin is not None:
                        latin.set("typeface", font)
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _set_fonts(prs, b):
    """Explicit fonts on every text run, so text the template formatted by hand follows the rules too."""
    head, body = (b.get("heading_font") or "").strip(), (b.get("body_font") or "").strip()
    if not (head or body):
        return
    for slide in prs.slides:
        for sh in slide.shapes:
            is_title = sh.is_placeholder and sh.placeholder_format.type in (PH.TITLE, PH.CENTER_TITLE)
            font = head if is_title else body
            frames = []
            if sh.has_text_frame:
                frames.append(sh.text_frame)
            if getattr(sh, "has_table", False) and sh.has_table:
                frames += [c.text_frame for row in sh.table.rows for c in row.cells]
            if getattr(sh, "has_chart", False) and sh.has_chart and body:
                sh.chart.font.name = body
            if font:
                for tf in frames:
                    for p in tf.paragraphs:
                        for r in p.runs:
                            r.font.name = font


def decorations(slide, W, H):
    """Rectangles the logo must never cover: the template's own shapes (bars, lines, logos, footer text)
    and the slide's pictures, tables and charts. Text on the slide is checked later by the visual check,
    which measures where the text really is and moves the logo if they touch."""
    out = []
    shapes = [x for x in slide.slide_layout.shapes if not x.is_placeholder]
    shapes += [x for x in slide.slide_layout.slide_master.shapes if not x.is_placeholder]
    shapes += [x for x in slide.shapes if not x.has_text_frame and x.name != LOGO_NAME]
    for sh in shapes:
        try:
            w, h = max(sh.width or 0, 38100), max(sh.height or 0, 38100)  # lines have no height: 3 pt
            if (sh.width or sh.height) and w * h < W * H * 0.5:  # skip backgrounds
                out.append((sh.left or 0, sh.top or 0, w, h))
        except (AttributeError, ValueError):
            pass
    return out


def overlaps(rect, others, pad=0):
    x, y, w, h = rect
    return any(x - pad < ox + ow and ox < x + w + pad and y - pad < oy + oh and oy < y + h + pad
               for ox, oy, ow, oh in others)


def logo_spots(W, H, w, h):
    m = H * 0.03
    return {"top-right": (W - w - m, m), "top-left": (m, m), "bottom-right": (W - w - m, H - h - m),
            "bottom-left": (m, H - h - m)}


def corner_order(b):
    pref = (b or {}).get("logo_position", "top-right")
    return [pref] + [c for c in CORNERS if c != pref]


def find_spot(W, H, w, h, blocked, order):
    """First free place for a w x h logo: each corner in order, then moved inward from it a little
    (up to 12% of the slide height), e.g. just above a footer line. None if nothing is free."""
    steps = [i * H * 0.01 for i in range(13)]
    for corner in order:
        x0, y0 = logo_spots(W, H, w, h)[corner]
        down = 1 if corner.startswith("top") else -1
        for dy in steps:
            x, y = x0, y0 + down * dy
            if not overlaps((x, y, w, h), blocked, pad=H * 0.008):
                return corner, x, y
    return None


def _place_logo(prs, slide, b, W, H):
    from PIL import Image
    with Image.open(b["logo"]) as im:
        iw, ih = im.size
    h = H * b.get("logo_size", 8) / 100
    w = h * iw / ih
    if w > W * 0.25:  # very wide logos: limit the width instead
        w, h = W * 0.25, W * 0.25 * ih / iw
    blocked = decorations(slide, W, H)
    spot = None
    for f in (1.0, 0.8, 0.65):  # a smaller logo when no place is free at full size
        spot = find_spot(W, H, w * f, h * f, blocked, corner_order(b))
        if spot:
            w, h = w * f, h * f
            break
    _, x, y = spot or (None, *logo_spots(W, H, w, h)[corner_order(b)[0]])
    pic = slide.shapes.add_picture(str(b["logo"]), Emu(int(x)), Emu(int(y)), Emu(int(w)), Emu(int(h)))
    pic.name = LOGO_NAME
    return pic


def apply(prs, b):
    """Apply brand rules to a built Presentation (before it is saved)."""
    if not b:
        return
    _edit_theme(prs, b)
    _set_fonts(prs, b)
    if b.get("logo") and Path(b["logo"]).exists():
        W, H = prs.slide_width, prs.slide_height
        for i, slide in enumerate(prs.slides):
            if i == 0 and not b.get("logo_on_cover", True):
                continue
            _place_logo(prs, slide, b, W, H)
