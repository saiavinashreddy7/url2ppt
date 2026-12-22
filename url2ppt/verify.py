"""Checks of the pictures in a converted deck, after the visual check made the slide previews.

1. Picture check (pixels): every picture on a new slide is compared with the same area of the original
   slide (both rendered by PowerPoint). Catches a picture cut from the wrong slide, a wrong crop, a missing
   or distorted picture.
2. Text-in-pictures check (OCR): the text inside every exact picture (diagrams, code, SmartArt) is read back
   with the OCR built into Windows (or Tesseract OCR elsewhere) and compared with the original's text, so
   "kept inside a picture" is verified rather than assumed. Nothing is sent anywhere.

Both only report; they never change the deck. Switch them off with VERIFY_PICTURES=0 / VERIFY_OCR=0 in .env.
"""
import json, os, re, subprocess, tempfile
from pathlib import Path

from .qa import slide_pngs

INSET = 0.05          # ignore the outer 5% of each picture (frame line, crop margin)
MATCH = 0.80          # correlation needed for "same picture"
OCR_FOUND = 0.8       # share of a text's words that must be read back


def _crop(img, box_frac):
    x0, y0, x1, y1 = box_frac
    w, h = img.size
    dx, dy = (x1 - x0) * INSET, (y1 - y0) * INSET
    return img.crop((int((x0 + dx) * w), int((y0 + dy) * h), int((x1 - dx) * w), int((y1 - dy) * h)))


def _similar(a, b):
    """(correlation, mean difference) of two pictures, both turned grey and made the same small size."""
    import numpy as np
    size = (96, max(8, int(96 * a.height / max(1, a.width))))
    x = np.asarray(a.convert("L").resize(size), dtype=float).ravel()
    y = np.asarray(b.convert("L").resize(size), dtype=float).ravel()
    mad = float(np.abs(x - y).mean())
    if x.std() < 3 or y.std() < 3:  # flat pictures: only the difference says anything
        return (1.0 if mad < 12 else 0.0), mad
    return float(np.corrcoef(x, y)[0, 1]), mad


def pictures(result):
    """Compare each picture of the new deck with its area on the original slide."""
    from PIL import Image
    from pptx import Presentation
    conv = result.get("convert") or {}
    ppt, placement = conv.get("source") or {}, {int(k): v for k, v in (conv.get("placement") or {}).items()}
    previews = slide_pngs(Path(result["pptx"]).parent / "previews" / Path(result["pptx"]).stem)
    # aligned with the slide numbers ("" where a slide has no original picture, e.g. from a Word document)
    originals = [p if p and Path(p).exists() else "" for p in ppt.get("originals") or []]
    if not previews or not any(originals) or not placement:
        return {"checked": 0, "passed": 0, "failed": [], "note": "no slide pictures to compare"}
    prs = Presentation(result["pptx"])
    W, H = prs.slide_width, prs.slide_height
    slides = list(prs.slides)
    units = {u["n"]: u for u in ppt.get("units") or []}
    out = {"checked": 0, "passed": 0, "failed": []}
    for k, j in sorted(placement.items()):
        src = (ppt.get("pic_src") or [])[j] if j < len(ppt.get("pic_src") or []) else None
        if not src or not src.get("rect") or k + 1 >= len(slides) or k + 1 >= len(previews):
            continue
        if units.get(src["n"], {}).get("media"):  # the picture was swapped for a playable video/sound: nothing to compare
            continue
        shape = next((s for s in slides[k + 1].shapes if s.name == f"Slide picture {k}"), None)
        n = src["n"]
        if shape is None:
            out["failed"].append({"slide": k + 2, "source": n, "problem": "picture missing on the new slide"})
            out["checked"] += 1
            continue
        if n > len(originals) or not originals[n - 1]:  # no original slide picture to compare it with
            continue
        OW, OH = src.get("size") or ppt.get("size") or [W, H]  # a merged deck: this picture's own original size
        x, y, w, h = src["rect"]
        if src.get("exact"):  # exact pictures were cut with a small margin (convert._crop)
            pad = 0.006 * OW
            x, y, w, h = x - pad, y - pad, w + 2 * pad, h + 2 * pad
        with Image.open(previews[k + 1]) as new_im, Image.open(originals[n - 1]) as old_im:
            a = _crop(new_im, (shape.left / W, shape.top / H, (shape.left + shape.width) / W,
                               (shape.top + shape.height) / H))
            b = _crop(old_im, (max(0, x / OW), max(0, y / OH), min(1, (x + w) / OW), min(1, (y + h) / OH)))
            corr, mad = _similar(a, b)
        out["checked"] += 1
        if corr >= MATCH or mad < 8:
            out["passed"] += 1
        else:
            out["failed"].append({"slide": k + 2, "source": n, "problem": f"picture differs from the original "
                                  f"(match {corr:.2f})"})
    return out


# ---------- OCR ----------
CONFUSE = str.maketrans({"1": "l", "|": "l", "i": "l", "!": "l", "0": "o", "’": "'", "‘": "'", "“": '"', "”": '"'})


def _words(t):
    return [w for w in re.findall(r"[a-z0-9]+", t.lower().translate(CONFUSE)) if len(w) >= 2]


JOIN_SPAN = 3   # how many neighbouring words may be glued together when matching


def _index(words, span=JOIN_SPAN):
    """Every word, plus every run of up to `span` neighbours glued together.

    OCR does not agree with the original about where words end: it splits "department" into
    "depart ment" and glues "the cat" into "thecat". Indexing the glued runs as well lets both be
    matched without comparing against one long concatenation of the whole picture -- which is what
    made the check pass text that was never there ("art", "graph" and "car" are all inside
    "smartphone cartography", but none of them is a word in it).
    """
    out = set(words)
    for i in range(len(words)):
        for j in range(i + 2, min(i + span + 1, len(words) + 1)):
            out.add("".join(words[i:j]))
    return out


def _share_found(claim_words, ocr_index):
    """What share of a claimed text's words the OCR really read back, 0.0-1.0."""
    if not claim_words:
        return 0.0
    hit = [w in ocr_index for w in claim_words]
    for i in range(len(claim_words)):  # OCR may have glued several of the claimed words into one token
        for j in range(i + 2, min(i + JOIN_SPAN + 1, len(claim_words) + 1)):
            if "".join(claim_words[i:j]) in ocr_index:
                for k in range(i, j):
                    hit[k] = True
    return sum(hit) / len(hit)


def _ocr(paths):
    script = Path(__file__).with_name("ocr.ps1")
    lst = Path(tempfile.mkdtemp(prefix="u2p_ocr_")) / "list.json"
    lst.write_text(json.dumps([str(Path(p).resolve()) for p in paths]), encoding="utf-8")
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(script),
                        "-List", str(lst)], capture_output=True, text=True, timeout=60 + 5 * len(paths),
                       encoding="utf-8", errors="replace")
    if r.returncode != 0 or not r.stdout.strip():
        raise RuntimeError((r.stderr or r.stdout).strip()[:300] or "OCR failed")
    data = json.loads(r.stdout.strip().splitlines()[-1], strict=False)
    res = data.get("results") or []
    if isinstance(res, dict):
        res = [res]
    return {Path(x["path"]).resolve(): (x.get("lines") if isinstance(x.get("lines"), list) else [x.get("lines") or ""])
            for x in res}


def _ocr_tesseract(paths):
    """Same shape as _ocr(): {resolved path: [lines...]}, via Tesseract OCR (pytesseract) for non-Windows."""
    from PIL import Image
    import pytesseract
    out = {}
    for p in paths:
        try:
            text = pytesseract.image_to_string(Image.open(p))
            out[Path(p).resolve()] = [ln for ln in text.splitlines() if ln.strip()] or [""]
        except Exception as e:
            out[Path(p).resolve()] = [f"__error__ {e}"]
    return out


def ocr(result, say=None):
    """Read back the text inside every exact picture and compare it with the original's text."""
    engine = "Windows OCR"
    if os.name != "nt":
        try:
            import pytesseract
            pytesseract.get_tesseract_version()
        except Exception:
            return {"checked": 0, "found": 0, "not_found": [],
                    "note": "OCR needs Windows 10/11, or Tesseract OCR installed -- see "
                            "https://github.com/tesseract-ocr/tesseract"}
        engine = "Tesseract OCR"
    from PIL import Image
    conv = result.get("convert") or {}
    ppt = conv.get("source") or {}
    placement = {int(k): v for k, v in (conv.get("placement") or {}).items()}
    shots = {int(k): v for k, v in (result.get("slide_pictures") or {}).items()}
    units = {u["n"]: u for u in ppt.get("units") or []}
    work = Path(tempfile.mkdtemp(prefix="u2p_ocr_"))
    jobs = []
    for k, j in sorted(placement.items()):
        src = (ppt.get("pic_src") or [])[j] if j < len(ppt.get("pic_src") or []) else None
        u = units.get((src or {}).get("n"))
        if not src or not src.get("exact") or not u or not u["picture"] or k not in shots or not Path(shots[k]).exists():
            continue
        with Image.open(shots[k]) as im:  # larger and on white: small text reads better
            im = im.convert("RGBA")
            bg = Image.new("RGBA", im.size, "white")
            bg.alpha_composite(im)
            scale = 2 if im.width < 2200 else 1
            big = bg.convert("RGB").resize((im.width * scale, im.height * scale), Image.LANCZOS)
            p = work / f"p{k}.png"
            big.save(p)
        jobs.append((k, u, p))
    if not jobs:
        return {"checked": 0, "found": 0, "not_found": [], "note": "no exact pictures with text"}
    (say or (lambda m: None))(f"Reading the text inside {len(jobs)} exact pictures ({engine})...")
    read = (_ocr if os.name == "nt" else _ocr_tesseract)([p for _, _, p in jobs])
    out = {"checked": 0, "found": 0, "not_found": [], "no_words": 0}
    seen = set()
    for k, u, p in jobs:
        lines = read.get(p.resolve()) or []
        if any(str(x).startswith("__error__") for x in lines):
            out.setdefault("errors", []).append({"slide": k + 2, "error": str(lines[0])[10:200]})
            continue
        ocr_index = _index(_words(" ".join(lines)))
        for t in u["picture"]:
            if (u["n"], t) in seen:
                continue
            seen.add((u["n"], t))
            ws = _words(t)
            if not ws:  # punctuation only (for example "}"): nothing to read back
                out["no_words"] += 1
                continue
            out["checked"] += 1
            hit = _share_found(ws, ocr_index)
            if hit >= OCR_FOUND:
                out["found"] += 1
            else:
                out["not_found"].append({"slide": k + 2, "source": u["n"], "text": t, "read": round(hit, 2)})
    return out


def run(result, say=None):
    """Both checks; returns {"pictures": ..., "ocr": ...} (errors are reported, never raised)."""
    out = {}
    if os.getenv("VERIFY_PICTURES", "1") != "0":
        try:
            out["pictures"] = pictures(result)
        except Exception as e:
            out["pictures"] = {"error": str(e)[:300]}
    if os.getenv("VERIFY_OCR", "1") != "0":
        try:
            out["ocr"] = ocr(result, say)
        except Exception as e:
            out["ocr"] = {"error": str(e)[:300]}
    return out
