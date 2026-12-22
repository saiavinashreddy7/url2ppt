"""Optional AI rewrite of a converted PowerPoint in a chosen tone (Professional, Friendly, ...).

The deck is first read exactly (convert.py). When the user switches the AI rewrite on, the free LLM
rewrites the words of every slide in the chosen tone and length, slide by slide in small batches:
- the same slides, in the same order, with the same slide types
- table cells, chart numbers, code lines and exact pictures are never changed
- the speaker notes stay as they were
Then the user reviews it (each slide can be regenerated), and it is built in the user's template.

Because the words change, the word-for-word check is replaced by a facts check (facts_check): every number
and key term of the original (names, acronyms, code words, links) must still be on the slides made from that
original slide, and no new numbers may appear.
"""
import copy, json, re

from pydantic import BaseModel, Field, field_validator

from . import brand
from . import outline as ol

TONES = {
    "Professional": "formal, clear and business-ready; confident, no slang",
    "Friendly": "warm and conversational; talk to the audience as 'you'; simple, positive words",
    "Simple": "plain words for beginners; short sentences; explain jargon in a few words",
    "Executive": "very short and direct; lead with the result or the number; no filler words",
    "Persuasive": "benefit-led and convincing; active verbs; end points with why it matters",
    "Academic": "precise, neutral and formal; exact terms; no hype",
    "Engaging": "lively and energetic; vivid verbs; a light touch of fun, still accurate",
    "Technical": "precise and technical for experts; keep every term exact; no simplifying",
}
LENGTHS = {
    "Same length": "Keep about the same length as the original lines.",
    "Shorter": "Make each line shorter and tighter (aim for at most 12 words per bullet); you may merge "
               "closely related bullets, but keep every fact.",
    "More detail": "Make lines a little fuller where it helps understanding (at most 22 words per bullet); "
                   "do not invent facts that are not in the original.",
}

PROMPT = """You rewrite the words of slides from the presentation "{deck}" in this tone: {tone_name} ({tone}).
{length}
{note}
Rules (all must hold):
- Return ONLY JSON: {{"slides": [{{"i": <same i>, "title": "...", "bullets": [{{"text": "...", "level": 0}}],
  "left": {{"heading": "...", "bullets": [{{"text": "...", "level": 0}}]}}, "right": {{...same...}},
  "takeaway": "..."}}]}}  -- one entry per slide given, same "i" values, same order.
- Give only the fields the slide has. Keep the slide's topic and meaning.
- Keep EVERY number, date, percentage, amount, name, product name, acronym, code word (for example <html>,
  print(), git commit), file name and link exactly as written. Do not add numbers or facts.
- "level" is the indent (0 = main point, 1 = sub-point). Keep sub-points under their main point.
- {language_rule} No emojis unless the original has them.
{brand}
Slides:
{slides}"""

SAME_LANGUAGE = "Same language as the original."


class _Line(BaseModel):
    text: str
    level: int = 0

    @field_validator("level", mode="before")
    @classmethod
    def _lv(cls, v):
        try:
            return max(0, min(4, int(v)))
        except (TypeError, ValueError):
            return 0


class _Col(BaseModel):
    heading: str = ""
    bullets: list[_Line] = Field(default_factory=list)


class _Slide(BaseModel):
    i: int
    title: str = ""
    bullets: list[_Line] = Field(default_factory=list)
    left: _Col | None = None
    right: _Col | None = None
    takeaway: str = ""

    @field_validator("bullets", mode="before")
    @classmethod
    def _b(cls, v):
        return [{"text": x} if isinstance(x, str) else x for x in (v or [])]


class _Batch(BaseModel):
    slides: list[_Slide]


def _brief(i, sl):
    """The words of a slide the AI may change (tables, charts and code stay as they are)."""
    out = {"i": i, "type": sl.get("type"), "title": sl.get("title", "")}
    if sl.get("bullets") and not any(sl.get("mono") or []):
        out["bullets"] = [{"text": b, "level": (sl.get("levels") or [0] * 999)[k]} for k, b in enumerate(sl["bullets"])]
    for side in ("left", "right"):
        col = sl.get(side)
        if col:
            out[side] = {"heading": col.get("heading", ""),
                         "bullets": [{"text": b, "level": (col.get("levels") or [0] * 999)[k]}
                                     for k, b in enumerate(col.get("bullets") or [])]}
    if sl.get("takeaway"):
        out["takeaway"] = sl["takeaway"]
    return out


def _apply(sl, new):
    s = copy.deepcopy(sl)
    if new.title.strip():
        s["title"] = new.title.strip()
    if "bullets" in _brief(0, sl) and new.bullets:
        s["bullets"] = [b.text.strip() for b in new.bullets if b.text.strip()]
        s["levels"] = [b.level for b in new.bullets if b.text.strip()]
        s.pop("mono", None)
    for side in ("left", "right"):
        col, ncol = sl.get(side), getattr(new, side)
        if col and ncol and ncol.bullets:
            s[side] = {"heading": ncol.heading.strip() or col.get("heading", ""),
                       "bullets": [b.text.strip() for b in ncol.bullets if b.text.strip()],
                       "levels": [b.level for b in ncol.bullets if b.text.strip()]}
    if sl.get("takeaway") and new.takeaway.strip():
        s["takeaway"] = new.takeaway.strip()
    return s


def _batches(items, max_slides=8, max_chars=7000):
    cur, size = [], 0
    for it in items:
        n = len(json.dumps(it))
        if cur and (len(cur) >= max_slides or size + n > max_chars):
            yield cur
            cur, size = [], 0
        cur.append(it)
        size += n
    if cur:
        yield cur


def rewrite_outline(outline, deck_title, tone="Professional", length="Same length", note="", say=None,
                    language=""):
    """New outline with the words rewritten in the tone (and translated, if language is set).
    Returns (outline, notes for the report)."""
    say = say or (lambda m: None)
    client, model = ol._client()
    o = copy.deepcopy(outline)
    briefs = [_brief(i, sl) for i, sl in enumerate(o["slides"]) if sl.get("type") != "section" or sl.get("title")]
    notes, done = [], 0
    total = len(briefs)
    language_rule = (f"Write in {language.strip()}. Translate the words; keep every number, name, acronym, "
                     "code word and link exactly as in the original." if language.strip() else SAME_LANGUAGE)
    for batch in _batches(briefs):
        say(f"Rewriting slides {done + 1}-{done + len(batch)} of {total} in a {tone.lower()} tone"
            + (f", translating to {language.strip()}" if language.strip() else "") + "...")
        prompt = PROMPT.format(deck=deck_title, tone_name=tone, tone=TONES.get(tone, tone),
                               length=LENGTHS.get(length, LENGTHS["Same length"]), language_rule=language_rule,
                               note=f"Extra instruction from the user: {note.strip()}" if note.strip() else "",
                               brand=brand.prompt_rules(), slides=json.dumps(batch, ensure_ascii=False))
        try:
            got = ol._ask_json(client, model, prompt, _Batch, "rewrite")
            by_i = {s["i"]: _Slide.model_validate(s) for s in got["slides"]}
        except Exception as e:
            notes.append(f"Slides {done + 1}-{done + len(batch)} kept as they were: the AI answer could not be "
                         f"used ({str(e)[:120]}).")
            by_i = {}
        for b in batch:
            if b["i"] in by_i:
                o["slides"][b["i"]] = _apply(o["slides"][b["i"]], by_i[b["i"]])
        done += len(batch)
    from .schema import clean_slide
    o["slides"] = [clean_slide(s) for s in o["slides"]]
    return o, notes


# ---------- facts check ----------
NUM = re.compile(r"(?<![\w.])[-+]?(?:\d[\d,]*\.?\d*|\.\d+)%?")
TERM = re.compile(r"https?://\S+|<[^<>\s]{1,40}>|\b[A-Z]{2,}[A-Za-z0-9]*\b|\b\w+\(\)|\b[a-z]+[A-Z]\w*\b|\b\w+\.\w{2,4}\b")


def _facts(texts):
    nums, terms = [], []
    for t in texts:
        nums += [n.rstrip(".,").replace(",", "") for n in NUM.findall(t) if any(c.isdigit() for c in n)]
        terms += [x.rstrip(".,") for x in TERM.findall(t)]
    return nums, terms


# ---------- meaning, for the polish guard ----------
# Numbers and acronyms alone do not pin down what a slide claims: "revenue rose 12%" and "revenue fell 12%"
# carry the same numbers and the same terms. These two helpers give polish.py what it needs to tell them
# apart -- the words that carry the claim, and the words that turn it around.
NEGATIONS = frozenset("""no not never none cannot cant dont doesnt didnt wont wouldnt shouldnt couldnt isnt
arent wasnt werent hasnt havent hadnt without neither nor nothing nobody nowhere unable lacks lacking except
excluding unless""".split())

# Words that say nothing on their own, so the AI may add or drop them freely while tightening a line.
# Kept deliberately short: anything that can carry a claim must stay out of it. "up", "down", "more",
# "after", "three" and the like are NOT here, because swapping one of them reverses what a slide says.
_STOPWORDS = frozenset("""a an the this that these those of in on at to for from by with as and or but if
then so is are was were be been being am do does did has have had will would shall should may might must
can could it its their our your his her they them we us you i he she him me my""".split())

_SUFFIXES = ("iveness", "fulness", "ization", "isation", "ational", "tional", "ements", "ingly", "edly",
             "ement", "ments", "ation", "ition", "ities", "ively", "ings", "ment", "ness", "tion", "ions",
             "ance", "ence", "ity", "ies", "ful", "ous", "ive", "ion", "ing", "est", "ers", "ed", "es",
             "er", "ly", "al", "s")
_STEM_ROUNDS = 3   # "mentioned" needs two: -ed, then -tion


def stem(word):
    """A crude stem, so 'reduce', 'reduced' and 'reduction' count as one word but 'rose' and 'fell' do not.
    Good enough to tell a tightening apart from a change of meaning.

    Endings come off repeatedly, because one pass leaves words that mean the same thing looking different:
    'mentioned' loses only '-ed' and would never meet 'mention', which loses '-tion'.
    """
    w = re.sub(r"[^a-z0-9]+", "", word.lower())
    for _ in range(_STEM_ROUNDS):
        for suf in _SUFFIXES:
            if len(w) > len(suf) + 2 and w.endswith(suf):
                w = w[: -len(suf)]
                break
        else:
            break
    # a trailing "e" has to go either way, or 'reduce' and 'reduced' would stem differently
    return w[:-1] if len(w) > 3 and w.endswith("e") else w


def content_words(texts):
    """The stems of the words that carry a claim: no stopwords, no negations (counted separately),
    nothing shorter than two letters."""
    out = set()
    for t in texts:
        for raw in re.findall(r"[A-Za-z][A-Za-z0-9'’-]*", t or ""):
            low = re.sub(r"[^a-z0-9]+", "", raw.lower())
            if len(low) < 2 or low in _STOPWORDS or low in NEGATIONS:
                continue
            out.add(stem(raw))
    return out


def negations(texts):
    """How many times each negating word appears, so a dropped or added 'not' can be spotted."""
    from collections import Counter
    found = Counter()
    for t in texts:
        for raw in re.findall(r"[A-Za-z][A-Za-z']*", t or ""):
            low = re.sub(r"[^a-z]+", "", raw.lower())
            if low in NEGATIONS:
                found[low] += 1
    return found


def facts_check(pptx, outline, ppt, mode="rewrite"):
    """Every number and key term of each original slide must still be on the slides made from it, and no
    new numbers may appear. Returns report fields that replace the word-for-word check.
    mode: "rewrite" (the words were rewritten in a tone) or "polish" (the AI only re-laid-out slides)."""
    from collections import Counter
    from .pptread import deck_text
    out = deck_text(pptx)
    where = {}
    for k, sl in enumerate(outline["slides"]):
        where.setdefault(sl.get("source"), []).append(k + 1)
    total = kept = 0
    missing, added = [], []
    all_src_nums = set()
    for u in ppt["units"]:
        idx = [0] if u.get("cover") else where.get(u["n"], [])
        new_text = " ".join(t for i in idx if i < len(out) for t in out[i]["text"])
        new_nums, _ = _facts([new_text])
        nums, terms = _facts(u["text"])
        all_src_nums.update(nums)
        have = Counter(new_nums)
        for n_, need in Counter(nums).items():
            # a number the original used twice has to be there twice: counting it once would score a
            # table that lost half its rows as complete
            total += need
            got = min(have.get(n_, 0), need)
            kept += got
            for _ in range(need - got):
                missing.append({"slide": u["n"], "text": f"number {n_}"})
        low = new_text.casefold()
        for t in set(terms):
            total += 1
            if t.casefold() in low:
                kept += 1
            else:
                missing.append({"slide": u["n"], "text": f"term {t}"})
        if u["notes"].strip():
            total += 1
            got = " ".join(out[i]["notes"] for i in idx if i < len(out))
            if " ".join(u["notes"].split()) in " ".join(got.split()):
                kept += 1
            else:
                missing.append({"slide": u["n"], "text": "Speaker notes"})
    for i, s in enumerate(out):
        nums, _ = _facts(s["text"])
        for n_ in set(nums):
            if n_ not in all_src_nums and not re.fullmatch(r"\d", n_):  # list numbers 1-9 are fine
                added.append({"slide": i + 1, "text": f"new number {n_}"})
    rw = ppt.get("rewrite") or {}
    return {"mode": mode, "tone": rw.get("tone"), "length": rw.get("length"), "language": rw.get("language"),
            "polished": list((ppt.get("polish") or {}).get("changed") or []),
            "total": total, "kept": kept, "score": round(100 * kept / total, 1) if total else 100.0,
            "missing": missing, "added": added, "moved": 0}
