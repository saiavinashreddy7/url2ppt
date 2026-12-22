"""AI polish of a converted PowerPoint: a better slide type for the content it already has.

The deck is first read exactly (convert.py). This pass then looks at the plain text slides and asks the free
LLM whether another slide type fits the same content better -- a list that is really a comparison becomes two
columns, a list of items compared on the same attributes becomes a table, a memorable sentence becomes a quote.
Words may be dropped and reordered to tighten a bullet or make bullets parallel, but nothing may be added;
what the slide says must not move:

- tables, charts, exact pictures, section dividers, the cover and the speaker notes are never sent or changed
- every number and key term of the slide must still be there afterwards, as often as it was there, and no
  new number or term may appear
- no word of the AI's own: every word it keeps must already have been on the slide (compared by stem, so
  reduce/reduced/reduction count as one word). A synonym counts as a new word and is refused, because
  numbers and acronyms alone do not pin a claim down -- "revenue rose 12%" and "revenue fell 12%" carry
  exactly the same numbers and terms
- negations must match exactly: dropping a "not" only loses one short word but reverses the claim
- a slide whose original has links or styled (bold, coloured) text may change type but not its wording, so
  convert.finish() can still put those links and that styling back

Each slide is accepted or rejected on its own: a rejected slide keeps the exact conversion. Any failure (no API
key, provider limit, unusable answer) keeps the exact conversion and is reported, so a conversion never fails
because of this pass. Because the words may change, the word-for-word check is replaced by rewrite.facts_check.
"""
import copy, json, os

from pydantic import BaseModel, Field

from . import brand
from . import outline as ol
from . import rewrite
from .schema import clean_slide

MIN_BULLETS = 3       # fewer lines than this: nothing to regroup
MAX_LINE = 160        # a "bullet" longer than this is a paragraph; leave it alone

PROMPT = """You improve how slides of the presentation "{deck}" are laid out. The words come from a real
PowerPoint and were copied exactly; your job is to choose the slide type that shows each slide's own content
best, not to write new content.
Return ONLY JSON: {{"slides": [{{"i": <same i>, "type": "bullets"|"two_column"|"table"|"quote",
  "title": "...", "bullets": [{{"text": "...", "level": 0}}],
  "left": {{"heading": "...", "bullets": [{{"text": "...", "level": 0}}]}}, "right": {{...same...}},
  "table": {{"columns": ["..."], "rows": [["...", "..."]]}}, "quote": "...", "author": "..."}}]}}
-- one entry per slide given, the same "i" values, in the same order. Give only the fields the type needs.
Rules (all must hold):
- Keep "bullets" unless another type clearly fits better:
  "two_column" when the lines really are two sides being compared (fill left and right, give each a heading);
  "table" when the lines are items compared on the same 2-4 attributes (every row needs every column filled);
  "quote" only when the slide is one memorable sentence, with its author if the slide names one.
- Use ONLY the words already on the slide. Keep EVERY number, date, percentage, amount, name, product name,
  acronym, code word (for example <html>, print(), git commit), file name and link exactly as written.
- Do not add, invent or infer facts. Do not add rows, columns or bullets that say something new.
- You may DROP and REORDER words to tighten a line and make bullets parallel, but every word you keep must
  already be on the slide. Do not introduce a word of your own, not even a synonym ("fell" for "dropped"),
  and never add or remove a "not", "no" or "without" -- a slide whose wording gains a new word is thrown
  away and the exact conversion is kept instead. Do not translate. Do not change the meaning.
- "level" is the indent (0 = main point, 1 = sub-point). Keep sub-points under their main point.
{exact_note}{brand}
Slides:
{slides}"""

EXACT_NOTE = ("- These slides must keep their wording EXACTLY as given, and must not become \"table\" (they carry "
              "links or styled text, which a table cell cannot hold): {exact}\n")


class _Slide(BaseModel):
    i: int
    type: str = "bullets"
    title: str = ""
    bullets: list[rewrite._Line] = Field(default_factory=list)
    left: rewrite._Col | None = None
    right: rewrite._Col | None = None
    table: dict | None = None
    quote: str = ""
    author: str = ""


class _Batch(BaseModel):
    slides: list[_Slide]


def enabled():
    return os.getenv("AI_POLISH", "1") != "0"


def _is_candidate(sl):
    """Plain text slides only: never a table, chart, section divider, code or an empty slide."""
    if sl.get("type") not in ("bullets", "two_column") or sl.get("hidden"):
        return False
    if any(sl.get("mono") or []):
        return False
    lines = list(sl.get("bullets") or [])
    for side in ("left", "right"):
        lines += list((sl.get(side) or {}).get("bullets") or [])
    if len(lines) < MIN_BULLETS or any(len(b) > MAX_LINE for b in lines):
        return False
    return True


def _brief(i, sl):
    out = {"i": i, "type": sl.get("type"), "title": sl.get("title", "")}
    if sl.get("bullets"):
        out["bullets"] = [{"text": b, "level": (sl.get("levels") or [0] * 999)[k]}
                          for k, b in enumerate(sl["bullets"])]
    for side in ("left", "right"):
        col = sl.get(side)
        if col:
            out[side] = {"heading": col.get("heading", ""),
                         "bullets": [{"text": b, "level": (col.get("levels") or [0] * 999)[k]}
                                     for k, b in enumerate(col.get("bullets") or [])]}
    if sl.get("takeaway"):
        out["takeaway"] = sl["takeaway"]
    return out


def _texts(sl):
    """Every word shown on a slide, for the facts comparison."""
    out = [sl.get("title", ""), sl.get("takeaway", ""), sl.get("quote", ""), sl.get("author", "")]
    out += list(sl.get("bullets") or [])
    for side in ("left", "right"):
        col = sl.get(side) or {}
        out += [col.get("heading", "")] + list(col.get("bullets") or [])
    tb = sl.get("table") or {}
    out += [str(c) for c in tb.get("columns") or []]
    out += [str(c) for r in tb.get("rows") or [] for c in r]
    return [t for t in out if t]


def _apply(sl, new):
    """The polished slide, keeping everything the AI was not asked about (source, notes, picture slot...)."""
    s = copy.deepcopy(sl)
    for k in ("bullets", "levels", "left", "right", "table", "quote", "author", "numbered", "mono"):
        s.pop(k, None)
    kind = str(new.type or "bullets").strip().lower()
    if new.title.strip():
        s["title"] = new.title.strip()
    bullets = [b for b in new.bullets if b.text.strip()]
    if kind == "two_column" and new.left and new.right:
        s["type"] = "two_column"
        for side, col in (("left", new.left), ("right", new.right)):
            lines = [b for b in col.bullets if b.text.strip()]
            s[side] = {"heading": col.heading.strip(), "bullets": [b.text.strip() for b in lines],
                       "levels": [b.level for b in lines]}
    elif kind == "table" and new.table:
        s["type"] = "table"
        s["table"] = new.table
    elif kind == "quote" and new.quote.strip():
        s["type"] = "quote"
        s["quote"], s["author"] = new.quote.strip(), new.author.strip()
    else:
        s["type"] = "bullets"
        s["bullets"] = [b.text.strip() for b in bullets]
        s["levels"] = [b.level for b in bullets]
        s["numbered"] = sl.get("numbered", False)
        s["number_start"] = sl.get("number_start", 1)
    return clean_slide(s)


def _same_words(old, new):
    """Every line of the original still appears, word for word, somewhere on the polished slide."""
    blob = " ".join(" ".join(t.split()) for t in _texts(new))
    return all(" ".join(t.split()) in blob for t in _texts(old))


def _facts_kept(old, new):
    """True only if the polished slide still says the same thing. Returns False on the first difference.

    Numbers and key terms alone do not pin a claim down -- "revenue rose 12%" and "revenue fell 12%" have
    the same numbers and the same terms -- so three more rules apply:
    - no new key term may appear (an invented acronym, file name or link)
    - no word that carries meaning may be new: the AI may drop or reorder words while tightening a line,
      but a word that was not in the original (compared by stem, so reduce/reduced/reduction are one word)
      would be the AI saying something of its own
    - negations must match exactly, because dropping a "not" reverses the claim while only losing a word
    """
    old_texts, new_texts = _texts(old), _texts(new)
    old_nums, old_terms = rewrite._facts(old_texts)
    new_nums, new_terms = rewrite._facts(new_texts)
    low = " ".join(new_texts).casefold()
    if any(t.casefold() not in low for t in set(old_terms)):
        return False                                             # a key term was lost
    if set(t.casefold() for t in new_terms) - set(t.casefold() for t in old_terms):
        return False                                             # a key term was invented
    if any(n not in new_nums for n in set(old_nums)):
        return False                                             # a number was lost
    if set(new_nums) - set(old_nums):
        return False                                             # a number was invented
    if rewrite.content_words(new_texts) - rewrite.content_words(old_texts):
        return False                                             # a word of the AI's own, not a tightening
    return rewrite.negations(new_texts) == rewrite.negations(old_texts)


def polish_outline(outline, deck_title, units=(), say=None):
    """New outline with a better slide type where the AI found one.
    Returns (outline, notes, changed) -- changed = numbers of the slides that were changed (1-based)."""
    say = say or (lambda m: None)
    o = copy.deepcopy(outline)
    by_n = {u["n"]: u for u in units or []}
    # a slide whose original carries links or styled text may be re-typed but not reworded
    strict = {i for i, sl in enumerate(o["slides"])
              if (by_n.get(sl.get("source")) or {}).get("links")
              or (by_n.get(sl.get("source")) or {}).get("styles")}
    briefs = [_brief(i, sl) for i, sl in enumerate(o["slides"]) if _is_candidate(sl)]
    notes, changed = [], []
    if not briefs:
        return o, notes, changed
    try:
        client, model = ol._client()
    except Exception as e:
        return o, [f"The slides were kept exactly as converted: the AI is not available ({str(e)[:120]})."], changed
    done, total = 0, len(briefs)
    for batch in rewrite._batches(briefs):
        say(f"Checking the layout of slides {done + 1}-{done + len(batch)} of {total} with the AI...")
        ex = sorted(b["i"] + 1 for b in batch if b["i"] in strict)
        prompt = PROMPT.format(deck=deck_title, brand=brand.prompt_rules(),
                               exact_note=EXACT_NOTE.format(exact=", ".join(f"slide {n}" for n in ex)) if ex else "",
                               slides=json.dumps(batch, ensure_ascii=False))
        try:
            got = ol._ask_json(client, model, prompt, _Batch, "polish")
            by_i = {s["i"]: _Slide.model_validate(s) for s in got["slides"]}
        except Exception as e:
            notes.append(f"Slides {done + 1}-{done + len(batch)} kept exactly as converted: the AI answer could "
                         f"not be used ({str(e)[:120]}).")
            by_i = {}
        for b in batch:
            i = b["i"]
            if i not in by_i:
                continue
            old = o["slides"][i]
            if i in strict and str(by_i[i].type or "").strip().lower() == "table":
                # this slide carries links/styling, which convert.finish() cannot re-attach inside a table cell
                notes.append(f"Slide {i + 1} kept exactly as converted: a table layout would lose its link "
                             "or styling.")
                continue
            try:
                new = _apply(old, by_i[i])
            except Exception:
                continue
            if new == clean_slide(old):  # the AI returned the slide as it was: nothing to report
                continue
            if not _facts_kept(old, new) or (i in strict and not _same_words(old, new)):
                notes.append(f"Slide {i + 1} kept exactly as converted: the AI's version changed a number, a "
                             "key term, a negation or used a word that was not on the slide.")
                continue
            o["slides"][i] = new
            changed.append(i + 1)
            if new.get("type") != old.get("type"):
                notes.append(f"Slide {i + 1}: laid out as {new['type'].replace('_', ' ')} instead of "
                             f"{str(old.get('type')).replace('_', ' ')} (the AI found it fits the content better).")
            else:
                notes.append(f"Slide {i + 1}: wording tightened slightly (same layout, same facts).")
        done += len(batch)
    return o, notes, changed
