"""All AI calls: outline from a video or text, slide check and repair, slide regeneration,
picture captions and matching.

Providers (set LLM_PROVIDER in .env), all through the `openai` SDK:
  gemini      -> Google AI Studio free tier   (GEMINI_API_KEY)
  groq        -> Groq free tier               (GROQ_API_KEY)
  openrouter  -> OpenRouter ':free' models    (OPENROUTER_API_KEY)
  ollama      -> local, fully free/offline    (no key)

Every answer is checked against the Pydantic models in schema.py; an invalid answer is sent back
to the model with the error so it can correct itself. Every call is logged in usage.py.
"""
import json, os, time

import openai
from openai import OpenAI
from pydantic import BaseModel, Field, ValidationError

from . import brand, usage
from . import tools as webtools
from .schema import Matches, Outline, Repair, Slide

PRESETS = {
    "gemini": ("https://generativelanguage.googleapis.com/v1beta/openai/", "GEMINI_API_KEY", "gemini-3.5-flash-lite"),
    "groq": ("https://api.groq.com/openai/v1", "GROQ_API_KEY", "openai/gpt-oss-120b"),
    "openrouter": ("https://openrouter.ai/api/v1", "OPENROUTER_API_KEY", "meta-llama/llama-3.3-70b-instruct:free"),
    "ollama": ("http://localhost:11434/v1", None, "llama3.2"),
}

# ---------- what a professional slide looks like (shared by every prompt) ----------
SLIDE_SCHEMA = """{"type": "bullets"|"section"|"two_column"|"table"|"chart"|"quote",
  "section": str, "title": str, "bullets": [str], "takeaway": str, "timestamp": number|null, "notes": str,
  "left": {"heading": str, "bullets": [str]}, "right": {"heading": str, "bullets": [str]},
  "table": {"columns": [str], "rows": [[str]]},
  "chart": {"kind": "column"|"bar"|"line"|"pie", "categories": [str], "series": [{"name": str, "values": [number]}], "unit": str},
  "quote": str, "author": str}"""

DESIGN_RULES = """Write slides the way a professional presenter would:
- One idea per slide. "title" is a short headline that states the point (max 8 words, no full stop).
- "section" is a 1-3 word UPPERCASE topic label shared by slides about the same topic.
- "bullets": 3-5 per slide, each max 12 words, parallel wording, start with a strong word, no full stops, no filler.
- "takeaway": one sentence (max 15 words) the audience should remember. "notes": 2-4 sentences the speaker can say.
- Choose "type" to fit the content:
  "bullets" for most slides;
  "two_column" to compare two things (fill "left" and "right", 2-4 bullets each, leave "bullets" empty);
  "table" for items compared on the same attributes (2-5 columns, 2-8 short rows);
  "chart" ONLY when the source gives at least 3 numbers for the same measure (never invent or estimate numbers);
  "quote" only for a memorable sentence that is really in the source (fill "quote" and "author");
  "section" as a divider before each major part, only in decks of 10+ slides (title only, maybe one short bullet as subtitle).
- Fields not used by a type can be empty. Use only facts from the source. Do not invent figures, names or links."""

PROMPT = """You turn a video lecture into a slide deck outline.
Return ONLY JSON: {{"title": str, "subtitle": str, "slides": [SLIDE], "resources": [str]}}
where SLIDE is
""" + SLIDE_SCHEMA.replace("{", "{{").replace("}", "}}") + """
""" + DESIGN_RULES + """
- Aim for {n} slides in video order. "timestamp" = the second in the video that best illustrates the slide, or null.
- "resources" = useful links from the description, as plain strings.
Video title: {title}
Chapters: {chapters}
Links from description: {links}
Transcript (with [seconds] markers):
{transcript}"""

TEXT_PROMPT = """You turn the text below (a transcript, notes or an article) into a slide deck outline.
Return ONLY JSON: {{"title": str, "subtitle": str, "slides": [SLIDE], "resources": [str]}}
where SLIDE is
""" + SLIDE_SCHEMA.replace("{", "{{").replace("}", "}}") + """
""" + DESIGN_RULES + """
- Aim for {n} slides in the order of the text. "timestamp" is always null.
- "resources" = links that appear in the text, as plain strings (none if there are none).
Title hint: {title}
Text:
{text}"""


def _budget():
    default = {"ollama": "9000", "groq": "18000"}.get(os.getenv("LLM_PROVIDER", "gemini"), "60000")
    return int(os.getenv("LLM_MAX_INPUT_CHARS", default))


def _shorten(text, budget):
    if len(text) <= budget:
        return text
    head = budget * 2 // 3  # keep the start and the end, drop the middle
    return text[:head] + "\n[...]\n" + text[-(budget - head):]


NO_EXTRAS = {"tools_used": False, "fell_back": False}  # web_search/thinking not requested: nothing to report


def build_outline_from_text(title, text, max_slides=10, web_search=False, thinking=False, progress=None):
    """Outline for pasted text (no video, no timestamps). web_search/thinking: best-effort extras
    (off by default -> the exact call made before these existed); see _ask_json_agentic.
    Returns (outline, meta) where meta = {"tools_used": bool, "fell_back": bool} reports whether
    those extras were actually used, not just requested (a provider can reject them silently)."""
    client, model = _client()
    prompt = TEXT_PROMPT.format(n=max_slides, title=title or "(none)", text=_shorten(text, _budget()))
    if web_search or thinking:
        return _ask_json_agentic(client, model, prompt, Outline, "outline",
                                  use_tools=web_search, thinking=thinking, progress=progress)
    return _ask_json(client, model, prompt, Outline, "outline"), dict(NO_EXTRAS)


# ---------- calling the model ----------
def _provider():
    return os.getenv("LLM_PROVIDER", "gemini").lower()


def _client():
    base, keyvar, model = PRESETS[_provider()]
    key = os.getenv(keyvar, "") if keyvar else "ollama"
    if not key:
        raise RuntimeError(f"Set {keyvar} in .env (free key) or change LLM_PROVIDER.")
    return OpenAI(base_url=os.getenv("LLM_BASE_URL", base), api_key=key), os.getenv("LLM_MODEL", model)


def default_model(provider=None):
    """The model used when LLM_MODEL is not set, for the provider in use."""
    return PRESETS[(provider or _provider())][2]


def list_models(provider=None):
    """Model names this provider offers right now, newest-looking first, or [] if it can't say.

    Asked of the provider rather than hard-coded, because model names are retired and replaced
    regularly; chat models only, so the picker doesn't offer embedding/TTS/live endpoints.
    """
    try:
        if provider:
            os.environ["LLM_PROVIDER"] = provider
        client, _ = _client()
        names = [m.id.replace("models/", "") for m in client.models.list()]
    except Exception:
        return []
    skip = ("embedding", "embed", "-tts", "tts-", "transcribe", "live", "robotics", "image",
            "imagen", "veo", "vision-only", "aqa", "nano-banana", "audio", "customtools",
            "antigravity", "genie",  # agent/world models: "is only available through the Interactions
                                     # API" (400) on a normal chat request, not usable here
            "lyria",  # music generation, not text chat
            "whisper",  # Groq: speech-to-text, "does not support chat completions"
            "orpheus",  # Groq: text-to-speech, needs separate terms acceptance to even try
            "guard")  # Groq: safety classifiers (prompt-guard, gpt-oss-safeguard) -- answer a normal
                      # prompt with a bare score or nothing, not text; not a content-writing model
    return sorted({n for n in names if not any(s in n.lower() for s in skip)})


class ProviderLimitError(RuntimeError):
    """The AI provider's own free-tier limit was reached (HTTP 429)."""


def _call(client, model, messages, purpose, provider=None, **extra):
    """One logged model call (waits if the per-minute call limit is reached).
    The provider's rate-limit headers are stored (usage.record_headers); a 429 answer is stored too
    and raised as ProviderLimitError with the provider's wait time."""
    provider = provider or _provider()
    usage.wait_for_call_slot()
    t0, ok, tin, tout, est = time.time(), False, 0, 0, False
    try:
        try:
            raw = client.chat.completions.with_raw_response.create(model=model, messages=messages, **extra)
        except openai.RateLimitError as e:
            headers = getattr(getattr(e, "response", None), "headers", None)
            usage.record_headers(provider, model, headers)
            msg = getattr(e, "message", None) or str(e)
            wait = usage.retry_seconds(msg, headers)
            usage.record_limit_hit(provider, model, msg, wait)
            err = ProviderLimitError(f"{provider} limit reached for {model}"
                                     + (f" (the provider asks to wait {usage._dur(wait)})" if wait else "")
                                     + ". Wait, or choose another LLM in the sidebar.")
            err.wait = wait
            raise err from e
        usage.record_headers(provider, model, raw.headers)
        r = raw.parse()
        ok = True
        text = r.choices[0].message.content or ""
        u = getattr(r, "usage", None)
        if u and (u.prompt_tokens or u.completion_tokens):
            tin, tout = u.prompt_tokens or 0, u.completion_tokens or 0
        else:  # provider did not report usage: estimate about 4 characters per token
            tin, tout, est = len(json.dumps(messages)) // 4, len(text) // 4, True
        return text
    finally:
        usage.record_call(provider, model, purpose, tin, tout, time.time() - t0, ok, est)


def ping():
    """One tiny request to the chosen provider, to read its current limits (Groq, OpenRouter)."""
    client, model = _client()
    return _call(client, model, [{"role": "user", "content": "Reply OK"}], "limit check", max_tokens=16)


def _ask(client, model, prompt, purpose="other"):
    for attempt in range(3):  # free tiers rate-limit
        try:
            extra = {"response_format": {"type": "json_object"}} if _provider() == "ollama" else {}
            return _call(client, model, [{"role": "user", "content": prompt}], purpose, **extra)
        except ProviderLimitError as e:
            # short waits (per-minute limits) are waited out; long ones (daily limits) stop the run
            if attempt == 2 or (e.wait or 0) > 90:
                raise
            time.sleep((e.wait or 20) + 1)
        except Exception:
            if attempt == 2:
                raise
            time.sleep(10 * (attempt + 1))


def _ask_json(client, model, prompt, schema: type[BaseModel] = None, purpose="other"):
    """Ask for JSON, validate it with the Pydantic schema, and send errors back to the model (3 tries)."""
    if purpose in ("outline", "repair", "regenerate"):
        prompt += brand.prompt_rules()  # tone and words to avoid, when brand rules are on
    err, ask = None, prompt
    for _ in range(3):
        raw = _ask(client, model, ask, purpose)
        try:
            data = json.loads(raw[raw.index("{"): raw.rindex("}") + 1])
            return schema.model_validate(data).model_dump() if schema else data
        except (ValueError, ValidationError) as e:
            err = e
            ask = (prompt + "\n\nYour previous answer was not valid:\n" + str(e)[:1500]
                   + "\nReturn the corrected JSON only.")
    raise RuntimeError(f"The model did not return valid JSON after 3 tries ({str(err)[:300]}). Try a bigger model.")


# ---------- optional: web search / thinking (best-effort tool-calling, see tools.py) ----------
def _call_msg(client, model, messages, purpose, provider=None, **extra):
    """Like _call, but returns the raw response message (so .tool_calls can be read), for the
    agentic tool-calling loop below. Logs the same way as _call."""
    provider = provider or _provider()
    usage.wait_for_call_slot()
    t0, ok, tin, tout, est = time.time(), False, 0, 0, False
    try:
        try:
            raw = client.chat.completions.with_raw_response.create(model=model, messages=messages, **extra)
        except openai.RateLimitError as e:
            headers = getattr(getattr(e, "response", None), "headers", None)
            usage.record_headers(provider, model, headers)
            msg = getattr(e, "message", None) or str(e)
            wait = usage.retry_seconds(msg, headers)
            usage.record_limit_hit(provider, model, msg, wait)
            err = ProviderLimitError(f"{provider} limit reached for {model}"
                                     + (f" (the provider asks to wait {usage._dur(wait)})" if wait else "")
                                     + ". Wait, or choose another LLM in the sidebar.")
            err.wait = wait
            raise err from e
        usage.record_headers(provider, model, raw.headers)
        r = raw.parse()
        ok = True
        m = r.choices[0].message
        u = getattr(r, "usage", None)
        if u and (u.prompt_tokens or u.completion_tokens):
            tin, tout = u.prompt_tokens or 0, u.completion_tokens or 0
        else:
            tin, tout, est = len(json.dumps(messages)) // 4, len(m.content or "") // 4, True
        return m
    finally:
        usage.record_call(provider, model, purpose, tin, tout, time.time() - t0, ok, est)


def _ask_agentic(client, model, prompt, purpose="other", use_tools=False, thinking=False, progress=None):
    """Like _ask, but lets the model call fetch_url/web_search first (tools.py) and asks for more
    reasoning, when the provider supports it. Best-effort: if a call errors with the extra
    tools/reasoning_effort params attached, that round is retried once without them.
    Returns (content, meta) where meta = {"tools_used": bool, "fell_back": bool}: "tools_used" is
    whether the model actually made a tool call (not just that tools were offered); "fell_back" is
    whether the provider rejected tools/reasoning_effort and the call was retried without them."""
    base_extra = {"response_format": {"type": "json_object"}} if _provider() == "ollama" else {}
    want_tools = use_tools and webtools.TOOL_SPECS
    meta = {"tools_used": False, "fell_back": False}
    for attempt in range(3):  # free tiers rate-limit
        try:
            msgs = [{"role": "user", "content": prompt}]
            extras_on = True
            m = None
            for _round in range(4):
                extra = dict(base_extra)
                if extras_on and want_tools:
                    extra["tools"], extra["tool_choice"] = webtools.TOOL_SPECS, "auto"
                if extras_on and thinking:
                    extra["reasoning_effort"] = "high"
                try:
                    m = _call_msg(client, model, msgs, purpose, **extra)
                except ProviderLimitError:
                    raise
                except Exception:
                    if extras_on and extra != base_extra:
                        extras_on = False  # this provider/model rejected tools/reasoning_effort: retry plainly
                        meta["fell_back"] = True
                        continue
                    raise
                calls = getattr(m, "tool_calls", None)
                if not calls:
                    return m.content or "", meta
                meta["tools_used"] = True
                def _tc(c):  # some providers (Gemini) attach extra data a tool call must be echoed back with
                    d = {"id": c.id, "type": "function",
                         "function": {"name": c.function.name, "arguments": c.function.arguments}}
                    extra_content = getattr(c, "extra_content", None)
                    if extra_content:
                        d["extra_content"] = extra_content
                    return d
                msgs.append({"role": "assistant", "content": m.content or "", "tool_calls": [_tc(c) for c in calls]})
                for c in calls:
                    try:
                        args = json.loads(c.function.arguments or "{}")
                    except ValueError:
                        args = {}
                    if progress:
                        if c.function.name == "fetch_url":
                            progress(f"Reading {args.get('url', '...')}...")
                        elif c.function.name == "web_search":
                            progress(f'Searching the web: "{args.get("query", "")}"...')
                    msgs.append({"role": "tool", "tool_call_id": c.id,
                                "content": webtools.run_tool(c.function.name, args)})
            return m.content or "", meta  # ran out of tool rounds; use what it last said
        except ProviderLimitError as e:
            if attempt == 2 or (e.wait or 0) > 90:
                raise
            time.sleep((e.wait or 20) + 1)
        except Exception:
            if attempt == 2:
                raise
            time.sleep(10 * (attempt + 1))


def _ask_json_agentic(client, model, prompt, schema: type[BaseModel] = None, purpose="other",
                      use_tools=False, thinking=False, progress=None):
    """Like _ask_json, but through _ask_agentic's tool-calling + reasoning_effort loop.
    Returns (data, meta) -- see _ask_agentic for meta's shape."""
    if purpose in ("outline", "repair", "regenerate"):
        prompt += brand.prompt_rules()
    err, ask = None, prompt
    for _ in range(3):
        raw, meta = _ask_agentic(client, model, ask, purpose, use_tools=use_tools, thinking=thinking, progress=progress)
        try:
            data = json.loads(raw[raw.index("{"): raw.rindex("}") + 1])
            return (schema.model_validate(data).model_dump() if schema else data), meta
        except (ValueError, ValidationError) as e:
            err = e
            ask = (prompt + "\n\nYour previous answer was not valid:\n" + str(e)[:1500]
                   + "\nReturn the corrected JSON only.")
    raise RuntimeError(f"The model did not return valid JSON after 3 tries ({str(err)[:300]}). Try a bigger model.")


def _condense(transcript, chapters, budget):
    """Fast, LLM-free shrink of a long transcript to ~budget chars, keeping [seconds] markers.
    With chapters: the opening of each chapter. Without: evenly spaced samples."""
    def line(s):
        return f"[{int(s['start'])}] {s['text']}"
    total = sum(len(line(s)) for s in transcript)
    if total <= budget:
        return "\n".join(line(s) for s in transcript)
    if chapters:
        per = max(200, budget // len(chapters))
        out = []
        for i, c in enumerate(chapters):
            end = chapters[i + 1]["start"] if i + 1 < len(chapters) else float("inf")
            seg, n = [], 0
            for s in transcript:
                if c["start"] <= s["start"] < end:
                    seg.append(line(s))
                    n += len(seg[-1])
                    if n >= per:
                        break
            out.append("## " + c["title"] + "\n" + "\n".join(seg))
        return "\n".join(out)[:budget]
    step = max(1, int(total / budget))
    return "\n".join(line(s) for s in transcript[::step])[:budget]


def build_outline(info, transcript, resources, max_slides=12, web_search=False, thinking=False, progress=None):
    """Returns (outline, meta) -- see build_outline_from_text for meta's shape."""
    client, model = _client()
    # One LLM call only: local CPU models are too slow to summarise a long video chunk by chunk.
    text = _condense(transcript, resources["chapters"], _budget())
    prompt = PROMPT.format(n=max_slides, title=info.get("title"), chapters=json.dumps(resources["chapters"]),
                           links=json.dumps(resources["links"][:30]), transcript=text)
    if web_search or thinking:
        return _ask_json_agentic(client, model, prompt, Outline, "outline",
                                  use_tools=web_search, thinking=thinking, progress=progress)
    return _ask_json(client, model, prompt, Outline, "outline"), dict(NO_EXTRAS)


# ---------- quality score of an AI-written outline (LLM as judge) ----------
JUDGE_PROMPT = """You review a slide deck outline that was written from the source below.
Rate it: are the main points of the source covered, is everything on the slides really in the source
(nothing invented), is the order sensible, and is nothing repeated?
Return ONLY JSON: {{"score": int, "notes": str}}
- "score": 1 to 5. 5 = covers the main points faithfully and reads well; 3 = usable but misses or repeats
  something; 1 = misses most of the source or invents facts.
- "notes": one or two short sentences naming the biggest strength or problem (slide numbers start at 1).
Source:
{source}
Outline:
{outline}"""


class Judgement(BaseModel):
    score: int = Field(ge=1, le=5)
    notes: str = ""


def judge_outline(o, source):
    """{"score": 1-5, "notes": str} for an AI-written outline, or None if the check could not run.
    Best-effort: a failure here never stops the deck from being made."""
    try:
        slides = [{k: s.get(k) for k in ("type", "title", "bullets", "left", "right", "table", "quote", "takeaway")
                   if s.get(k)} for s in o.get("slides") or []]
        outline = json.dumps({"title": o.get("title"), "slides": slides}, ensure_ascii=False)
        client, model = _client()
        return _ask_json(client, model, JUDGE_PROMPT.format(
            source=_shorten(source or "", min(_budget(), 30000)), outline=outline), Judgement, "judge")
    except Exception:
        return None


# ---------- regenerate one slide ----------
REGEN_PROMPT = """Rewrite ONE slide of the deck "{deck}". Return ONLY JSON for the slide:
""" + SLIDE_SCHEMA.replace("{", "{{").replace("}", "}}") + """
""" + DESIGN_RULES + """
- Keep the slide about the same topic unless the instruction says otherwise. Keep "timestamp" as {ts}.
Instruction from the user: {instruction}
Current slide:
{slide}
Source text:
{source}"""


def regenerate_slide(slide, source, deck_title="", instruction="", segments=None):
    """New content for one slide. source: the pasted text or transcript text.
    segments: optional transcript [{start, text}] to pick the part around the slide's timestamp."""
    ts = slide.get("timestamp")
    if segments and ts is not None:  # video: the 4 minutes around the slide's moment
        source = "\n".join(f"[{int(s['start'])}] {s['text']}" for s in segments if abs(s["start"] - ts) <= 120)
    client, model = _client()
    return _ask_json(client, model, REGEN_PROMPT.format(
        deck=deck_title, ts=json.dumps(ts), instruction=instruction.strip() or "Make it clearer and more useful.",
        slide=json.dumps(slide), source=_shorten(source or "", min(_budget(), 20000))), Slide, "regenerate")


# ---------- pictures: caption with a local vision model, then match each picture to a slide ----------
def _data_uri(path):
    import base64, io
    from PIL import Image
    im = Image.open(path).convert("RGB")
    im.thumbnail((768, 768))
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=80)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


def caption_images(paths, progress=None):
    """One short caption per picture from a local Ollama vision model (VISION_MODEL, default llava).
    Returns a list of captions, or None when the vision model is not available."""
    base = os.getenv("VISION_BASE_URL", "http://localhost:11434/v1")
    model = os.getenv("VISION_MODEL", "llava")
    client = OpenAI(base_url=base, api_key="ollama")
    caps = []
    for i, p in enumerate(paths, 1):
        if progress:
            progress(f"Looking at picture {i} of {len(paths)}...")
        try:
            caps.append(_call(client, model, [{"role": "user", "content": [
                {"type": "text", "text": "Describe this picture in one short sentence. Mention any visible title or key words."},
                {"type": "image_url", "image_url": {"url": _data_uri(p)}}]}], "caption", provider="ollama").strip())
        except Exception:
            return None
    return caps


MATCH_PROMPT = """Match pictures to slides. Return ONLY JSON: {{"matches": [{{"picture": int, "slide": int}}]}}
- Each picture goes to the slide whose topic fits its description best. At most one picture per slide.
- Skip a picture if no slide fits. Numbers are 0-based.
Slides:
{slides}
Pictures:
{pictures}"""


def match_images(outline, captions):
    """Returns {slide_index: picture_index} using the main LLM, or None if it fails."""
    slides = "\n".join(f"{i}: {s.get('title')} - {'; '.join((s.get('bullets') or [])[:3])}"
                       for i, s in enumerate(outline["slides"]))
    pics = "\n".join(f"{i}: {c}" for i, c in enumerate(captions))
    try:
        client, model = _client()
        data = _ask_json(client, model, MATCH_PROMPT.format(slides=slides, pictures=pics), Matches, "match")
        out = {}
        for m in data["matches"]:
            s, p = m["slide"], m["picture"]
            if 0 <= s < len(outline["slides"]) and 0 <= p < len(captions) and s not in out and p not in out.values():
                out[s] = p
        return out
    except Exception:
        return None


# ---------- quality check and repair of an outline (used by the LangGraph flow) ----------
MAX_BULLETS, MAX_BULLET_CHARS, MAX_SLIDE_CHARS, MAX_TITLE_CHARS = 6, 120, 600, 70


def check_outline(o):
    """Cheap, LLM-free checks of the content. Returns a list of {"slide": index, "problem": text}."""
    issues = []
    for i, s in enumerate(o.get("slides") or []):
        t = s.get("type", "bullets")
        bullets = s.get("bullets") or []
        probs = []
        if not (s.get("title") or "").strip():
            probs.append("the title is empty")
        elif len(s["title"]) > MAX_TITLE_CHARS:
            probs.append(f"the title is longer than {MAX_TITLE_CHARS} characters")
        if t == "bullets":
            if len(bullets) > MAX_BULLETS:
                probs.append(f"{len(bullets)} bullets (max {MAX_BULLETS})")
            if not bullets:
                probs.append("no bullets")
        if t in ("bullets", "section") and any(len(b) > MAX_BULLET_CHARS for b in bullets):
            probs.append(f"a bullet is longer than {MAX_BULLET_CHARS} characters")
        if sum(len(b) for b in bullets) > MAX_SLIDE_CHARS:
            probs.append(f"too much text (over {MAX_SLIDE_CHARS} characters)")
        if t == "two_column":
            for side in ("left", "right"):
                col = s.get(side) or {}
                if len(col.get("bullets") or []) > 5 or any(len(b) > 90 for b in col.get("bullets") or []):
                    probs.append(f"the {side} column has too much text (max 5 bullets of 90 characters)")
        if t == "table" and s.get("table"):
            tb = s["table"]
            if len(tb["columns"]) > 5 or len(tb["rows"]) > 8:
                probs.append("the table is too big (max 5 columns and 8 rows)")
            if any(len(c) > 40 for r in tb["rows"] for c in r):
                probs.append("a table cell is longer than 40 characters")
        if t == "chart" and s.get("chart") and len(s["chart"]["categories"]) > 12:
            probs.append("the chart has more than 12 categories")
        if t == "quote" and len(s.get("quote") or "") > 220:
            probs.append("the quote is longer than 220 characters")
        if probs:
            issues.append({"slide": i, "problem": "; ".join(probs)})
    return issues + brand.find_banned(o)  # words the brand rules do not allow


REPAIR_PROMPT = """Fix these slides so they fit on a slide. Keep the meaning, the slide type and the facts;
do not invent anything. Limits: title max {max_t} characters; 3-{max_b} bullets of max {max_c} characters;
two columns max 5 bullets of 90 characters each; tables max 5 columns, 8 rows, 40 characters per cell;
charts max 12 categories; quotes max 220 characters.
Return ONLY JSON: {{"slides": [SLIDE with an extra "index": int]}} where SLIDE is
""" + SLIDE_SCHEMA.replace("{", "{{").replace("}", "}}") + """
Slides to fix (index, problem, current content):
{items}"""


def repair_outline(o, issues):
    """Ask the LLM to rewrite only the slides with problems. Returns a new outline."""
    items = "\n".join(json.dumps({"index": it["slide"], "problem": it["problem"], "slide": o["slides"][it["slide"]]})
                      for it in issues)
    client, model = _client()
    data = _ask_json(client, model, REPAIR_PROMPT.format(max_t=MAX_TITLE_CHARS, max_b=MAX_BULLETS,
                                                         max_c=MAX_BULLET_CHARS, items=items), Repair, "repair")
    fixed = dict(o, slides=list(o["slides"]))
    for s in data["slides"]:
        i = s.pop("index")
        if 0 <= i < len(fixed["slides"]):
            keep_ts = fixed["slides"][i].get("timestamp")
            fixed["slides"][i] = {**s, "timestamp": keep_ts}
    return fixed
