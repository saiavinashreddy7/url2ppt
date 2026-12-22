"""Streamlit UI: a YouTube URL, pasted text or an existing PowerPoint, PDF or Word document in, a PowerPoint in your
template out.

Each run goes through the LangGraph flow in url2ppt/graph.py, which pauses for the user's choices:
the slide count (YouTube) and the review screen (pasted text, and "Edit slides and rebuild" on any
finished deck). The review screen edits every part of a slide, regenerates single slides with the AI,
reorders or drops slides and places pictures. After the build, the deck is checked visually.
"""
import hashlib, io, os, re, shutil, tempfile, threading, time, uuid, zipfile
from pathlib import Path

import pandas as pd
import streamlit as st
from dotenv import load_dotenv

load_dotenv()

import datetime  # noqa: E402

from url2ppt import brand, cleanup, office, outline as ol, usage  # noqa: E402
from url2ppt import tools as webtools  # noqa: E402
from url2ppt.convert import Cancelled  # noqa: E402
from url2ppt.graph import make_graph, paused_runs, step  # noqa: E402
from url2ppt.rewrite import LENGTHS, TONES  # noqa: E402
from url2ppt.pipeline import (edit_inputs, list_versions, load_result, recommend_slides_text,  # noqa: E402
                              restore_version)
from url2ppt.schema import CHART_KINDS, SLIDE_TYPES  # noqa: E402
from url2ppt.template_check import check_template  # noqa: E402

DEFAULT_TEMPLATE = "templates/template.pptx"
TYPE_NAMES = {"bullets": "Bullets", "section": "Section divider", "two_column": "Two columns", "table": "Table",
              "chart": "Chart", "quote": "Quote"}

st.set_page_config(page_title="URL to PPT", page_icon="📑", layout="wide")
st.title("📑 URL to PPT")
st.caption("Paste a YouTube link, paste a transcript or text, or upload a PowerPoint, PDF or Word document. "
           "Get a PowerPoint in your template.")


# ---------------- sidebar ----------------
@st.cache_data(show_spinner=False)
def _template_report(path, digest):  # digest: re-check when the file changes
    return check_template(path)


@st.cache_data(show_spinner=False, ttl=3600)
def _models_for(provider):  # one call an hour per provider, not one per rerun
    return ol.list_models(provider)


with st.sidebar:
    st.header("Options")
    screenshots = st.checkbox("Take screenshots (YouTube)", value=True)
    default_slides = st.number_input(
        "Default number of slides (0 = automatic)", min_value=0, max_value=200, value=0, step=1,
        help="0: suggest a count from the video's chapters/length or the text's word count each time, as before. "
             "Any other number: pre-fill that count instead, for video and pasted-text decks. You can still "
             "change it before building.")
    # API keys are read from .env only and never shown in the page.
    KEY_VARS = {"gemini": "GEMINI_API_KEY", "groq": "GROQ_API_KEY", "openrouter": "OPENROUTER_API_KEY", "ollama": None}
    ready = [p for p, v in KEY_VARS.items() if v is None or os.getenv(v)]
    default = os.getenv("LLM_PROVIDER", "gemini")
    provider = st.selectbox(
        "Free LLM", list(KEY_VARS), index=list(KEY_VARS).index(default) if default in KEY_VARS else 0,
        format_func=lambda p: p + ("" if p in ready else "  (no key in .env)"))
    os.environ["LLM_PROVIDER"] = provider
    if provider not in ready:
        st.warning(f"Add {KEY_VARS[provider]} to the .env file, then restart the app.")

    # Model picker: the provider's own list, so retired/new model names need no code change.
    # "Default" means "don't set LLM_MODEL", which is not the same as setting it to an empty string.
    preset_model = ol.default_model(provider)
    DEFAULT_LABEL = f"Default ({preset_model})"
    models = _models_for(provider) if provider in ready else []
    choices = [DEFAULT_LABEL] + [m for m in models if m != preset_model]
    env_model = os.getenv("LLM_MODEL", "")
    picked = st.selectbox(
        "Model", choices, index=choices.index(env_model) if env_model in choices else 0,
        help="A bigger model usually writes better slides but is slower and uses up a free tier faster. "
             "The list comes from the provider; leave it on Default unless you have a reason to change it.")
    if picked == DEFAULT_LABEL:
        os.environ.pop("LLM_MODEL", None)
    else:
        os.environ["LLM_MODEL"] = picked
    if provider in ready and not models:
        st.caption("Couldn't list this provider's models; using the default.")

    up = st.file_uploader("PPT template (optional)", type=["pptx"],
                          help="The deck is built inside this template, using its layouts, fonts and colours.")
    if up is not None:  # keep uploaded templates so a deck can be rebuilt later
        blob = up.getvalue()
        digest = hashlib.sha1(blob).hexdigest()[:12]
        template_path = Path("output/templates") / f"{digest}.pptx"
        template_path.parent.mkdir(parents=True, exist_ok=True)
        if not template_path.exists():
            template_path.write_bytes(blob)
        template_path = str(template_path)
    else:
        template_path, digest = DEFAULT_TEMPLATE, "default"
    rep = _template_report(template_path, digest)
    icon = {"good": "✅", "warning": "⚠️", "problem": "❌"}[rep["level"]]
    with st.expander(f"{icon} Template check", expanded=rep["level"] != "good"):
        st.write(rep["summary"])
        if rep["details"]:
            d = rep["details"]
            st.caption(f"{d['slide_size']} · fonts: {d['fonts']['headings']} / {d['fonts']['body']}")
            st.markdown("**How each slide type is built**")
            st.table(pd.DataFrame([{"Slide type": TYPE_NAMES[k], "Built with": v} for k, v in rep["support"].items()]))
        for n in rep["notes"]:
            (st.error if n["level"] == "problem" else st.warning if n["level"] == "warning" else st.caption)(n["text"])

    u = usage.summary(86400)
    lim = u["limits"]
    with st.expander("📊 Usage today"):
        c1, c2 = st.columns(2)
        c1.metric("Decks today", f"{u['runs']}" + (f" / {lim['per_day']}" if lim["per_day"] else ""))
        c2.metric("Last hour", f"{u['runs_last_hour']}" + (f" / {lim['per_hour']}" if lim["per_hour"] else ""))
        c1.metric("AI calls", u["total"]["calls"])
        c2.metric("Est. cost", f"${u['total']['cost']:.2f}")
        st.caption(f"Tokens: {u['total']['tokens_in']:,} in, {u['total']['tokens_out']:,} out. "
                   f"Max {lim['calls_per_minute']} AI calls per minute. Limits and prices are set in .env.")
        if u["by_model"]:
            st.dataframe(pd.DataFrame(u["by_model"]), hide_index=True, width="stretch")
        st.markdown("**Provider limits** (the providers' own free-tier quotas)")
        for row in usage.provider_status(list(KEY_VARS)):
            if row["provider"] not in ready and not row["calls_today"]:
                continue
            hit = row["last_hit"] and row["last_hit"]["ago"] < 3600
            st.markdown(("🔴 " if hit else "🟢 ") + f"**{row['provider']}**")
            for line in usage.describe(row):
                st.caption(line)
        if provider in ready and provider != "ollama" and st.button(f"Check {provider} limits now",
                                                                    help="Sends one tiny request to read the limits"):
            try:
                ol.ping()
                st.rerun()
            except Exception as e:
                st.error(_friendly(e))

    b = brand.load()
    with st.expander("🎨 Brand rules" + (" (on)" if b["enabled"] else " (off)")):
        st.caption("Applied to every new deck while switched on: logo on every slide, fonts and accent colour "
                   "for the whole deck, tone and words for the AI.")
        on = st.toggle("Use brand rules", b["enabled"])
        logo_up = st.file_uploader("Logo", type=["png", "jpg", "jpeg"], key="brand_logo",
                                   help="PNG with a transparent background looks best.")
        if b["logo"]:
            st.image(b["logo"], width=120)
            remove_logo = st.checkbox("Remove the logo")
        else:
            remove_logo = False
        c1, c2 = st.columns(2)
        pos = c1.selectbox("Logo corner", brand.CORNERS, index=brand.CORNERS.index(b["logo_position"]),
                           help="If that corner is taken by the template or by text, the next free one is used.")
        size = c2.slider("Logo size (% of slide height)", 3, 20, int(b["logo_size"]))
        on_cover = st.checkbox("Logo on the cover slide too", b["logo_on_cover"])
        head = c1.text_input("Heading font", b["heading_font"], placeholder="template's")
        body = c2.text_input("Body font", b["body_font"], placeholder="template's")
        use_acc = st.checkbox("Own accent colour", bool(b["accent"]),
                              help="Labels, takeaways, bars, picture frames, tables and charts.")
        acc = st.color_picker("Accent colour", b["accent"] or "#1F6FEB", disabled=not use_acc)
        tone = st.text_input("Tone and style for the AI", b["tone"], placeholder="e.g. formal, British spelling")
        avoid = st.text_area("Words to avoid (one per line)", "\n".join(b["avoid"]), height=90,
                             help="A word alone is never used by the AI and is flagged if it appears. "
                                  "'old => new' is replaced automatically, e.g. 'customers => clients'.")
        draft = {**b, "enabled": on, "logo_position": pos, "logo_size": size, "logo_on_cover": on_cover,
                 "heading_font": head, "body_font": body, "accent": acc if use_acc else "", "tone": tone,
                 "avoid": avoid.splitlines()}
        for w in brand.font_warnings(draft):
            st.warning(w)
        if st.button("Save brand rules", type="primary"):
            if logo_up is not None:
                draft["logo"] = brand.save_logo(logo_up.getvalue(), Path(logo_up.name).suffix)
            elif remove_logo:
                draft["logo"] = ""
            brand.save(draft)
            st.success("Saved. New decks use these rules.")
            st.rerun()


def _fmt(sec):
    sec = int(sec or 0)
    return f"{sec // 3600}:{sec % 3600 // 60:02d}:{sec % 60:02d}" if sec >= 3600 else f"{sec // 60}:{sec % 60:02d}"


def _friendly(e):
    """Readable error text: drop terminal colour codes and explain common YouTube blocks."""
    msg = re.sub(r"\x1b\[[0-9;]*m|\[[0-9;]*m", "", str(e)).strip()
    low = msg.lower()
    if "not a bot" in low or "sign in to confirm" in low:
        return ("YouTube is asking to confirm you're not a bot, so the video could not be read. "
                "This is usually temporary. Try again later, use another network (for example a phone hotspot), "
                "or copy the transcript from YouTube (… menu → Show transcript) and use the Paste text tab.")
    if "private video" in low or "members-only" in low or "video unavailable" in low:
        return "This video can't be opened (private, members-only or removed). Try another link or paste the transcript."
    if "429" in low or "too many requests" in low:
        return "YouTube is limiting requests right now (too many requests). Wait a few minutes and try again."
    return msg


@st.cache_resource
def _graph():
    return make_graph()  # one graph (and its in-memory checkpointer) for the whole app


@st.cache_resource
def _cleanup_once():
    return cleanup.run()  # old uploads and temp folders (CLEANUP_DAYS in .env)


_cleanup_once()

st.session_state.setdefault("active", None)


def _ts_val(ts):
    """A paused run's checkpoint ts (an ISO string, or already a number) as unix seconds."""
    if isinstance(ts, (int, float)):
        return ts
    try:
        return datetime.datetime.fromisoformat(str(ts)).timestamp()
    except ValueError:
        return 0.0


def _sessions():
    """Every session the sidebar chat list can show, newest first: in-memory runs (running, paused,
    done, failed, stopped), runs paused on disk but not open in memory, and finished decks on disk.
    Each entry: {key, kind, title, status, ts, tid}, plus tid/payload/path to hydrate it when picked."""
    out = []
    for key in ("vid", "txt", "ppt", "edit", "batch"):
        run = st.session_state.get(key)
        if not run:
            continue
        data = run.get("data") or {}
        title = (data.get("title") or data.get("deck_title") or {"vid": "Video", "txt": "Text",
                 "ppt": "PowerPoint", "edit": "Edit", "batch": "Batch convert"}[key])
        job = run.get("job") or {}
        out.append({"key": key, "kind": key, "title": title, "status": run.get("status") or "running",
                    "ts": job.get("t0", time.time()), "tid": run.get("tid")})
    _open_tids = {r["tid"] for r in out if r.get("tid")}
    for r in paused_runs(_graph()):
        if r["thread_id"] in _open_tids:
            continue
        kind = {"ppt": "ppt", "text": "txt", "video": "vid", "edit": "edit"}.get(r["mode"], "ppt")
        out.append({"key": f"disk-paused:{r['thread_id']}", "kind": kind, "title": r["title"] or "Untitled",
                    "status": "paused", "ts": _ts_val(r["ts"]), "tid": r["thread_id"], "payload": r["payload"]})
    for p in sorted((p for p in Path("output").glob("*.pptx") if p.with_suffix(".outline.json").exists()),
                    key=lambda p: p.stat().st_mtime, reverse=True):
        out.append({"key": f"disk-done:{p.name}", "kind": "done", "title": p.stem, "status": "done",
                    "ts": p.stat().st_mtime, "path": p})
    return sorted(out, key=lambda s: s["ts"], reverse=True)


def _delete_deck_files(stem):
    """Remove every file a built deck left behind in output/: the deck itself (every sidecar file and
    every saved version), its pictures and previews. Never touches another deck's files (each is named
    from its own stem, so a prefix match could catch "Report" and "Report Q2" alike -- this does not)."""
    out = Path("output")
    for ext in (".pptx", ".pdf", ".outline.json", ".transcript.json", ".resources.json",
               ".qa.json", ".convert.json"):
        (out / f"{stem}{ext}").unlink(missing_ok=True)
    for sub in ("pictures", "previews"):
        shutil.rmtree(out / sub / stem, ignore_errors=True)
    shutil.rmtree(out / "previews" / f"{stem}__original", ignore_errors=True)
    shutil.rmtree(out / "versions" / stem, ignore_errors=True)


def _delete_session(s):
    """Remove one sidebar entry for good: the in-memory run, its paused checkpoint (so it can't come back
    after a restart), and any finished deck it left in output/. Called only after the user confirms."""
    tid = s.get("tid")
    if tid:
        try:
            _graph().checkpointer.delete_thread(tid)
        except Exception:
            pass
    if s["key"] in ("vid", "txt", "ppt", "edit", "batch"):
        run = st.session_state.pop(s["key"], None)
        pptx = ((run or {}).get("data") or {}).get("pptx")
        if pptx:
            _delete_deck_files(Path(pptx).stem)
    elif s["key"].startswith("disk-done:"):
        _delete_deck_files(Path(s["key"].split(":", 1)[1]).stem)
    if st.session_state.get("active") in (s["key"], s.get("kind")):
        st.session_state["active"] = None


def _start_job(key, fn, label, run=None):
    """Run fn(say) in the background; the page shows progress (job_panel) and a Stop button.
    fn returns (status, data). say(message) raises Cancelled once the user pressed Stop."""
    run = run if run is not None else {"tid": str(uuid.uuid4())}
    job = {"msgs": [], "done": False, "cancel": False, "error": None, "result": None, "label": label,
           "t0": time.time()}

    def say(m):
        if job["cancel"]:
            raise Cancelled("Stopped by you.")
        job["msgs"].append(str(m))

    def work():
        try:
            job["result"] = fn(say)
        except Exception as e:  # shown by the panel
            job["error"] = e
        finally:
            job["done"] = True

    run.update(status="running", job=job, error=None)
    st.session_state[key] = run
    threading.Thread(target=work, daemon=True).start()
    return run


def _go(key, value, resume=False, label="Working..."):
    """Start or resume a graph run in the background; its status is kept in st.session_state[key]."""
    run = st.session_state.get(key) or {}
    if not resume:
        run = {"tid": str(uuid.uuid4())}
    graph, tid = _graph(), run["tid"]
    return _start_job(key, lambda say: step(graph, tid, value, progress=say, resume=resume), label, run)


def _finish_job(key):
    """Move a finished background job's result into the run; returns True when something changed."""
    run = st.session_state.get(key) or {}
    job = run.get("job")
    if not job or not job["done"] or run.get("status") != "running":
        return False
    if job["error"] is not None:
        e = job["error"]
        run["status"], run["data"] = ("stopped" if isinstance(e, Cancelled) else "failed"), None
        run["error"] = "Stopped." if isinstance(e, Cancelled) else _friendly(e)
    else:
        run["status"], run["data"] = job["result"]
    return True


@st.fragment(run_every=1.0)
def _job_progress(key):
    run = st.session_state.get(key) or {}
    job = run.get("job")
    if not job:
        return
    if _finish_job(key):
        st.rerun()
    msgs = job["msgs"]
    last = msgs[-1] if msgs else job["label"]
    m = re.search(r"(\d+)(?:-\d+)? of (\d+)", last)
    frac = min(1.0, int(m.group(1)) / max(1, int(m.group(2)))) if m else None
    took = int(time.time() - job["t0"])
    st.markdown(f"**{job['label']}** · {took // 60}:{took % 60:02d}")
    if frac is not None:
        st.progress(frac, text=last)
    else:
        st.progress(0.0 if not msgs else min(0.95, 0.1 + 0.05 * len(msgs)), text=last)
    u = usage.summary(86400)
    st.caption(f"Using **{os.getenv('LLM_PROVIDER', 'gemini')}** · {u['total']['calls']} AI call(s) today "
               f"(~${u['total']['cost']:.4f})")
    if job["cancel"]:
        st.caption("Stopping after the current step...")
    elif st.button("⏹ Stop", key=f"stop_{key}_{run['tid']}", help="Cancel this run after the current step."):
        job["cancel"] = True
    with st.expander(f"Steps so far ({len(msgs)})"):
        st.text("\n".join(msgs[-200:]))


def job_panel(key):
    """Progress of a running job, or the error of a failed one."""
    run = st.session_state.get(key) or {}
    if run.get("status") == "running":
        if _finish_job(key):
            st.rerun()
        _job_progress(key)
    elif run.get("status") in ("failed", "stopped") and run.get("error"):
        (st.warning if run["status"] == "stopped" else st.error)(run["error"])


# ---------------- review screen (text runs and edit runs) ----------------
def _lines(text):
    return [l.strip(" -•\t") for l in (text or "").splitlines() if l.strip(" -•\t")]


def _lines_levels(text):
    """Lines and their indent level: 2 leading spaces (or a tab) per sub-point level."""
    lines, levels = [], []
    for l in (text or "").splitlines():
        if not l.strip(" -•\t"):
            continue
        lead = len(l.replace("\t", "  ")) - len(l.replace("\t", "  ").lstrip(" "))
        lines.append(l.strip(" -•\t"))
        levels.append(min(4, lead // 2))
    return lines, levels


def _indented(bullets, levels):
    levels = list(levels or [])
    return "\n".join("  " * (levels[i] if i < len(levels) else 0) + b for i, b in enumerate(bullets or []))


def _code_text(sl):
    """Bullets with code lines shown as `  code (a backtick, then the line with its own indent)."""
    mono, lv = sl.get("mono") or [], sl.get("levels") or []
    out = []
    for j, b in enumerate(sl.get("bullets") or []):
        m = mono[j] if j < len(mono) else 0
        out.append("`" + " " * (m - 1) + b if m else "  " * (lv[j] if j < len(lv) else 0) + b)
    return "\n".join(out)


def _parse_code_text(text):
    bullets, levels, mono = [], [], []
    for line in text.splitlines():
        if not line.strip():
            continue
        if line.startswith("`"):
            raw = line[1:]
            bullets.append(raw.strip())
            levels.append(0)
            mono.append(len(raw) - len(raw.lstrip(" ")) + 1)
        else:
            b, lv = _lines_levels(line)
            if b:
                bullets.append(b[0])
                levels.append(lv[0])
                mono.append(0)
    return bullets, levels, mono


def _slide_editor(tid, i, sl, ver, source, segments, deck_title, exact=False, tone=""):
    """Fields for one slide; returns the edited slide dict. exact: a converted deck (no AI rewrite)."""
    k = f"{tid}_{i}_{ver}"
    t = sl.get("type", "bullets")
    s = dict(sl)
    if t == "bullets" and any(sl.get("mono") or []):
        st.caption("Code lines start with a backtick ` followed by the line exactly as shown (spaces kept).")
        s["bullets"], s["levels"], s["mono"] = _parse_code_text(st.text_area(
            "Lines", _code_text(sl), key=f"b_{k}", height=220))
    elif t == "bullets":
        s["bullets"], s["levels"] = _lines_levels(st.text_area(
            "Bullets (one per line; start a line with 2 spaces for a sub-point)",
            _indented(sl.get("bullets"), sl.get("levels")), key=f"b_{k}", height=150))
        s["numbered"] = st.checkbox("Numbered list", bool(sl.get("numbered")), key=f"nb_{k}")
    elif t == "section":
        s["bullets"] = _lines(st.text_area("Subtitle (first line is used)", "\n".join(sl.get("bullets") or []),
                                           key=f"b_{k}", height=80))
    elif t == "two_column":
        c1, c2 = st.columns(2)
        left, right = sl.get("left") or {}, sl.get("right") or {}
        for side, col, c, kk in (("left", left, c1, "l"), ("right", right, c2, "r")):
            head = c.text_input(f"{side.title()} heading", col.get("heading", ""), key=f"{kk}h_{k}")
            bl, lv = _lines_levels(c.text_area(f"{side.title()} bullets (2 spaces = sub-point)",
                                               _indented(col.get("bullets"), col.get("levels")), key=f"{kk}b_{k}"))
            s[side] = {"heading": head, "bullets": bl, "levels": lv}
    elif t == "table":
        tb = sl.get("table") or {"columns": ["Item", "Detail"], "rows": [["", ""]]}
        st.caption("One row per line, cells separated by | . The first line is the header.")
        raw = st.text_area("Table", "\n".join(" | ".join(r) for r in [tb["columns"]] + tb["rows"]), key=f"t_{k}",
                           height=180)
        rows = [[c.strip() for c in l.split("|")] for l in raw.splitlines() if l.strip()]
        s["table"] = {"columns": rows[0], "rows": rows[1:], "header": tb.get("header", True)} if len(rows) >= 2 \
            else None
    elif t == "chart":
        ch = sl.get("chart") or {"kind": "column", "categories": [], "series": [], "unit": ""}
        c1, c2 = st.columns(2)
        kind = c1.selectbox("Chart kind", list(CHART_KINDS),
                            index=list(CHART_KINDS).index(ch.get("kind", "column")), key=f"ck_{k}")
        unit = c2.text_input("Unit (axis label)", ch.get("unit", ""), key=f"cu_{k}")
        cats = st.text_input("Categories (comma separated)", ", ".join(ch.get("categories") or []), key=f"cc_{k}")
        st.caption("One series per line: name: value, value, ... (one value per category)")
        ser_raw = st.text_area("Series", "\n".join(f"{x.get('name', '')}: {', '.join(f'{v:g}' for v in x['values'])}"
                                                    for x in ch.get("series") or []), key=f"cs_{k}")
        series = []
        try:
            for l in ser_raw.splitlines():
                if ":" in l:
                    name, vals = l.split(":", 1)
                    series.append({"name": name.strip(), "values": [float(v) for v in vals.split(",") if v.strip()]})
        except ValueError:
            st.warning("Series values must be numbers.")
        s["chart"] = {"kind": kind, "unit": unit, "categories": [c.strip() for c in cats.split(",") if c.strip()],
                      "series": series, "title": ch.get("title", ""), "category_label": ch.get("category_label", "")}
    elif t == "quote":
        s["quote"] = st.text_area("Quote", sl.get("quote", ""), key=f"q_{k}")
        s["author"] = st.text_input("Author", sl.get("author", ""), key=f"qa_{k}")
    if t != "section":
        s["takeaway"] = st.text_input("Takeaway line", sl.get("takeaway", ""), key=f"tk_{k}")
    s["notes"] = st.text_area("Speaker notes", sl.get("notes", ""), key=f"n_{k}", height=80)

    from url2ppt.schema import clean_slide
    if clean_slide(s)["type"] != t:
        st.warning(f"This {TYPE_NAMES[t].lower()} slide is missing data, so it will be built as a bullet slide.")

    if exact:  # converted deck: words are only changed by hand
        return s, False
    c1, c2 = st.columns([3, 1])
    instr = c1.text_input("Ask the AI to rewrite this slide", key=f"ri_{k}",
                          placeholder="e.g. simpler words, make it a table, focus on the costs")
    if c2.button("Regenerate", key=f"rg_{k}"):
        with st.spinner("Rewriting the slide..."):
            try:
                ask = (f"Tone: {tone} ({TONES.get(tone, '')}). Keep every number, name and term exactly. "
                       if tone else "") + instr
                new = ol.regenerate_slide(s, source, deck_title, ask, segments)
                new["timestamp"] = sl.get("timestamp")
                for keep in ("source", "hidden", "layout"):  # a converted slide keeps where it came from
                    if sl.get(keep) is not None:
                        new[keep] = sl[keep]
                return new, True
            except Exception as e:
                st.error(f"Could not regenerate: {_friendly(e)}")
    return s, False


def review_screen(key, label_build, panel=True):
    if panel:
        job_panel(key)
    run = st.session_state.get(key)
    if not (run and run.get("status") == "paused" and run["data"]["step"] == "approve"):
        return
    d, tid = run["data"], run["tid"]
    store_key = f"ed_{tid}"
    if store_key not in st.session_state:
        st.session_state[store_key] = {"slides": {i: dict(s) for i, s in enumerate(d["outline"]["slides"])},
                                       "order": {i: i + 1 for i in range(len(d["outline"]["slides"]))},
                                       "keep": {i: True for i in range(len(d["outline"]["slides"]))}, "ver": 0}
    ed = st.session_state[store_key]
    n = len(ed["slides"])

    exact = bool(d.get("exact"))
    is_ppt = d.get("kind") == "ppt"
    rw = d.get("rewrite") or {}
    polish_info = d.get("polish") or {}
    polished = sorted(set(polish_info.get("changed") or []))
    st.markdown(f"#### Review and edit the slides ({n} slides)")
    if rw:
        st.info(f"✨ Rewritten by the AI in a **{rw.get('tone')}** tone ({(rw.get('length') or '').lower()})"
                + (f", translated to **{rw['language'].strip()}**" if rw.get("language", "").strip() else "")
                + (f". It also picked a better layout for {len(polished)} slide(s) before rewriting them"
                   if polished else "")
                + ". Tables, chart numbers, code and exact pictures were not changed, and the speaker notes are as "
                "they were. Check each slide below; **Regenerate** rewrites one slide again. After the build, a "
                "facts check makes sure every number and key term of the original is still there.")
    elif polished:
        st.info(f"✨ The AI picked a better layout for **{len(polished)}** of {n} slides (table, two columns or "
                "quote where it fits — light rewording only). The rest were converted word for word. Open "
                "\"What the conversion did\" below to see which slides changed and how. After the build, a facts "
                "check makes sure every number and key term of the original is still there.")
    elif d.get("polish") is not None:
        st.info("Converted word for word: the AI checked every plain slide for a better layout and found the "
                "original already fit best, so nothing was reworded. Long text and long tables continue on the "
                "next slide instead of being cut. Anything you change here is shown in the nothing-lost check "
                "after the build.")
    elif exact:
        st.info("Converted word for word: no AI was used and nothing was reworded. Long text and long tables "
                "continue on the next slide instead of being cut. Anything you change here is shown in the "
                "nothing-lost check after the build.")
    if d.get("web_search") or d.get("thinking"):
        ex = d.get("ai_extras") or {}
        provider = os.getenv("LLM_PROVIDER", "gemini")
        parts = []
        if d.get("web_search"):
            parts.append("🔍 Web search: used." if ex.get("tools_used")
                         else f"🔍 Web search was requested, but {provider} didn't support it here — the outline "
                              "was written without it." if ex.get("fell_back")
                         else "🔍 Web search was available, but the model didn't need it for this outline.")
        if d.get("thinking"):
            parts.append("🧠 Thinking: extra reasoning was used." if not ex.get("fell_back")
                         else f"🧠 Thinking was requested, but {provider} didn't support it here — the outline was "
                              "written without the extra reasoning.")
        st.caption(" ".join(parts))
    ev = d.get("outline_eval")
    if ev:
        st.caption(f"🧪 AI quality check: **{ev['score']}/5**" + (f" — {ev['notes']}" if ev.get("notes") else "")
                   + " (a second AI opinion on how well the outline covers the source; check the slides yourself too)")
    items = d.get("items") or st.session_state.get(f"pptitems_{tid}") or []
    if is_ppt and items:
        with st.expander(f"What the conversion did ({len(items)} notes)"):
            for it in items:
                st.markdown(f"- {'Slide ' + str(it['slide']) + ': ' if it['slide'] else ''}{it['text']}")
    font_map = {}
    if is_ppt and d.get("fonts"):
        with st.expander(f"Fonts ({len(d['fonts'])} used in the original)"):
            st.caption("By default the template's fonts are used everywhere. Keep an original font only where it "
                       "matters. A wider font makes text longer: the visual check after the build reports any "
                       "text that no longer fits.")
            choices = ["Template font (recommended)", "Calibri", "Arial", "Segoe UI", "Aptos", "Georgia",
                       "Verdana", "Times New Roman", "Consolas"]
            for f_, cnt in sorted(d["fonts"].items(), key=lambda x: -x[1]):
                opts = choices[:1] + [f"Keep {f_}"] + [c for c in choices[1:] if c != f_]
                pick = st.selectbox(f"{f_} ({cnt} lines)", opts, key=f"font_{tid}_{f_}")
                font_map[f_] = "" if pick == choices[0] else f_ if pick.startswith("Keep ") else pick
    deck_title = st.text_input("Deck title", value=d["title"], key=f"dtitle_{tid}")
    st.caption("Change **Order** to move slides (1 = first), untick **Keep** to drop a slide, and edit the type, "
               "topic heading and title here. Open a slide below to edit its content or let the AI rewrite it.")
    table = pd.DataFrame([{"Order": ed["order"][i], "Keep": ed["keep"][i], "Type": TYPE_NAMES[s.get("type", "bullets")],
                           "Topic heading": s.get("section", ""), "Slide title": s.get("title", ""),
                           "Content": " · ".join((s.get("bullets") or [])[:2]), "index": i}
                          for i, s in ed["slides"].items()])
    edited = st.data_editor(
        table, key=f"slides_{tid}_{ed['ver']}", hide_index=True, width="stretch",
        column_order=["Order", "Keep", "Type", "Topic heading", "Slide title", "Content"],
        column_config={
            "Order": st.column_config.NumberColumn(min_value=1, step=1, width="small"),
            "Keep": st.column_config.CheckboxColumn(width="small"),
            "Type": st.column_config.SelectboxColumn(options=[TYPE_NAMES[t] for t in SLIDE_TYPES], required=True),
            "Topic heading": st.column_config.TextColumn(help="The small label above the slide, e.g. BASICS"),
            "Slide title": st.column_config.TextColumn(),
            "Content": st.column_config.TextColumn(disabled=True, help="First bullets, for reference"),
        })
    back = {v: k for k, v in TYPE_NAMES.items()}
    for _, r in edited.iterrows():  # keep the table's edits in the store
        i = int(r["index"])
        ed["order"][i] = int(r["Order"]) if pd.notna(r["Order"]) else n + 1
        ed["keep"][i] = bool(r["Keep"])
        sl = ed["slides"][i]
        sl["type"], sl["section"], sl["title"] = back.get(r["Type"], "bullets"), str(r["Topic heading"] or ""), \
            str(r["Slide title"] or "")
    order = sorted((i for i in ed["slides"] if ed["keep"][i]), key=lambda i: (ed["order"][i], i))
    if not order:
        st.warning("Keep at least one slide.")
    else:
        st.markdown("**Order:** " + " → ".join(f"{m}. {ed['slides'][i]['title']}" for m, i in enumerate(order, 1)))
    if d["issues"]:
        st.info("Still long after automatic fixing: "
                + "; ".join(f"'{d['outline']['slides'][it['slide']].get('title', '')}': {it['problem']}"
                            for it in d["issues"]))

    regenerated = False
    pic_of = {int(k): d["images"][int(j)] for k, j in d.get("placement") or [] if int(j) < len(d["images"])}
    editable = d.get("editable") or {}
    layouts = ["Automatic"] + list(d.get("layouts") or [])

    if order:
        if ed.get("focus") not in order:
            ed["focus"] = order[0]
        i = ed["focus"]
        pos = order.index(i) + 1
        sl = ed["slides"][i]
        pic = pic_of.get(i)
        src = str(sl.get("source")) if sl.get("source") is not None else None
        has_text = bool(sl.get("bullets") or sl.get("table") or sl.get("chart") or sl.get("left") or sl.get("quote"))

        nav1, nav2, nav3 = st.columns([1, 5, 1])
        if nav1.button("◀ Previous", disabled=pos == 1, key=f"prev_{tid}", width="stretch"):
            ed["focus"] = order[pos - 2]
            st.rerun()
        nav2.markdown(f"<p style='text-align:center'>Editing slide <b>{pos} of {len(order)}</b></p>",
                      unsafe_allow_html=True)
        if nav3.button("Next ▶", disabled=pos == len(order), key=f"next_{tid}", width="stretch"):
            ed["focus"] = order[pos]
            st.rerun()

        st.markdown(f"##### {pos}. {sl.get('title', '')}  ·  {TYPE_NAMES[sl.get('type', 'bullets')]}"
                   + ("  ·  🖼 picture" if pic else ""))
        if pic and Path(pic).exists():  # show the slide's picture where the slide is edited
            exact_pic = "_exact" in Path(pic).stem
            st.image(pic, width=360, caption=(
                "Exact picture of the original (chart, diagram or code that can't be rebuilt from data)"
                if exact_pic else "Picture on this slide") + ("" if has_text else
                ". The original slide has no other text, so there are no bullets."))
        if is_ppt and src in editable:
            if st.checkbox("✏️ Make this editable (text you can change, instead of the exact picture)",
                           key=f"edt_{tid}_{src}",
                           help="The words of the diagram/code become normal text in your template; code keeps "
                           "its own font and indents. The look of the original diagram is not kept."):
                st.caption("It will become: " + " · ".join(editable[src][:6])
                          + (" ..." if len(editable[src]) > 6 else ""))
        if is_ppt and len(layouts) > 1:
            cur = sl.get("layout") or "Automatic"
            pick = st.selectbox("Template layout", layouts, index=layouts.index(cur) if cur in layouts else 0,
                                key=f"lay_{tid}_{i}_{ed['ver']}",
                                help="Automatic picks the best layout of your template for this slide type.")
            sl["layout"] = "" if pick == "Automatic" else pick
        new, regen = _slide_editor(tid, i, sl, ed["ver"], d.get("source") or "", d.get("transcript"), deck_title,
                                   exact, rw.get("tone", ""))
        ed["slides"][i] = {**sl, **new}
        regenerated = regen
    if regenerated:  # new widget keys so the editor shows the new text
        ed["ver"] += 1
        st.rerun()
    # make_editable is read back here (not accumulated in the loop above) since only the focused
    # slide's checkbox renders each run; Streamlit keeps every widget's value in session_state regardless.
    make_editable = [int(s) for s in {str(ed["slides"][i].get("source")) for i in order
                                      if ed["slides"][i].get("source") is not None}
                     if s in editable and st.session_state.get(f"edt_{tid}_{s}")]

    choice = {}  # picture index -> original slide index
    shown = [j for j in range(len(d["images"])) if j not in set(d.get("hidden_images") or [])]
    if shown:
        how = {"matched": "Suggested by matching each picture to the slide topics.",
               "order": "Suggested in upload order.", "kept": "Where they were in the deck."}.get(d["how"], "")
        with st.expander(f"🖼 Assign pictures to slides ({len(shown)})"):
            st.caption(how)
            opts = [None] + order
            label = {i: f"Slide {m}: {ed['slides'][i]['title']}" for m, i in enumerate(order, 1)}
            sugg = {pic: k for k, pic in d["placement"]}
            cols = st.columns(min(3, len(shown)))
            for c_, j in enumerate(shown):
                path = d["images"][j]
                with cols[c_ % len(cols)]:
                    st.image(path, width="stretch")
                    default = sugg.get(j)
                    pick = st.selectbox(f"Picture {j + 1}", opts, index=opts.index(default) if default in opts else 0,
                                        format_func=lambda k: "Don't use" if k is None else label[k],
                                        key=f"pic_{tid}_{j}")
                    if pick is not None:
                        choice[j] = pick
    taken = {}
    for j, k in choice.items():
        taken.setdefault(k, []).append(j + 1)
    clash = {k: v for k, v in taken.items() if len(v) > 1}
    for k, v in clash.items():
        st.warning(f"{label[k]} has pictures {', '.join(map(str, v))}. A slide holds one picture.")
    if st.button(label_build, type="primary", disabled=bool(clash) or not order, key=f"build_{tid}"):
        slides = [{"index": i, **{f: ed["slides"][i].get(f) for f in
                                  ("type", "section", "title", "bullets", "takeaway", "notes", "left", "right",
                                   "table", "chart", "quote", "author", "levels", "numbered", "layout", "mono")}}
                  for i in order]
        _go(key, {"deck_title": deck_title, "slides": slides,
                  "placement": [[k, j] for j, k in choice.items()],
                  "editable": make_editable, "font_map": font_map}, resume=True, label="Building...")
        st.session_state.pop(store_key, None)
        st.rerun()


def _save_uploads(files):
    """Save uploaded pictures to a temp folder; returns their paths in upload order."""
    if not files:
        return []
    img_dir = Path(tempfile.mkdtemp(prefix="u2p_img_"))  # the u2p_ prefix is what cleanup.py sweeps
    paths = []
    for i, f in enumerate(files):
        p = img_dir / f"{i:03d}_{Path(f.name).name}"
        p.write_bytes(f.getvalue())
        paths.append(str(p))
    return paths


# ---------------- composer ----------------
YOUTUBE_RE = re.compile(r"(?:youtube\.com/(?:watch\?v=|shorts/)|youtu\.be/)", re.I)
# a message that is nothing but one web address: the page is read and its words become the source
BARE_URL_RE = re.compile(r"https?://\S+", re.I)
PPTX_EXTS = (".pptx", ".ppt", ".pptm", ".ppsx", ".pps", ".potx", ".pot", ".odp")
PDF_EXT = (".pdf",)
WORD_EXTS = (".docx", ".docm", ".dotx", ".dotm", ".doc", ".dot", ".rtf", ".odt")
DECK_EXTS = PPTX_EXTS + PDF_EXT + WORD_EXTS
IMG_EXTS = (".png", ".jpg", ".jpeg")


def _task_in_progress():
    """True whenever a conversation is open: staged for review, waiting on an AI plan, being built, or
    showing its finished result (previews, the nothing-lost report, slide by slide comparisons). The
    composer is hidden for all of this, so a second paste can't collide with it and the page stays on the
    one thing being looked at; it only comes back once the user starts a New chat (or deletes the open
    one), which is also what resets "active" to None."""
    if st.session_state.get("active") is not None:
        return True
    return any((st.session_state.get(k) or {}).get("status") in ("running", "paused")
               for k in ("vid", "txt", "ppt", "edit", "batch"))


sent = None
if _task_in_progress():
    st.caption("Click **➕ New chat** (sidebar) to paste or attach something new -- this box comes back "
              "once you do.")
else:
    sent = st.chat_input("Paste a YouTube or web link, paste text, or attach pictures, a PowerPoint, a PDF or "
                         "a Word document...",
                         accept_file="multiple", file_type=list(DECK_EXTS) + list(IMG_EXTS))
if sent:
    text = (sent.text or "").strip()
    files = sent.files or []
    pptx_files = [f for f in files if Path(f.name).suffix.lower() in DECK_EXTS]
    img_files = [f for f in files if Path(f.name).suffix.lower() in IMG_EXTS]

    if len(pptx_files) >= 2:
        bdir = Path(tempfile.mkdtemp(prefix="u2p_batch_"))
        paths = []
        for f in pptx_files:
            p = bdir / Path(f.name).name
            p.write_bytes(f.getvalue())
            paths.append(str(p))
        names_ = ", ".join(Path(p).name for p in paths[:5]) + (f" +{len(paths) - 5} more" if len(paths) > 5 else "")
        st.session_state["pending_multi"] = {"paths": paths,
                                             "input_display": f"{len(paths)} files: {names_}"}
        st.session_state["active"] = "pending_multi"
        st.rerun()
    elif len(pptx_files) == 1:
        f = pptx_files[0]
        src_dir = Path(tempfile.mkdtemp(prefix="u2p_in_"))
        src = src_dir / Path(f.name).name
        src.write_bytes(f.getvalue())
        st.session_state["pending_ppt"] = {"path": str(src), "name": f.name, "input_display": f.name}
        st.session_state["active"] = "pending_ppt"
        st.rerun()
    elif YOUTUBE_RE.search(text):
        st.session_state["pending_vid"] = {"url": text, "images": _save_uploads(img_files), "input_display": text}
        st.session_state["active"] = "pending_vid"
        st.rerun()
    elif BARE_URL_RE.fullmatch(text):
        # A link on its own used to fall through to "pasted text", so the model was handed the address
        # and nothing else and wrote a deck out of thin air. Read the page and use its words instead.
        from url2ppt import tools
        try:
            with st.spinner("Reading that page..."):
                page = tools.page_text(text)
        except Exception as e:
            st.warning(f"That page could not be read: {_friendly(e)} Copy the text you want and paste it "
                       "instead, or attach the file.")
        else:
            st.session_state["pending_txt"] = {"text": page, "images": _save_uploads(img_files),
                                               "input_display": text}
            st.session_state["active"] = "pending_txt"
            st.rerun()
    elif text:
        st.session_state["pending_txt"] = {"text": text, "images": _save_uploads(img_files),
                                           "input_display": text[:200]}
        st.session_state["active"] = "pending_txt"
        st.rerun()
    elif img_files:
        st.warning("Pictures need a YouTube link or some text to go with them, or attach a PowerPoint, PDF or "
                   "Word document on its own.")
    else:
        st.warning("Type or paste something, or attach a file, first.")

# ---------------- thread ----------------
LABELS = {"vid": "Build the deck", "txt": "2. Build the deck", "ppt": "2. Build in my template",
          "edit": "Rebuild the deck"}


def _unique_columns(names):
    """Column names for st.table/pd.DataFrame must be unique; blank or repeated table headers aren't.
    The renamed column has to be checked against the names already taken as well, or a table whose
    headers are "A", "A", "A (2)" turns into "A", "A (2)", "A (2)" and pandas raises on it again."""
    taken, out = set(), []
    for i, name in enumerate(names):
        name = (name or "").strip() or f"Column {i + 1}"
        if name in taken:
            n, base = 2, name
            while f"{base} ({n})" in taken:
                n += 1
            name = f"{base} ({n})"
        taken.add(name)
        out.append(name)
    return out


def _render_result(data, run_key, template_path):
    """The finished-deck panel: version picker, downloads, checks, edit-and-rebuild, preview tabs."""
    st.subheader(data["title"])
    versions = list_versions(data["pptx"])
    view = data
    pick_v = None
    if versions:
        latest = versions[0]["version"]
        pick_v = st.selectbox(
            "Version", versions, key=f"ver_{data['pptx']}_{latest}",
            format_func=lambda v: f"v{v['version']}" + (" (current)" if v["version"] == latest else "")
            + f" · {datetime.datetime.fromtimestamp(v['created']):%d %b %H:%M} · {v['note']} · {v['slides']} slides")
        if pick_v["version"] != latest:
            view = load_result(pick_v["path"])
            st.info(f"You are looking at v{pick_v['version']}. The current deck is v{latest}. "
                    "Restore this version to make it current again (the current one stays saved as well).")
            if st.button(f"↩ Restore v{pick_v['version']}", key=f"restore_{run_key}",
                        help="Makes this older version the current one (it stays saved under its own number too)."):
                st.session_state[run_key]["data"] = restore_version(data["pptx"], pick_v["version"])
                st.rerun()
    pptx = Path(view["pptx"])
    c1, c2 = st.columns([1, 1])
    vtag = f"_v{pick_v['version']}" if versions and view is not data else ""
    c1.download_button("⬇ Download PowerPoint", pptx.read_bytes(), file_name=f"{pptx.stem}{vtag}.pptx",
                       type="primary", key=f"dlpptx_{run_key}_{vtag}",
                       mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
    pdf = pptx.with_suffix(".pdf")
    if pdf.exists() and pdf.stat().st_mtime >= pptx.stat().st_mtime:
        c1.download_button("⬇ Download PDF", pdf.read_bytes(), file_name=f"{pptx.stem}{vtag}.pdf",
                           key=f"dlpdf_{run_key}_{vtag}", mime="application/pdf")
    elif office.renderer_name() and c1.button("📄 Make a PDF", key=f"pdf_{run_key}"):
        with st.spinner(f"Saving as PDF with {office.renderer_name()}..."):
            try:
                office.to_pdf(pptx, pdf)
                st.rerun()
            except Exception as e:
                st.error(f"PDF could not be made: {_friendly(e)}")
    if view is data and c2.button("✏️ Edit slides and rebuild", key=f"editbtn_{run_key}",
                                  help="Reopen every slide to change, reorder or drop, then build the deck again."):
        tpl = data.get("template") if data.get("template") and Path(data["template"]).exists() else template_path
        r = _go("edit", dict(edit_inputs(data), template=tpl), label="Opening the deck for editing...")
        r["input_display"] = f"Edit slides and rebuild: {data['title']}"
        st.session_state["active"] = "edit"
        st.rerun()

    q = view.get("qa")
    if q:
        how = "measured in PowerPoint" if q.get("renderer") == "powerpoint" else "estimated (PowerPoint not found)"
        if q.get("error"):
            st.warning(f"Visual check could not run: {q['error']}")
        elif q["remaining"]:
            st.warning(f"Visual check ({how}): {len(q['fixed'])} fix(es) made, {len(q['remaining'])} problem(s) left. "
                       "Edit those slides and rebuild.")
            for p in q["remaining"]:
                st.markdown(f"- Slide {p['slide']}: {p['problem']}")
        else:
            st.success(f"Visual check passed ({how})" + (f", {len(q['fixed'])} fix(es) made." if q["fixed"] else "."))
        if q.get("fixed"):
            with st.expander("Fixes made automatically"):
                for f in q["fixed"]:
                    st.markdown(f"- Slide {f['slide']}: {f['action']}")

    conv = (view.get("convert") or {}).get("report")
    if conv:
        if conv.get("mode") == "polish":
            n = len(conv.get("polished") or [])
            if conv["score"] >= 100 and not conv["added"]:
                st.success(f"✨ Converted, and the AI laid out {n} slide(s) better. Facts check: all "
                           f"{conv['total']} numbers, key terms and speaker notes of the original are still "
                           "there, and no new numbers were added.")
            else:
                st.warning(f"✨ Converted, and the AI laid out {n} slide(s) better. Facts check: "
                           f"{conv['kept']} of {conv['total']} numbers and key terms kept ({conv['score']}%)"
                           + (f", {len(conv['added'])} new number(s)" if conv["added"] else "")
                           + ". Look at the slides listed below and fix them in Edit slides.")
        elif conv.get("mode") == "rewrite":
            tone_label = conv.get("tone") + (f", translated to {conv['language']}" if conv.get("language") else "")
            if conv["score"] >= 100 and not conv["added"]:
                st.success(f"✨ Rewritten by AI ({tone_label}). Facts check: all {conv['total']} numbers, key "
                           "terms and speaker notes of the original are still there, and no new numbers were added.")
            else:
                st.warning(f"✨ Rewritten by AI ({tone_label}). Facts check: {conv['kept']} of {conv['total']} "
                           f"numbers and key terms kept ({conv['score']}%)"
                           + (f", {len(conv['added'])} new number(s)" if conv["added"] else "")
                           + ". Look at the slides listed below and fix them in Edit slides.")
        elif conv["score"] >= 100 and not conv["added"]:
            st.success(f"Nothing lost: all {conv['total']} text items of the original are in the new deck "
                       f"({conv['as_picture']} of them inside exact pictures of diagrams), and nothing was added.")
        else:
            st.warning(f"Nothing-lost check: {conv['kept']} of {conv['total']} text items kept ({conv['score']}%)"
                       + (f", {len(conv['added'])} added or changed" if conv["added"] else "")
                       + ". If you edited slides in the review, your changes show here too.")
        pc, oc = conv.get("pictures") or {}, conv.get("ocr") or {}
        if pc.get("checked"):
            (st.success if not pc.get("failed") else st.warning)(
                f"Picture check: {pc['passed']} of {pc['checked']} pictures match the original slide"
                + ("." if not pc.get("failed") else f"; {len(pc['failed'])} look different (listed below)."))
        elif pc.get("error"):
            st.info(f"Picture check could not run: {pc['error']}")
        if oc.get("checked"):
            (st.success if not oc.get("not_found") else st.info)(
                f"Text inside exact pictures (read back with Windows OCR): {oc['found']} of {oc['checked']} found"
                + ("." if not oc.get("not_found") else f". {len(oc['not_found'])} could not be read back; they are "
                   "usually fine (small or stylised text), but look at them below."))
        elif oc.get("error"):
            st.info(f"Text-in-pictures check could not run: {oc['error']}")
        if conv["missing"] or conv["added"] or conv.get("hidden_changed") or pc.get("failed") or oc.get("not_found"):
            with st.expander("⚠️ Differences from the original", expanded=bool(conv["missing"] or conv["added"]
                                                                               or pc.get("failed"))):
                for m in conv["missing"]:
                    st.markdown(f"- Original slide {m['slide']}: **missing** “{m['text']}”")
                for a in conv["added"]:
                    st.markdown(f"- New slide {a['slide']}: **not in the original** “{a['text']}”")
                for n_ in conv.get("hidden_changed") or []:
                    st.markdown(f"- Original slide {n_}: hidden/shown setting differs")
                for f_ in pc.get("failed") or []:
                    st.markdown(f"- New slide {f_['slide']} (original slide {f_['source']}): {f_['problem']}")
                for o_ in oc.get("not_found") or []:
                    st.markdown(f"- New slide {o_['slide']}: in the picture, OCR could not read “{o_['text']}”")
        notes_ = (view["convert"].get("source") or {}).get("items") or []
        extra_ = []
        if conv.get("styles"):
            extra_.append(f"{conv['styles_placed']} of {conv['styles']} bold, italic, underlined or coloured words "
                          "put back.")
        if conv.get("fonts_changed"):
            extra_.append(f"{conv['fonts_changed']} lines use the font you chose.")
        if conv.get("footers"):
            extra_.append(f"Footer text shown on {conv['footers_placed']} of {conv['footers']} slides"
                          + ("" if conv["footers_placed"] == conv["footers"] else
                             " (the template has no footer area on the others)") + ".")
        if conv.get("sections"):
            extra_.append(f"{conv['sections']} PowerPoint sections kept.")
        if conv.get("transitions"):
            extra_.append(f"{conv['transitions']} slide transition(s) kept.")
        if conv.get("videos"):
            extra_.append(f"{conv['videos_placed']} of {conv['videos']} video(s)/sound(s) kept playable "
                          "(instead of just their preview picture).")
        if conv.get("cover_picture"):
            extra_.append("The original cover's picture was kept, small, in a corner of the new cover.")
        if conv.get("links"):
            extra_.append(f"{conv['links_placed']} of {conv['links']} links put back on their words.")
        if conv.get("moved"):
            extra_.append(f"{conv['moved']} text items are on a different slide than in the original (reordered).")
        if notes_ or extra_:
            with st.expander(f"What the conversion did ({len(notes_) + len(extra_)} notes)"):
                for it in notes_:
                    st.markdown(f"- {'Slide ' + str(it['slide']) + ': ' if it['slide'] else ''}{it['text']}")
                for e in extra_:
                    st.markdown(f"- {e}")

    names = ["Preview", "Slides", "Pictures", "Source", "Resources"]
    t_prev, t_slides, t_shots, t_tr, t_res = st.tabs(names)
    with t_prev:
        def _by_num(paths):  # slide100 after slide99 (older reports were saved in name order)
            return sorted((p for p in paths if Path(p).exists()),
                          key=lambda p: int(re.sub(r"\D", "", Path(p).stem) or 0))
        previews = _by_num((q or {}).get("previews") or [])
        # aligned with the original slide numbers ("" where a slide has none, e.g. from a Word document);
        # never re-sorted, so a merged deck's files keep their own originals
        originals = [p if p and Path(p).exists() else "" for p in
                     ((view.get("convert") or {}).get("source") or {}).get("originals") or []]
        if previews and any(originals):  # converted deck: original next to the new slide, with what differs
            srcs = [1] + [s.get("source") or 0 for s in view["outline"]["slides"]]
            rep_ = conv or {}
            diff = {}  # new slide number -> list of differences
            first_of = {}
            for i, n_ in enumerate(srcs, 1):
                first_of.setdefault(n_, i)
            for m in rep_.get("missing") or []:
                diff.setdefault(first_of.get(m["slide"], 1), []).append(f"missing: “{m['text']}”")
            for a in rep_.get("added") or []:
                diff.setdefault(a["slide"], []).append(f"not in the original: “{a['text']}”")
            for f_ in (rep_.get("pictures") or {}).get("failed") or []:
                diff.setdefault(f_["slide"], []).append(f_["problem"])
            for o_ in (rep_.get("ocr") or {}).get("not_found") or []:
                diff.setdefault(o_["slide"], []).append(f"OCR could not read “{o_['text']}” in the picture")
            only = st.checkbox(f"Show only slides with differences ({len(diff)})", key=f"onlydiff_{view['pptx']}",
                               disabled=not diff)
            st.caption("Left: the original slide. Right: the same content in your template. Under each pair: what "
                       "the checks found.")
            for i, p in enumerate(previews):
                n_ = srcs[i] if i < len(srcs) else 0
                if only and (i + 1) not in diff:
                    continue
                c1, c2 = st.columns(2)
                if 1 <= n_ <= len(originals) and originals[n_ - 1]:
                    c1.image(originals[n_ - 1], caption=f"Original slide {n_}", width="stretch")
                c2.image(p, caption=f"New slide {i + 1}", width="stretch")
                if (i + 1) in diff:
                    c2.warning("  \n".join(diff[i + 1][:6]))
                elif rep_:
                    c2.caption("✅ All text, numbers and pictures of this part match the original.")
        elif previews:
            cols = st.columns(2)
            for i, p in enumerate(previews):
                cols[i % 2].image(p, caption=f"Slide {i + 1}", width="stretch")
        else:
            st.info("No preview images (they need PowerPoint on this PC).")
    with t_slides:
        for i, s in enumerate(view["outline"]["slides"], 1):
            with st.expander(f"{i}. {s['title']}  ·  {TYPE_NAMES.get(s.get('type', 'bullets'), 'Bullets')}"):
                st.caption(s.get("section", ""))
                lv = s.get("levels") or []
                for j, b in enumerate(s.get("bullets") or []):
                    st.markdown("  " * (2 * (lv[j] if j < len(lv) else 0)) + f"- {b}")
                if s.get("type") == "two_column":
                    c1, c2 = st.columns(2)
                    for c, col in ((c1, s.get("left") or {}), (c2, s.get("right") or {})):
                        c.markdown(f"**{col.get('heading', '')}**")
                        for b in col.get("bullets") or []:
                            c.markdown(f"- {b}")
                if s.get("type") == "table" and s.get("table"):
                    st.table(pd.DataFrame(s["table"]["rows"], columns=_unique_columns(s["table"]["columns"])))
                if s.get("type") == "chart" and s.get("chart"):
                    ch = s["chart"]
                    names = _unique_columns([x["name"] for x in ch["series"]])
                    st.dataframe(pd.DataFrame({n: x["values"] for n, x in zip(names, ch["series"])},
                                              index=ch["categories"]))
                if s.get("type") == "quote":
                    st.markdown(f"> {s.get('quote', '')}  \n— {s.get('author', '')}")
                if s.get("takeaway"):
                    st.markdown(f"**{s['takeaway']}**")
    with t_shots:
        if view["screenshots"]:
            cols = st.columns(3)
            for i, p in enumerate(view["screenshots"]):
                if Path(p).exists():
                    cols[i % 3].image(p)
        else:
            st.info("No pictures in this deck.")
    with t_tr:
        src_text = "\n".join((f"[{int(s['start']) // 60}:{int(s['start']) % 60:02d}] " if view.get("kind") == "video"
                              else f"[Slide {int(s['start'])}] " if view.get("kind") == "ppt" else "")
                             + s["text"] for s in view["transcript"])
        st.download_button("Download source text", src_text, file_name="source.txt", key=f"srctxt_{run_key}")
        st.text_area("Source", src_text, height=400, key=f"srcarea_{run_key}")
    with t_res:
        r = view["resources"]
        if r.get("chapters"):
            st.markdown("**Chapters**")
            for c in r["chapters"]:
                st.markdown(f"- {int(c['start']) // 60}:{int(c['start']) % 60:02d} {c['title']}")
        st.markdown("**Links**")
        for l in r.get("links") or []:
            st.markdown(f"- {l}")


def _ai_extras_toggles(key_prefix):
    """The "Web search" / "Thinking" checkboxes shared by the text and video pending turns.
    Both are best-effort: the provider in use may ignore either one."""
    c1, c2 = st.columns(2)
    search_help = ("Best-effort: lets the AI open links you paste and search the web (Tavily) for more "
                   "facts while planning." if webtools.SEARCH_AVAILABLE else
                   "Best-effort: lets the AI open links you paste while planning (keyword web search is "
                   "off because TAVILY_API_KEY isn't set in .env).")
    web_search = c1.checkbox("🔍 Web search", key=f"{key_prefix}_ws", help=search_help)
    thinking = c2.checkbox("🧠 Thinking", key=f"{key_prefix}_think",
                           help="Best-effort: asks the model to reason more before answering. Slower; "
                                "not every provider supports it.")
    return web_search, thinking


def render_thread():
    active = st.session_state.get("active")
    if not active:
        return

    if active in ("pending_txt", "pending_ppt", "pending_vid", "pending_multi"):
        pend = st.session_state.get(active)
        if not pend:
            st.session_state["active"] = None
            return
        with st.chat_message("user"):
            st.write(pend.get("input_display") or "")
        with st.chat_message("assistant"):
            if active == "pending_txt":
                words = len(pend["text"].split())
                suggested = recommend_slides_text(pend["text"]) if words else 8
                prefill = default_slides or suggested
                st.caption(f"{words} words" + (f", {len(pend['images'])} picture(s) attached" if pend["images"]
                           else "") + f". Suggested slides: {suggested}"
                           + (f" (default set to {default_slides} in Options)" if default_slides else "")
                           + ". This is turned into a deck in your template, like asking an AI chat to write "
                           "slides, but using your layouts.")
                pslides = st.number_input("Number of slides", min_value=3, max_value=200, value=prefill, step=1,
                                          key=f"pslides_{prefill}")
                web_search, thinking = _ai_extras_toggles("txt")
                c1, c2 = st.columns([1, 1])
                if c1.button("Plan slides", type="primary", help="Uses the free LLM chosen in the sidebar to "
                            "turn the text into this many slides; counts as one AI run."):
                    r = _go("txt", {"mode": "text", "title": "", "text": pend["text"], "images": pend["images"],
                                    "auto_place": True, "max_slides": int(pslides), "template": template_path,
                                    "web_search": web_search, "thinking": thinking},
                            label="Planning...")
                    r["input_display"] = pend.get("input_display", "")
                    st.session_state.pop("pending_txt", None)
                    st.session_state["active"] = "txt"
                    st.rerun()
                if c2.button("Cancel", help="Discard this text without planning a deck."):
                    st.session_state.pop("pending_txt", None)
                    st.session_state["active"] = None
                    st.rerun()
            elif active == "pending_vid":
                st.caption("Looks at the video's captions (or transcribes it locally if there are none) and "
                           "writes an outline with the free LLM chosen in the sidebar.")
                web_search, thinking = _ai_extras_toggles("vid")
                c1, c2 = st.columns([1, 1])
                if c1.button("Analyze video", type="primary",
                            help="Downloads the video's info and transcript; the next step lets you choose "
                                 "how many slides before any AI call."):
                    r = _go("vid", {"mode": "video", "url": pend["url"], "screenshots": screenshots,
                                    "template": template_path, "images": pend["images"], "auto_place": True,
                                    "web_search": web_search, "thinking": thinking},
                            label="Looking at the video...")
                    r["input_display"] = pend.get("input_display", pend["url"])
                    st.session_state.pop("pending_vid", None)
                    st.session_state["active"] = "vid"
                    st.rerun()
                if c2.button("Cancel", help="Discard this link without analyzing the video."):
                    st.session_state.pop("pending_vid", None)
                    st.session_state["active"] = None
                    st.rerun()
            elif active == "pending_multi":
                has_pdf_m = any(Path(p).suffix.lower() == ".pdf" for p in pend["paths"])
                st.caption(f"{len(pend['paths'])} files. Combine them into one deck (a section "
                           "divider slide per file, then that file's slides, built once in your template), or "
                           "keep them as separate decks like before.")
                ai_on_m = st.toggle("✨ Rewrite the words with AI in a tone of your choice", key="pm_ai",
                                    help="Off: word for word (no AI). On: the free LLM rewrites the words of "
                                         "every slide in the tone you pick -- whichever button below you use, "
                                         "the combined deck or each file kept separate.")
                rewrite_opts_m = None
                if ai_on_m:
                    c1, c2 = st.columns(2)
                    tone_m = c1.selectbox("Tone", list(TONES), key="pm_tone",
                                          format_func=lambda t: f"{t} – {TONES[t]}")
                    length_m = c2.selectbox("Length", list(LENGTHS), key="pm_len")
                    language_m = st.text_input("Translate to (optional)", key="pm_lang",
                                               placeholder="e.g. Spanish, French, Hindi — leave blank to keep "
                                                           "the original language")
                    note_m = st.text_input("Extra instruction (optional)", key="pm_note",
                                           placeholder="e.g. for new employees, use British English, avoid jargon")
                    rewrite_opts_m = {"tone": tone_m, "length": length_m, "note": note_m, "language": language_m}
                keep_cover_picture_m = st.checkbox("Keep each file's own cover picture", key="pm_cover_pic",
                                                   help="Off (default): the template's own cover design is used "
                                                        "throughout. On: if a file's original cover has a single "
                                                        "picture or logo, keep it small, in a corner of that "
                                                        "file's own section-divider slide.")
                ocr_scanned_m = False
                if has_pdf_m:
                    if ai_on_m:
                        ocr_scanned_m = True
                        st.caption("🔎 AI is on, so a scanned page (no text layer) is read with OCR "
                                  "automatically too, instead of being left a picture with no text.")
                    else:
                        ocr_scanned_m = st.checkbox("Read scanned PDF pages with OCR", key="pm_ocr",
                                                    help="Off (default): a PDF page with no text layer (a "
                                                         "scanned page) is kept as a picture with no text. On: "
                                                         "its text is read with OCR and checked after the "
                                                         "build, same as any other exact picture -- check it "
                                                         "against the original, since OCR can misread.")
                c1, c2, c3 = st.columns([1, 1, 1])
                if c1.button("Combine into one deck", type="primary",
                            help="One deck, reviewed and built like any other converted deck."):
                    r = _go("ppt", {"mode": "ppt", "files": pend["paths"], "template": template_path,
                                    "rewrite": rewrite_opts_m, "keep_cover_picture": keep_cover_picture_m,
                                    "ocr_scanned": ocr_scanned_m},
                            label=f"Reading {len(pend['paths'])} files...")
                    r["input_display"] = pend.get("input_display", "")
                    st.session_state.pop("pending_multi", None)
                    st.session_state["active"] = "ppt"
                    st.rerun()
                if c2.button("Keep as separate decks",
                            help="Converts each file on its own, like before: one deck per file."):
                    paths = pend["paths"]
                    graph_, tpl_ = _graph(), template_path

                    def _batch(say, paths=paths, ocr_scanned_m=ocr_scanned_m, rewrite_opts_m=rewrite_opts_m):
                        rows = []
                        for i, p in enumerate(paths, 1):
                            name = Path(p).name
                            say(f"Deck {i} of {len(paths)}: {name}")
                            tid = str(uuid.uuid4())
                            try:
                                status, r = step(graph_, tid, {"mode": "ppt", "file": p, "template": tpl_,
                                                               "rewrite": rewrite_opts_m, "ocr_scanned": ocr_scanned_m},
                                                 progress=lambda m, i=i, name=name: say(
                                                     f"Deck {i} of {len(paths)}: {name} – {m}"))
                                if status == "paused":   # accept the plan as it is and finish the deck
                                    status, r = step(graph_, tid, {}, progress=lambda m, i=i, name=name: say(
                                        f"Deck {i} of {len(paths)}: {name} – {m}"), resume=True)
                                if status != "done":
                                    raise RuntimeError(f"the conversion stopped at {status!r}")
                                rep = (r.get("convert") or {}).get("report") or {}
                                rows.append({"File": name, "Result": "OK", "Slides": r["slides"],
                                             "Check": f"{rep.get('kept')}/{rep.get('total')} "
                                                      f"({rep.get('score')}%)",
                                             "Pictures": f"{(rep.get('pictures') or {}).get('passed', '-')}/"
                                                         f"{(rep.get('pictures') or {}).get('checked', '-')}",
                                             "Deck": r["pptx"]})
                            except Cancelled:
                                raise
                            except Exception as e:
                                rows.append({"File": name, "Result": "Failed: " + _friendly(e)[:200],
                                             "Slides": 0, "Check": "", "Pictures": "", "Deck": ""})
                        return "done", rows

                    r = _start_job("batch", _batch, f"Converting {len(paths)} files...")
                    r["input_display"] = pend.get("input_display", "")
                    st.session_state.pop("pending_multi", None)
                    st.session_state["active"] = "batch"
                    st.rerun()
                if c3.button("Cancel", help="Discard these files."):
                    st.session_state.pop("pending_multi", None)
                    st.session_state["active"] = None
                    st.rerun()
            else:
                is_pdf = Path(pend["path"]).suffix.lower() == ".pdf"
                is_word = Path(pend["path"]).suffix.lower() in WORD_EXTS
                kind_name = "PDF" if is_pdf else "Word document" if is_word else "PowerPoint"
                if is_word:
                    st.caption(f"Read **{pend['name']}**. By default it is word for word: no AI, nothing "
                               "reworded, nothing cut. Its headings make the slides (the top level becomes "
                               "sections), and lists, tables (merged cells kept), charts (rebuilt from their "
                               "data), pictures, links, bold/italic/colour, code, footnotes and comments are "
                               "kept. Tracked changes are read as accepted; hidden text, the table of contents "
                               "and page headers/footers are left out -- each listed in the report.")
                elif is_pdf:
                    st.caption(f"Read **{pend['name']}**. By default it is word for word: no AI, nothing "
                               "reworded, nothing cut. Tables (with a clean grid), text and links are kept; "
                               "figures, diagrams, charts and anything that can't be read confidently are "
                               "copied as an exact picture, with their text checked separately. A scanned "
                               "page with no text layer is kept as a picture by default (turn on OCR below "
                               "to read its text instead).")
                else:
                    st.caption(f"Read **{pend['name']}**. By default it is word for word: no AI, nothing reworded, "
                               "nothing cut. Tables, charts, pictures, links, speaker notes and hidden slides are "
                               "kept; diagrams, code and SmartArt are copied as an exact picture (or made editable, "
                               "your choice).")
                ai_on = st.toggle("✨ Rewrite the words with AI in a tone of your choice", key="p_ai",
                                  help="Off: word for word (no AI). On: the free LLM rewrites the words of every "
                                       "slide in the tone you pick; tables, chart numbers, code and pictures "
                                       "stay exactly as they are.")
                rewrite_opts = None
                if ai_on:
                    c1, c2 = st.columns(2)
                    tone = c1.selectbox("Tone", list(TONES), key="p_tone", format_func=lambda t: f"{t} – {TONES[t]}")
                    length = c2.selectbox("Length", list(LENGTHS), key="p_len")
                    language = st.text_input("Translate to (optional)", key="p_lang",
                                             placeholder="e.g. Spanish, French, Hindi — leave blank to keep "
                                                         "the original language",
                                             help="Numbers, names, acronyms, code words and links stay exactly "
                                                  "as they are; only the wording is translated.")
                    note = st.text_input("Extra instruction (optional)", key="p_note",
                                         placeholder="e.g. for new employees, use British English, avoid jargon")
                    st.caption(f"Uses the free LLM chosen in the sidebar ({os.getenv('LLM_PROVIDER', 'gemini')}); "
                               "counts as one AI run. Every number and key term is checked after the build.")
                    rewrite_opts = {"tone": tone, "length": length, "note": note, "language": language}
                keep_cover_picture = st.checkbox("Keep the original cover's picture", key="p_cover_pic",
                                                 help="Off (default): the template's own cover design is used. "
                                                      "On: if the original cover has a single picture or logo, "
                                                      "keep it small, in a corner of the new cover.")
                ocr_scanned = False
                if is_pdf:
                    if ai_on:
                        ocr_scanned = True
                        st.caption("🔎 AI is on, so a scanned page (no text layer) is read with OCR "
                                  "automatically too, instead of being left a picture with no text.")
                    else:
                        ocr_scanned = st.checkbox("Read scanned PDF pages with OCR", key="p_ocr",
                                                  help="Off (default): a page with no text layer (a scanned "
                                                       "page) is kept as a picture with no text. On: its text "
                                                       "is read with OCR and checked after the build, same as "
                                                       "any other exact picture -- check it against the "
                                                       "original, since OCR can misread.")
                c1, c2 = st.columns([1, 1])
                if c1.button(f"Read the {kind_name}", type="primary",
                            help="Rebuilds every slide (page, or section of a document) of this file inside your "
                                 "template (sidebar)."):
                    r = _go("ppt", {"mode": "ppt", "file": pend["path"], "template": template_path,
                                    "rewrite": rewrite_opts, "keep_cover_picture": keep_cover_picture,
                                    "ocr_scanned": ocr_scanned},
                            label=f"Reading the {kind_name}..." + (
                                f" and translating it to {rewrite_opts['language'].strip()}"
                                if rewrite_opts and rewrite_opts.get("language", "").strip()
                                else " and rewriting it with AI" if rewrite_opts else ""))
                    r["input_display"] = pend.get("input_display", pend["name"])
                    st.session_state.pop("pending_ppt", None)
                    st.session_state["active"] = "ppt"
                    st.rerun()
                if c2.button("Cancel", help="Discard this file without converting it."):
                    st.session_state.pop("pending_ppt", None)
                    st.session_state["active"] = None
                    st.rerun()
        return

    run = st.session_state.get(active)
    if not run:
        return

    with st.chat_message("user"):
        st.write(run.get("input_display") or "")

    if active == "batch":
        with st.chat_message("assistant"):
            job_panel("batch")
            if run.get("status") == "done" and run.get("data"):
                rows = run["data"]
                st.dataframe(pd.DataFrame(rows).drop(columns=["Deck"]), hide_index=True, width="stretch")
                ok = [row["Deck"] for row in rows if row["Deck"] and Path(row["Deck"]).exists()]
                if ok:
                    buf = io.BytesIO()
                    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
                        for p in ok:
                            z.write(p, Path(p).name)
                    st.download_button(f"⬇ Download {len(ok)} decks (zip)", buf.getvalue(),
                                       file_name="converted_decks.zip", mime="application/zip")
        return

    if run.get("status") in ("running", "failed", "stopped"):
        with st.chat_message("assistant"):
            job_panel(active)

    data = run.get("data") or {}
    if active == "vid" and run.get("status") == "paused" and data.get("step") == "confirm_slides":
        with st.chat_message("assistant"):
            d = data
            st.subheader(d["title"])
            c1, c2, c3, c4 = st.columns(4)
            c1.metric("Length", _fmt(d["duration"]))
            c2.metric("Chapters", d["chapters"])
            c3.metric("Transcript words", d["words"] if d["words"] else "none (will use Whisper)")
            c4.metric("Suggested slides", d["suggested"])
            st.caption("The suggestion is one slide per chapter, or about one per 4 minutes when there are no "
                       "chapters." + (f" A default of {default_slides} is set in Options, used below instead."
                       if default_slides else "") + " Change it if you want more or fewer. You can edit every "
                       "slide after the deck is built.")
            slides = st.number_input("Number of slides", min_value=3, max_value=200,
                                     value=int(default_slides or d["suggested"]), step=1)
            if st.button("OK, generate the deck", type="primary",
                        help="Writes this many slides with the free LLM chosen in the sidebar; counts as one AI run."):
                _go("vid", int(slides), resume=True, label="Writing the slides...")
                st.rerun()

    if active in ("vid", "txt", "ppt", "edit") and run.get("status") == "paused" and data.get("step") == "approve":
        with st.chat_message("assistant"):
            review_screen(active, LABELS[active], panel=False)

    if run.get("status") == "done" and run.get("data"):
        with st.chat_message("assistant"):
            _render_result(run["data"], active, template_path)


render_thread()


# ---------------- sidebar: chat list ----------------
STATUS_ICON = {"running": "⏳", "paused": "⏸", "done": "✅", "failed": "⛔", "stopped": "⛔"}
KIND_LABEL = {"vid": "Video", "txt": "Text", "ppt": "Deck", "edit": "Edit",
              "batch": "Batch convert", "done": "Deck"}

with st.sidebar:
    st.divider()
    if st.button("➕ New chat", type="primary", width="stretch",
                help="Start a fresh conversation. Your other chats stay in the list below."):
        for k in list(st.session_state):
            if k in ("vid", "txt", "ppt", "edit", "batch", "res", "active", "confirm_del",
                     "pending_txt", "pending_ppt", "pending_vid", "pending_multi") or k.startswith("ed_"):
                st.session_state.pop(k, None)
        st.rerun()
    sessions = _sessions()
    if sessions:
        today = datetime.date.today()
        groups = {"Today": [], "Earlier": []}
        for s in sessions:
            when = datetime.datetime.fromtimestamp(s["ts"])
            groups["Today" if when.date() == today else "Earlier"].append((s, when))
        for label, items in groups.items():
            if not items:
                continue
            st.caption(label)
            for s, when in items:
                icon = STATUS_ICON.get(s["status"], "•")
                stamp = when.strftime("%H:%M") if label == "Today" else when.strftime("%d %b")
                text = f"{icon} {(s['title'] or 'Untitled')[:28]} · {KIND_LABEL.get(s['kind'], s['kind'])} · {stamp}"
                active = st.session_state.get("active") == s["key"]
                status_words = {"running": "still working", "paused": "waiting for your review",
                                "done": "finished", "failed": "failed", "stopped": "stopped"}
                if st.session_state.get("confirm_del") == s["key"]:
                    st.caption(f"Delete “{s['title'] or 'Untitled'}”? This can’t be undone.")
                    dy, dn = st.columns([1, 1])
                    if dy.button("Delete", key=f"delyes_{s['key']}", type="primary", width="stretch"):
                        _delete_session(s)
                        st.session_state.pop("confirm_del", None)
                        st.rerun()
                    if dn.button("Cancel", key=f"delno_{s['key']}", width="stretch"):
                        st.session_state.pop("confirm_del", None)
                        st.rerun()
                    continue
                bc, dc = st.columns([6, 1])
                if bc.button(text, key=f"sess_{s['key']}", width="stretch",
                            type="primary" if active else "secondary",
                            help=f"{status_words.get(s['status'], s['status'])} · open this conversation"):
                    if s["key"].startswith("disk-paused:"):
                        st.session_state[s["kind"]] = {"tid": s["tid"], "status": "paused", "data": s["payload"]}
                        st.session_state["active"] = s["kind"]
                    elif s["key"].startswith("disk-done:"):
                        st.session_state[s["key"]] = {"tid": s["key"], "status": "done",
                                                      "data": load_result(s["path"])}
                        st.session_state["active"] = s["key"]
                    else:
                        st.session_state["active"] = s["key"]
                    st.rerun()
                if dc.button("", icon=":material/delete:", key=f"del_{s['key']}",
                            help="Delete this from your history"):
                    st.session_state["confirm_del"] = s["key"]
                    st.rerun()
    st.divider()
    with st.expander("📈 Conversion log"):
        st.caption("Every PowerPoint conversion: when, which file, how many slides, the check results and how "
                   "long it took. Failed conversions are listed with their error.")
        logs = usage.conversions()
        if not logs:
            st.info("No conversions yet.")
        else:
            df = pd.DataFrame(logs)
            ok_ = df[df["status"] != "failed"]
            c1, c2 = st.columns(2)
            c1.metric("Conversions", len(df))
            c2.metric("Failed", int((df["status"] == "failed").sum()))
            c1.metric("Avg. check score",
                      f"{ok_['score'].dropna().mean():.1f}%" if ok_["score"].notna().any() else "-")
            c2.metric("Avg. time", f"{ok_['seconds'].mean():.0f} s" if len(ok_) else "-")
            df["When"] = pd.to_datetime(df["ts"], unit="s").dt.tz_localize("UTC").dt.tz_convert(
                datetime.datetime.now().astimezone().tzinfo).dt.strftime("%d %b %H:%M")
            show = df.rename(columns={"file": "File", "template": "Template", "slides_in": "Slides in",
                                      "slides_out": "Slides out", "score": "Score %", "missing": "Missing",
                                      "added": "Added", "pictures_failed": "Picture problems",
                                      "ocr_not_found": "Not read back (OCR)", "seconds": "Seconds",
                                      "status": "Status", "mode": "Mode", "error": "Error"})
            st.dataframe(show[["When", "Status", "Mode", "File", "Template", "Slides in", "Slides out", "Score %",
                               "Missing", "Added", "Picture problems", "Not read back (OCR)", "Seconds", "Error"]],
                         hide_index=True, width="stretch")
            st.download_button("Download the log (CSV)", show.to_csv(index=False), file_name="conversion_log.csv")
