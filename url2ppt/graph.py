"""LangGraph workflow for url2ppt.

    START -> route -> video: analyze -> confirm_slides (pause) -> plan_video -+
                   -> text:  plan_text -----------------------------------------+
                   -> edit:  (outline of a finished deck) ----------------------+
                   -> ppt:   convert (word for word) -> polish (AI picks a better slide type; AI_POLISH=0 skips
                             it) -> [rewrite: AI in a chosen tone] -> approve (pause)
                             -> build_text -> qa (visual check, picture check, OCR check)
                   -> edit of a converted deck: approve (pause) -> build_text -> qa
                                                                                v
                      check <-> repair (at most MAX_REPAIR_ATTEMPTS times)
                        |
                        +-> video: build_video -----------------------------------------+
                        +-> video with your pictures: place_pictures -> approve -> build_video
                        +-> text:  place_pictures -> approve (pause) -> build_text ------+-> qa -> END
                        +-> edit:  approve (pause) -> build_text ------------------------+

qa = visual check of the saved deck (PowerPoint measures every text box), automatic fixes, previews,
     then the deck is kept as the next numbered version (output/versions/<name>/vNNN).
A new run is refused when the run limits in .env are reached (usage.py); every AI call is logged.

The steps call the ordinary functions in pipeline.py / outline.py / pptgen.py; this file only
decides the order, the pauses for the user and the check-and-repair loop.
Each run has a thread_id; its state is kept by the checkpointer between pauses. The checkpointer is a
SQLite file (output/runs.sqlite), so a run waiting for review survives an app restart.
"""
import os, sqlite3, time
from pathlib import Path
from typing import Optional, TypedDict

from langgraph.checkpoint.memory import InMemorySaver
from langgraph.graph import END, START, StateGraph
from langgraph.types import Command, interrupt

from . import outline as ol
from . import pipeline as pl
from . import brand, moderation, polish, usage

MAX_REPAIRS = int(os.getenv("MAX_REPAIR_ATTEMPTS", "2"))


class State(TypedDict, total=False):
    # inputs
    mode: str               # "video", "text", "ppt" (convert a PowerPoint) or "edit" (reopen a finished deck)
    kind: str               # edit mode: "text", "video" or "ppt" (what the deck was made from)
    file: str               # ppt mode: the uploaded PowerPoint
    files: list             # ppt mode: 2+ uploaded PowerPoints, combined into one deck
    keep_cover_picture: bool  # ppt mode: keep the original cover's picture, small, in a corner
    ocr_scanned: bool       # ppt mode: read a scanned PDF page's text with OCR instead of leaving it a picture
    ppt: dict               # ppt: what the nothing-lost check needs (convert.plan()["ppt"])
    rewrite: dict           # ppt: {"tone", "length", "note"} to let the AI rewrite the words (None = exact)
    font_map: dict          # ppt: {original font: font to use} chosen in the review ("" = template font)
    started: float          # when the run started (conversion log)
    resources: dict         # edit mode: chapters and links of the original deck
    url: str
    title: str
    text: str
    images: list            # picture file paths (text mode)
    auto_place: bool        # suggest picture slots with llava
    screenshots: bool       # video mode
    web_search: bool        # let the AI fetch linked pages / search the web while planning (best-effort)
    thinking: bool          # ask the AI to reason more before answering (best-effort)
    template: str
    out_dir: str
    max_slides: int
    # produced along the way
    prepared: dict          # video: result of pipeline.analyze()
    transcript: list
    video: Optional[str]
    outline: dict
    ai_extras: dict          # {"tools_used": bool, "fell_back": bool} -- web_search/thinking, actually used or not
    outline_eval: dict       # text/video: {"score": 1-5, "notes": str} from the AI quality check (None = not run)
    issues: list            # problems found by check
    repairs: int            # repair attempts used
    placement: list         # [[slide_index, picture_index], ...]
    how: str                # "matched" | "order" | "none"
    result: dict            # final deck info


def _say(config):
    return ((config or {}).get("configurable") or {}).get("progress") or (lambda m: None)


# ---------- nodes ----------
def analyze(state, config):
    return {"prepared": pl.analyze(state["url"], _say(config))}


def confirm_slides(state):
    """Pause: the user confirms or changes the suggested slide count."""
    p = state["prepared"]
    n = interrupt({"step": "confirm_slides", "title": p["title"], "duration": p["duration"],
                   "chapters": p["chapters"], "words": p["words"], "suggested": p["suggested"]})
    return {"max_slides": int(n)}


def plan_video(state, config):
    r = pl.plan_video(state["prepared"], state["max_slides"], progress=_say(config),
                      web_search=state.get("web_search", False), thinking=state.get("thinking", False))
    _say(config)("Checking the outline's quality with the AI...")
    ev = ol.judge_outline(r["outline"], pl.source_text({"kind": "video", "transcript": r["transcript"]}))
    return {"transcript": r["transcript"], "outline": r["outline"], "video": r["video"], "repairs": 0,
            "title": state["prepared"]["title"], "kind": "video", "ai_extras": r["ai_extras"], "outline_eval": ev}


def plan_text(state, config):
    if not (state.get("text") or "").strip():
        raise RuntimeError("Paste some text first.")
    flagged = moderation.check(state["text"])
    if flagged:
        raise RuntimeError(flagged)
    _say(config)(f"Writing a {state['max_slides']}-slide outline with the free LLM...")
    o, ai_extras = ol.build_outline_from_text(state.get("title", ""), state["text"], state["max_slides"],
                                              web_search=state.get("web_search", False),
                                              thinking=state.get("thinking", False), progress=_say(config))
    _say(config)("Checking the outline's quality with the AI...")
    ev = ol.judge_outline(o, state["text"])
    return {"outline": o, "title": (state.get("title") or "").strip() or o.get("title") or "Presentation",
            "repairs": 0, "ai_extras": ai_extras, "outline_eval": ev}


def convert_ppt(state, config):
    files = state.get("files")
    if files:
        if any(not os.path.exists(f) for f in files):
            raise RuntimeError("Upload the files first.")
        r = pl.plan_ppt_multi(files, state.get("template"), _say(config),
                             keep_cover_picture=state.get("keep_cover_picture", False),
                             ocr_scanned=state.get("ocr_scanned", False))
    else:
        if not state.get("file") or not os.path.exists(state["file"]):
            raise RuntimeError("Upload a file first.")
        r = pl.plan_ppt(state["file"], state.get("template"), _say(config),
                        keep_cover_picture=state.get("keep_cover_picture", False),
                        ocr_scanned=state.get("ocr_scanned", False))
    return {"outline": r["outline"], "images": r["images"], "placement": [[k, v] for k, v in r["placement"].items()],
            "how": "kept", "title": r["title"], "kind": "ppt", "ppt": r["ppt"], "transcript": r["transcript"],
            "text": pl.source_text({"kind": "ppt", "transcript": r["transcript"]}), "issues": [],
            "started": state.get("started") or time.time()}


def polish_ppt(state, config):
    """AI polish of the converted deck: a better slide type where one fits (polish.py).
    Always runs unless AI_POLISH=0; a failure keeps the exact conversion."""
    from . import polish
    o, notes, changed = polish.polish_outline(state["outline"], state["title"],
                                              (state.get("ppt") or {}).get("units") or [], _say(config))
    items = list(state["ppt"]["items"])
    if changed:
        items.append({"slide": 0, "text": f"The AI chose a better layout for {len(changed)} of "
                                          f"{len(o['slides'])} slides; every number and key term is checked "
                                          "again after the build."})
    items += [{"slide": 0, "text": n} for n in notes]
    ppt = dict(state["ppt"], polish={"changed": changed, "notes": notes}, items=items)
    _say(config)(f"The AI improved the layout of {len(changed)} slides." if changed
                 else "The slides were kept exactly as converted.")
    return {"outline": o, "ppt": ppt}


def rewrite_ppt(state, config):
    """AI rewrite of the converted deck in the chosen tone (rewrite.py)."""
    from . import rewrite
    rw = state["rewrite"]
    o, notes = rewrite.rewrite_outline(state["outline"], state["title"], rw.get("tone") or "Professional",
                                       rw.get("length") or "Same length", rw.get("note") or "", _say(config),
                                       language=rw.get("language") or "")
    ppt = dict(state["ppt"], rewrite=rw,
               items=state["ppt"]["items"] + [{"slide": 0, "text": f"Rewritten by the AI in a {rw.get('tone')} tone "
                                                                  f"({(rw.get('length') or 'same length').lower()})."}]
               + [{"slide": 0, "text": n} for n in notes])
    return {"outline": o, "ppt": ppt}


def check(state, config):
    o = brand.apply_replacements(state["outline"])  # "old => new" words from the brand rules
    issues = ol.check_outline(o)
    _say(config)(f"Checked the slides: {len(issues)} need fixing." if issues else "Checked the slides: all fit.")
    return {"issues": issues, "outline": o}


def repair(state, config):
    say, n = _say(config), state.get("repairs", 0) + 1
    say(f"Fixing {len(state['issues'])} slide(s), attempt {n} of {MAX_REPAIRS}...")
    try:
        o = ol.repair_outline(state["outline"], state["issues"])
    except Exception as e:  # keep going with the current slides rather than failing the run
        say(f"Repair failed ({e}); keeping the slides as they are.")
        o = state["outline"]
    return {"outline": o, "repairs": n}


def place_pictures(state, config):
    placement, how = pl.suggest_placement(state["outline"], state.get("images") or [],
                                          state.get("auto_place", True), _say(config))
    return {"placement": [[k, v] for k, v in placement.items()], "how": how}


def approve(state):
    """Pause: the user reviews the outline, edits slides (type, heading, title, bullets, takeaway, notes),
    regenerates single slides, reorders or drops slides, and chooses a slide for each picture.
    Resume with {"deck_title": str,
                 "slides": [{"index": original_index, ...edited fields}, ...] in the new order,
                 "placement": [[original_slide_index, picture_index], ...]}.
    Missing keys keep the plan as it is."""
    ans = interrupt({"step": "approve", "title": state["title"], "outline": state["outline"],
                     "images": state.get("images") or [], "placement": state.get("placement") or [],
                     "how": state.get("how", "none"), "issues": state.get("issues") or [],
                     "kind": state.get("kind") or state.get("mode"),
                     "source": state.get("text") or pl.source_text({"kind": "video",
                                                                    "transcript": state.get("transcript") or []}),
                     "transcript": state.get("transcript") if state.get("mode") in ("edit", "video") else None,
                     "exact": state.get("kind") == "ppt" and not (state.get("ppt") or {}).get("rewrite")
                              and not ((state.get("ppt") or {}).get("polish") or {}).get("changed"),
                     "polish": (state.get("ppt") or {}).get("polish"),
                     "rewrite": (state.get("ppt") or {}).get("rewrite"),
                     "editable": _editable_info(state), "fonts": (state.get("ppt") or {}).get("fonts") or {},
                     "items": (state.get("ppt") or {}).get("items") or [],
                     "hidden_images": [v["image"] for v in ((state.get("ppt") or {}).get("editable") or {}).values()
                                       if v.get("image") is not None],
                     "layouts": _layouts(state.get("template")) if state.get("kind") == "ppt" else [],
                     "ai_extras": state.get("ai_extras"), "outline_eval": state.get("outline_eval"),
                     "web_search": state.get("web_search", False), "thinking": state.get("thinking", False)})
    ans = ans or {}
    o, placement = pl.apply_edits(state["outline"], ans.get("slides"),
                                  ans.get("placement", state.get("placement") or []))
    out = {"outline": o, "placement": placement, "title": (ans.get("deck_title") or state["title"]).strip()}
    if state.get("kind") == "ppt":
        from . import convert
        if ans.get("editable"):
            o, placement, ppt = convert.make_editable(o, placement, state.get("images") or [], state["ppt"],
                                                      ans["editable"])
            out.update(outline=o, placement=placement, ppt=ppt)
        out["font_map"] = {k: v for k, v in (ans.get("font_map") or {}).items() if v}
    return out


def _editable_info(state):
    """{original slide number: first lines of its editable version} for slides kept as exact pictures."""
    ppt = state.get("ppt") or {}
    pictured = {str(u["n"]) for u in ppt.get("units") or [] if u.get("picture")}
    return {k: v["texts"][:8] for k, v in (ppt.get("editable") or {}).items() if k in pictured}


def _layouts(template):
    try:
        from .pptgen import layout_names
        return layout_names(template if template and os.path.exists(template) else None)
    except Exception:
        return []


def build_text(state, config):
    plan = {"title": state["title"], "text": state.get("text") or "", "outline": state["outline"],
            "images": state.get("images") or []}
    keep = state.get("mode") == "edit" or state.get("kind") == "ppt"
    r = pl.build_text(plan, {k: v for k, v in state.get("placement") or []},
                      template=state.get("template"), out_dir=state.get("out_dir", "output"), progress=_say(config),
                      kind=state.get("kind", "text") if keep else "text",
                      transcript=state.get("transcript") if keep else None,
                      resources=state.get("resources") if keep else None, ppt=state.get("ppt"),
                      font_map=state.get("font_map"))
    return {"result": r}


def qa_check(state, config):
    """Visual check of the saved deck with automatic fixes and previews (never fails the run)."""
    try:
        r = pl.check_deck(state["result"], _say(config))
    except Exception as e:
        _say(config)(f"Visual check skipped: {e}")
        r = dict(state["result"], qa={"renderer": "none", "error": str(e), "remaining": [], "fixed": [],
                                      "previews": [], "found": 0})
    note = "Rebuilt after edits" if state.get("mode") == "edit" else \
        "Converted from PowerPoint" if state.get("mode") == "ppt" else "New build"
    if state.get("mode") == "ppt" and (state.get("ppt") or {}).get("rewrite"):
        note = f"Converted and rewritten by AI ({state['ppt']['rewrite'].get('tone')})"
    elif state.get("mode") == "ppt" and ((state.get("ppt") or {}).get("polish") or {}).get("changed"):
        note = f"Converted, AI laid out {len(state['ppt']['polish']['changed'])} slides better"
    if state.get("outline_eval"):   # carry the AI's rating of the outline into the finished deck, so the
        r["outline_eval"] = state["outline_eval"]   # result panel, the API and the CLI can show it too
    r = pl.save_version(r, note)
    _say(config)(f"Saved as version {r['version']}.")
    if state.get("kind") == "ppt":
        _log_ok(state, r)
    try:  # a run can last hours, so sweeping only at startup lets temp folders pile up (at most hourly)
        from . import cleanup
        cleanup.maybe_run()
    except Exception:
        pass
    return {"result": r}


def _log_ok(state, r):
    try:
        rep = (r.get("convert") or {}).get("report") or {}
        ppt = state.get("ppt") or {}
        usage.log_conversion(
            r.get("pptx", ""), file=ppt.get("file", ""), template=os.path.basename(state.get("template") or ""),
            slides_in=len(ppt.get("units") or []), slides_out=r.get("slides", 0), score=rep.get("score"),
            missing=len(rep.get("missing") or []), added=len(rep.get("added") or []),
            pictures_failed=len((rep.get("pictures") or {}).get("failed") or []),
            ocr_not_found=len((rep.get("ocr") or {}).get("not_found") or []),
            seconds=round(time.time() - (state.get("started") or time.time()), 1),
            status="ok" if state.get("mode") == "ppt" else "rebuilt",
            mode="rewrite" if ppt.get("rewrite") else
                 "polish" if (ppt.get("polish") or {}).get("changed") else "exact",
            output=r.get("pptx", ""))
    except Exception:
        pass


def build_video(state, config):
    r = pl.build_video(state["prepared"], state["transcript"], state["outline"], template=state.get("template"),
                       out_dir=state.get("out_dir", "output"), screenshots=state.get("screenshots", True),
                       video=state.get("video"), progress=_say(config), title=state.get("title"),
                       images=state.get("images") or [], placement={k: v for k, v in state.get("placement") or []})
    return {"result": r}


# ---------- edges ----------
def after_convert(state):
    from . import polish
    if polish.enabled():
        return "polish"
    return "rewrite" if state.get("rewrite") else "approve"


def after_polish(state):
    return "rewrite" if state.get("rewrite") else "approve"


def route(state):
    if state.get("mode") == "edit" and state.get("kind") == "ppt":
        return "approve"  # a converted deck is never sent to the AI check/repair
    return {"video": "analyze", "edit": "check", "ppt": "convert"}.get(state.get("mode"), "plan_text")


def after_check(state):
    if state.get("issues") and state.get("repairs", 0) < MAX_REPAIRS:
        return "repair"
    if state.get("mode") == "video":  # your own pictures: choose their slides first
        return "place_pictures" if state.get("images") else "build_video"
    return "approve" if state.get("mode") == "edit" else "place_pictures"


def after_approve(state):
    return "build_video" if state.get("mode") == "video" else "build_text"


def make_graph(checkpointer=None):
    g = StateGraph(State)
    for name, fn in [("analyze", analyze), ("confirm_slides", confirm_slides), ("plan_video", plan_video),
                     ("plan_text", plan_text), ("check", check), ("repair", repair),
                     ("place_pictures", place_pictures), ("approve", approve),
                     ("build_text", build_text), ("build_video", build_video), ("qa", qa_check),
                     ("convert", convert_ppt), ("polish", polish_ppt), ("rewrite", rewrite_ppt)]:
        g.add_node(name, fn)
    g.add_conditional_edges(START, route, ["analyze", "plan_text", "check", "convert", "approve"])
    g.add_conditional_edges("convert", after_convert, ["polish", "rewrite", "approve"])
    g.add_conditional_edges("polish", after_polish, ["rewrite", "approve"])
    g.add_edge("rewrite", "approve")
    g.add_edge("analyze", "confirm_slides")
    g.add_edge("confirm_slides", "plan_video")
    g.add_edge("plan_video", "check")
    g.add_edge("plan_text", "check")
    g.add_conditional_edges("check", after_check, ["repair", "build_video", "place_pictures", "approve"])
    g.add_edge("repair", "check")
    g.add_edge("place_pictures", "approve")
    g.add_conditional_edges("approve", after_approve, ["build_text", "build_video"])
    g.add_edge("build_text", "qa")
    g.add_edge("build_video", "qa")
    g.add_edge("qa", END)
    return g.compile(checkpointer=checkpointer or saved_runs())


RUNS_DB = Path(os.getenv("RUNS_DB", "output/runs.sqlite"))


def saved_runs():
    """Checkpointer that keeps paused runs on disk (InMemorySaver when the SQLite saver is missing)."""
    try:
        from langgraph.checkpoint.sqlite import SqliteSaver
    except ImportError:
        # Not a silent downgrade: without it a paused run is lost the moment the app restarts, and the
        # package comes in through nothing else, so a half-finished install must say so.
        import warnings
        warnings.warn("langgraph-checkpoint-sqlite is not installed, so a run waiting for review will be "
                      "lost when the app restarts. Fix it with: pip install -r requirements.txt",
                      RuntimeWarning, stacklevel=2)
        return InMemorySaver()
    RUNS_DB.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(str(RUNS_DB), check_same_thread=False, timeout=30)
    saver = SqliteSaver(conn)
    saver.setup()
    return saver


def paused_runs(graph, limit=20):
    """Runs waiting for the user's review: [{"thread_id", "title", "mode", "ts", "payload"}], newest first."""
    saver = graph.checkpointer
    seen, out = set(), []
    try:
        items = list(saver.list(None, limit=400))
    except Exception:
        return []
    for cp in items:
        tid = cp.config["configurable"]["thread_id"]
        if tid in seen:
            continue
        seen.add(tid)
        try:
            snap = graph.get_state({"configurable": {"thread_id": tid}})
        except Exception:
            continue
        intr = [i for t in snap.tasks for i in (t.interrupts or [])]
        if not intr or (intr[0].value or {}).get("step") != "approve":
            continue
        v = snap.values
        out.append({"thread_id": tid, "title": v.get("title", ""), "mode": v.get("mode", ""),
                    "ts": cp.checkpoint.get("ts", ""), "payload": intr[0].value})
        if len(out) >= limit:
            break
    return out


# ---------- helpers for the UI and the CLI ----------
def step(graph, thread_id, value, progress=None, resume=False):
    """Start a run (value = inputs) or resume a paused one (value = the user's answer).
    Returns ("paused", interrupt_payload) or ("done", result)."""
    config = {"configurable": {"thread_id": thread_id, "progress": progress}}
    if not resume:
        mode = "ppt" if value.get("kind") == "ppt" else value.get("mode", "text")
        if mode == "ppt" and (value.get("rewrite") or polish.enabled()):
            mode = "ppt-ai"  # the AI rewrite / polish pass counts like any AI run
        usage.start_run(mode, thread_id)  # raises RateLimitError above the limits
        value = dict(value, started=time.time())
    if resume and not value and value != 0:  # an empty answer would not resume the run: accept the plan as it is
        value = {"accept": True}
    try:
        out = graph.invoke(Command(resume=value) if resume else value, config)
    except Exception as e:
        try:
            st = graph.get_state({"configurable": {"thread_id": thread_id}}).values
        except Exception:
            st = {}
        if (value if not resume else st).get("mode") == "ppt" and type(e).__name__ != "Cancelled":
            usage.log_conversion(thread_id, file=os.path.basename((value if not resume else st).get("file") or ""),
                                 template=os.path.basename((value if not resume else st).get("template") or ""),
                                 status="failed", error=f"{type(e).__name__}: {e}",
                                 mode="rewrite" if (value if not resume else st).get("rewrite") else "exact")
        raise
    if out.get("__interrupt__"):
        return "paused", out["__interrupt__"][0].value
    return "done", out["result"]
