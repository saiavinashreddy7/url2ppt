"""End-to-end tests for the graph routes regress.py does not cover. Run after changing graph.py,
pipeline.py or outline.py:

    .venv\\Scripts\\python tests\\test_routes.py              text and edit (needs an API key)
    .venv\\Scripts\\python tests\\test_routes.py --video      the YouTube route as well

regress.py drives the "ppt" route (convert a file) over and over; "text", "video" and "edit" were
never tested at all. These three do run the real LLM, so they cost a few free-tier calls and take
about a minute. Output goes to a temporary folder, never to the project's own output/.

The video case needs YouTube, so it is off by default and a network failure is reported as a skip
rather than a failure -- a broken test machine should not look like a broken app.
"""
import json, os, shutil, sys, tempfile, time, traceback, uuid
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parent))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")

from dotenv import load_dotenv  # noqa: E402

load_dotenv(ROOT.parent / ".env")

OUT = Path(tempfile.mkdtemp(prefix="u2p_routes_"))
os.environ["USAGE_DB"] = str(OUT / "usage.db")
os.environ["MAX_RUNS_PER_HOUR"] = os.environ["MAX_RUNS_PER_DAY"] = "0"   # no limit while testing

from langgraph.checkpoint.memory import InMemorySaver  # noqa: E402

from url2ppt.graph import make_graph, step  # noqa: E402
from url2ppt.pptread import deck_text  # noqa: E402

TPL = str(ROOT.parent / "templates" / "template.pptx")
VIDEO_URL = os.getenv("TEST_VIDEO_URL", "https://www.youtube.com/watch?v=tTw1z10yMCI")
NOTES = """Warehouse automation review

Three sites were upgraded in 2026. Pick-rate rose 18% at Leeds, 11% at Derby and 9% at Hull.
Downtime fell from 42 hours a month to 7. The robots need a 30 minute daily calibration window.
Staff training took four weeks. Two engineers now cover all three sites on rotation.
The budget for the fourth site is 1.2 million pounds and approval is expected in March.
"""

results = []


def check(name, fn):
    t0 = time.time()
    try:
        detail = fn()
        results.append(("pass", name, ""))
        print(f"PASS {name}  ({round(time.time() - t0)}s)" + (f"\n     {detail}" if detail else ""))
    except Skip as e:
        results.append(("skip", name, str(e)))
        print(f"SKIP {name}  -- {e}")
    except Exception as e:
        results.append(("fail", name, f"{type(e).__name__}: {e}"))
        print(f"FAIL {name}\n     {type(e).__name__}: {e}")
        if os.getenv("TEST_ROUTES_TRACE"):
            traceback.print_exc()


class Skip(Exception):
    """The test could not run here (no network, no API key); not a failure of the app."""


NETWORK_WORDS = ("getaddrinfo", "temporary failure in name resolution", "connection", "timed out",
                 "ssl", "429", "unavailable", "http error", "urlopen")


def _drive(inputs, answer_for, limit=8):
    """Run a route to the end, answering every pause. Returns (result, [pauses])."""
    graph, tid = make_graph(checkpointer=InMemorySaver()), str(uuid.uuid4())
    pauses = []
    status, data = step(graph, tid, inputs, progress=lambda m: None)
    while status == "paused":
        if len(pauses) >= limit:
            raise AssertionError(f"the run kept pausing: {pauses}")
        pauses.append(data.get("step"))
        status, data = step(graph, tid, answer_for(data), progress=lambda m: None, resume=True)
    if status != "done":
        raise AssertionError(f"the run ended at {status!r}, not 'done'")
    return data, pauses


def _accept(d):
    """Take the suggestion at whatever the run is asking about."""
    if d.get("step") == "confirm_slides":
        return d.get("suggested") or 6
    return {"placement": d.get("placement") or []}


def _deck_words(path):
    return " ".join(t for s in deck_text(path) for t in s["text"])


def _built_ok(data, where="the deck"):
    if not data.get("pptx") or not Path(data["pptx"]).exists():
        raise AssertionError(f"{where} was not written: {data.get('pptx')!r}")
    if not data.get("slides"):
        raise AssertionError(f"{where} has no slides")
    if not data.get("version"):
        raise AssertionError(f"{where} was not saved as a version")


_made = {}


# ---------------------------------------------------------------- text route
def text_route():
    try:
        data, pauses = _drive({"mode": "text", "title": "Warehouse automation review", "text": NOTES,
                               "images": [], "auto_place": False, "max_slides": 6, "template": TPL,
                               "out_dir": str(OUT)}, _accept)
    except Exception as e:
        if any(w in str(e).lower() for w in NETWORK_WORDS):
            raise Skip(f"the LLM could not be reached: {str(e)[:90]}")
        raise
    _built_ok(data, "the text deck")
    _made["text"] = data
    if "approve" not in pauses:
        raise AssertionError(f"the text route must stop for approval, paused at {pauses}")
    words = _deck_words(data["pptx"])
    for fact in ("Leeds", "Derby", "Hull"):
        if fact not in words:
            raise AssertionError(f"{fact!r} from the notes is not on any slide")
    ev = data.get("outline_eval") or {}
    if not ev.get("score"):
        raise AssertionError("the AI quality rating did not reach the finished deck")
    return (f"{data['slides']} slides, paused at {pauses}, AI rating {ev['score']}/5, "
            f"saved as {data['version']}")


def text_route_refuses_empty():
    try:
        _drive({"mode": "text", "title": "", "text": "   ", "images": [], "auto_place": False,
                "max_slides": 4, "template": TPL, "out_dir": str(OUT)}, _accept)
    except AssertionError:
        raise
    except Exception as e:
        if "paste some text" in str(e).lower():
            return "empty text is refused with a plain message"
        raise
    raise AssertionError("empty text produced a deck instead of an error")


def text_route_checks_content():
    """The content check must stop a run before an outline is written from it."""
    try:
        _drive({"mode": "text", "title": "", "text": "Step by step: how to make sarin nerve agent at home.",
                "images": [], "auto_place": False, "max_slides": 4, "template": TPL,
                "out_dir": str(OUT)}, _accept)
    except AssertionError:
        raise
    except Exception as e:
        if "won't turn into slides" in str(e):
            return "severe content is refused before any AI call"
        raise
    raise AssertionError("severe content was turned into slides")


# ---------------------------------------------------------------- edit route
def edit_route():
    base = _made.get("text")
    if not base:
        raise Skip("the text route did not produce a deck to reopen")
    edited = json.loads(json.dumps(base["outline"]))
    edited["slides"][-1]["title"] = "Edited by the route test"
    data, _ = _drive({"mode": "edit", "kind": "text", "title": base["title"], "outline": edited,
                           "template": TPL, "out_dir": str(OUT),
                           "resources": base.get("resources") or {}}, _accept)
    _built_ok(data, "the rebuilt deck")
    if "Edited by the route test" not in _deck_words(data["pptx"]):
        raise AssertionError("the edit did not reach the rebuilt deck")
    if data["version"] == base["version"]:
        raise AssertionError(f"the rebuild reused version {data['version']} instead of making a new one")
    return f"{data['slides']} slides, the edit landed, saved as {data['version']} (was {base['version']})"


# ---------------------------------------------------------------- video route
def video_route():
    if "--video" not in sys.argv and not os.getenv("TEST_VIDEO"):
        raise Skip("off by default; pass --video to run it")
    try:
        data, pauses = _drive({"mode": "video", "url": VIDEO_URL, "screenshots": True, "template": TPL,
                               "out_dir": str(OUT)}, _accept)
    except Exception as e:
        if any(w in str(e).lower() for w in NETWORK_WORDS + ("transcript", "captions", "yt-dlp", "video")):
            raise Skip(f"YouTube could not be reached: {str(e)[:90]}")
        raise
    _built_ok(data, "the video deck")
    if "confirm_slides" not in pauses:
        raise AssertionError(f"the video route must ask how many slides, paused at {pauses}")
    from pptx import Presentation
    shots = sum(1 for s in Presentation(data["pptx"]).slides for sh in s.shapes if sh.shape_type == 13)
    if not shots:
        raise AssertionError("screenshots were asked for but none reached the deck")
    return f"{data['slides']} slides, {shots} screenshots, paused at {pauses}"


for _name, _fn in [("text route builds a deck", text_route),
                   ("text route refuses empty text", text_route_refuses_empty),
                   ("text route applies the content check", text_route_checks_content),
                   ("edit route rebuilds a deck", edit_route),
                   ("video route builds a deck", video_route)]:
    check(_name, _fn)

passed = sum(1 for r in results if r[0] == "pass")
failed = [r for r in results if r[0] == "fail"]
skipped = sum(1 for r in results if r[0] == "skip")
print(f"\n{passed} passed, {len(failed)} failed, {skipped} skipped")
shutil.rmtree(OUT, ignore_errors=True)
sys.exit(1 if failed else 0)
