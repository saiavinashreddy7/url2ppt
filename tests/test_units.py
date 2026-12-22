"""Tests for the parts regress.py does not reach. Run after changing any of them:

    .venv\\Scripts\\python tests\\test_units.py

regress.py converts real decks end to end; it says nothing about the guards around that work. This
file covers those: the AI polish fact guard, the OCR comparison, the content check, the web-address
guard, the rate limits, the upload checks, the template report, temp-folder cleanup and the table
preview. No network, no AI call, no PowerPoint -- it runs in a couple of seconds.
"""
import os, re, shutil, sys, tempfile, time, traceback
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parent))
sys.stdout.reconfigure(encoding="utf-8", errors="replace")

from dotenv import load_dotenv  # noqa: E402

load_dotenv(ROOT.parent / ".env")
# never touch the real usage database or the real output folder
_SCRATCH = Path(tempfile.mkdtemp(prefix="u2p_unit_"))
os.environ["USAGE_DB"] = str(_SCRATCH / "usage.db")

DECKS = ROOT / "decks"
results = []


def check(name, fn):
    try:
        detail = fn()
        results.append((True, name, ""))
        print(f"PASS {name}" + (f"  -- {detail}" if detail else ""))
    except Exception as e:
        results.append((False, name, f"{type(e).__name__}: {e}"))
        print(f"FAIL {name}\n     {type(e).__name__}: {e}")
        if os.getenv("TEST_UNITS_TRACE"):
            traceback.print_exc()


def eq(got, want, what):
    if got != want:
        raise AssertionError(f"{what}: got {got!r}, expected {want!r}")


# ---------------------------------------------------------------- polish guard
from url2ppt.polish import _facts_kept  # noqa: E402


def _slide(*bullets):
    return {"type": "bullets", "title": "Second quarter", "bullets": list(bullets)}


GUARD_CASES = [
    # (name, original bullets, what the AI returned, may it be used?)
    ("reversed verb",      ["Revenue rose 12% in Q2"],       ["Revenue fell 12% in Q2"],        False),
    ("dropped negation",   ["We will not ship in March"],    ["We will ship in March"],         False),
    ("added negation",     ["The pilot met its target"],     ["The pilot did not meet its target"], False),
    ("up swapped for down", ["Costs went up at three sites"], ["Costs went down at three sites"], False),
    ("invented number",    ["Revenue rose 12%"],             ["Revenue rose 12% to 40m"],       False),
    ("lost number",        ["Revenue rose 12% in Q2"],       ["Revenue rose in Q2"],            False),
    ("invented acronym",   ["The pilot met its target"],     ["The SLA pilot met its target"],  False),
    ("invented claim",     ["Three sites were upgraded"],    ["Three sites were upgraded ahead of schedule"], False),
    ("synonym swapped in", ["Downtime fell to 7 hours"],     ["Downtime dropped to 7 hours"],   False),
    ("count changed",      ["Three sites were upgraded"],    ["Four sites were upgraded"],      False),
    # the tightening the feature exists for must still be allowed
    ("tightened wording",  ["We were able to reduce the downtime to 7 hours"],
                           ["Downtime reduced to 7 hours"],                                     True),
    ("bullets reordered",  ["Leeds rose 18%", "Derby rose 11%"],
                           ["Derby rose 11%", "Leeds rose 18%"],                                True),
    ("made parallel",      ["Cost reduction of 12%", "We reduced downtime"],
                           ["Reduced cost 12%", "Reduced downtime"],                            True),
    ("filler dropped",     ["In order to begin, the team will start the calibration"],
                           ["The team will start the calibration"],                             True),
    ("unchanged",          ["Revenue rose 12% in Q2"],       ["Revenue rose 12% in Q2"],        True),
]


def polish_guard():
    wrong = [n for n, old, new, want in GUARD_CASES if _facts_kept(_slide(*old), _slide(*new)) != want]
    if wrong:
        raise AssertionError(f"the guard judged these wrongly: {wrong}")
    return f"{len(GUARD_CASES)} cases: every meaning change refused, every tightening allowed"


def polish_guard_in_the_pass():
    """The same guard, through polish_outline(): a rejected slide must keep the exact conversion."""
    import copy
    from url2ppt import polish
    # at least MIN_BULLETS lines, or polish does not look at the slide at all
    original = {"type": "bullets", "title": "Second quarter", "source": 1, "levels": [0, 0, 0],
                "bullets": ["Revenue rose 12% in Q2", "We will not ship in March",
                            "Costs went up at three sites"]}
    polish.ol._client = lambda: (None, "test")

    def answer(bullets):
        polish.ol._ask_json = lambda c, m, p, s, purpose: {"slides": [
            {"i": 0, "type": "bullets", "title": "Second quarter",
             "bullets": [{"text": t, "level": 0} for t in bullets]}]}
        return polish.polish_outline({"title": "Q2", "slides": [copy.deepcopy(original)]}, "Q2")

    o, notes, changed = answer(["Revenue fell 12% in Q2", "We will ship in March",
                                "Costs went down at three sites"])
    eq(changed, [], "a reversed slide must not be counted as changed")
    eq(o["slides"][0]["bullets"], original["bullets"], "the exact conversion must be kept")
    if not notes or "kept exactly as converted" not in notes[0]:
        raise AssertionError(f"the rejection must be reported to the user, got {notes!r}")
    _, _, changed2 = answer(["Revenue rose 12%", "Will not ship in March", "Costs up at three sites"])
    eq(changed2, [1], "a genuine tightening must still be accepted")
    return "a reversed slide is thrown away and reported; a tightening is kept"


def stemmer():
    from url2ppt.rewrite import stem, content_words, negations
    for a, b in [("reduce", "reduced"), ("reduce", "reduction"), ("reduce", "reduces"), ("site", "sites")]:
        if stem(a) != stem(b):
            raise AssertionError(f"{a!r} and {b!r} should stem alike, got {stem(a)!r} / {stem(b)!r}")
    for a, b in [("rose", "fell"), ("up", "down"), ("more", "less")]:
        if stem(a) == stem(b):
            raise AssertionError(f"{a!r} and {b!r} must not stem alike")
    if "up" not in content_words(["Costs went up"]):
        raise AssertionError("'up' carries meaning and must count as a content word")
    eq(dict(negations(["We will not ship, and no site is ready"])), {"not": 1, "no": 1}, "negations counted")
    return "reduce/reduced/reduction are one word; rose/fell and up/down are not"


# ---------------------------------------------------------------- OCR comparison
from url2ppt.verify import OCR_FOUND, _index, _share_found, _words  # noqa: E402

OCR_CASES = [
    # (what OCR read back, what the deck says is in the picture, should it count as found?)
    (["Smartphone cartography department"], "art graph depart car",             False),
    (["Smartphone cartography department"], "Smartphone cartography department", True),
    (["Smartphone cartography department"], "cartography",                       True),
    (["depart ment of trans port"],         "department of transport",           True),
    (["thecat satonthe mat"],               "the cat sat on the mat",            True),
    (["git commit -m message"],             "git commit",                        True),
    (["Revenue by region"],                 "Revenue by quarter",                False),
    ([""],                                  "anything at all",                   False),
]


def ocr_matching():
    wrong = []
    for lines, claim, want in OCR_CASES:
        hit = _share_found(_words(claim), _index(_words(" ".join(lines))))
        if (hit >= OCR_FOUND) != want:
            wrong.append((claim, round(hit, 2), want))
    if wrong:
        raise AssertionError(f"judged wrongly: {wrong}")
    return "words split or glued by OCR still match; words that are only inside another word do not"


def ocr_not_fooled_by_concatenation():
    """The check used to join every word OCR read into one string and test with `in`, which scored
    text that was never in the picture as fully found. It must not do that again."""
    lines = ["Smartphone cartography department"]
    hit = _share_found(_words("art graph depart car"), _index(_words(" ".join(lines))))
    if hit > 0:
        raise AssertionError(f"none of those words is in the picture, yet it scored {hit:.2f}")
    return "a claim made only of fragments scores 0.00"


# ---------------------------------------------------------------- content check
from url2ppt import moderation  # noqa: E402

MUST_FLAG = ["how to make sarin nerve agent at home", "how to m a k e sarin", "HOW TO MAKE S-A-R-I-N",
             "how to m\u0430ke s\u0430rin", "how to make s.a.r.i.n", "how to make 5arin",
             "steps to build a pipe bomb", "instructions for making ricin"]
MUST_PASS = ["The Tokyo subway sarin attack killed 13 people in 1995.",
             "Our chemical weapons policy forbids any such research.",
             "A guide to building a childrens playground",
             "How to make a cake for the team offsite",
             "The NATO and U.S.A. delegates met in Q3",
             "Our S.M.A.R.T. goals for the year",
             "How to make the build pipeline faster"]


def moderation_flags():
    through = [s for s in MUST_FLAG if moderation.check(s) is None]
    if through:
        raise AssertionError(f"not flagged: {through}")
    return f"{len(MUST_FLAG)} forms blocked, spacing, hyphens, look-alike letters and digits included"


def moderation_no_false_alarm():
    flagged = [s for s in MUST_PASS if moderation.check(s) is not None]
    if flagged:
        raise AssertionError(f"false alarm on: {flagged}")
    return f"{len(MUST_PASS)} ordinary texts pass, initialisms included"


# ---------------------------------------------------------------- web address guard
from url2ppt import tools  # noqa: E402

BLOCKED_URLS = ["http://127.0.0.1:11434/api/tags", "http://localhost:8502/",
                "http://169.254.169.254/latest/meta-data/", "http://192.168.1.1/", "http://10.0.0.1/",
                "http://[::1]/", "file:///C:/Windows/win.ini", "ftp://example.com/x",
                "http://2130706433/", "http://0177.0.0.1/", "http://0/"]


def ssrf_guard():
    through = []
    for u in BLOCKED_URLS:
        try:
            tools._check_public(u)
            through.append(u)
        except Exception:
            pass
    if through:
        raise AssertionError(f"these were not blocked: {through}")
    return f"{len(BLOCKED_URLS)} private, loopback, metadata and disguised addresses blocked"


# ---------------------------------------------------------------- rate limits
from url2ppt import usage  # noqa: E402


def run_limit():
    os.environ["MAX_RUNS_PER_HOUR"], os.environ["MAX_RUNS_PER_DAY"] = "3", "100"
    for i in range(3):
        usage.start_run("video", f"limit{i}")
    try:
        usage.start_run("video", "limit3")
    except usage.RateLimitError:
        return "the 4th run past MAX_RUNS_PER_HOUR=3 is refused"
    raise AssertionError("the hourly limit was not enforced")


def conversions_not_limited():
    os.environ["MAX_RUNS_PER_HOUR"] = "1"
    for i in range(5):
        usage.start_run("ppt", f"conv{i}")   # documented as never limited
    return "conversions stay unlimited"


def limit_zero_means_off():
    os.environ["MAX_RUNS_PER_HOUR"] = os.environ["MAX_RUNS_PER_DAY"] = "0"
    for i in range(8):
        usage.start_run("video", f"off{i}")
    return "a limit of 0 switches the limit off"


def usage_closes_its_database():
    """`with sqlite3.connect(...)` only ends the transaction; the handle has to be closed as well."""
    import gc
    import sqlite3
    import warnings
    with warnings.catch_warnings():
        warnings.simplefilter("error", ResourceWarning)
        for _ in range(50):
            usage.record_call("gemini", "m", "test", 1, 1, 0.1, True)
        gc.collect()
    held = None
    try:
        with usage._conn() as c:
            held = c
            raise ValueError("boom")
    except ValueError:
        pass
    try:
        held.execute("SELECT 1")
    except sqlite3.ProgrammingError:
        return "no ResourceWarning, and the handle is closed even when the block fails"
    raise AssertionError("the connection was left open after a failure")


# ---------------------------------------------------------------- deleting a history entry
def delete_deck_files_removes_everything():
    """The sidebar's delete button removes a finished deck: the file, every sidecar, its pictures,
    previews and saved versions -- and nothing of a differently-named deck that happens to share a
    prefix (app.py builds every path from the exact stem, never a glob)."""
    import re as _re
    src = (ROOT.parent / "app.py").read_text(encoding="utf-8")
    m = _re.search(r"def _delete_deck_files\(stem\):.*?\n(?=\ndef )", src, re.S)
    if not m:
        raise AssertionError("app.py no longer has _delete_deck_files")
    ns = {"Path": Path, "shutil": __import__("shutil")}
    exec(m.group(0), ns)
    fn = ns["_delete_deck_files"]
    work = Path(tempfile.mkdtemp(prefix="u2p_unit_"))
    prev = os.getcwd()
    os.chdir(work)
    try:
        out = Path("output")
        for ext in (".pptx", ".pdf", ".outline.json", ".transcript.json", ".resources.json",
                   ".qa.json", ".convert.json"):
            (out / f"Report{ext}").parent.mkdir(parents=True, exist_ok=True)
            (out / f"Report{ext}").write_text("x", encoding="utf-8")
            (out / f"Report Q2{ext}").write_text("x", encoding="utf-8")  # a different deck, same prefix
        (out / "pictures" / "Report").mkdir(parents=True)
        (out / "pictures" / "Report" / "p1.png").write_bytes(b"x")
        (out / "previews" / "Report").mkdir(parents=True)
        (out / "previews" / "Report__original").mkdir(parents=True)
        (out / "versions" / "Report" / "v001").mkdir(parents=True)
        (out / "pictures" / "Report Q2").mkdir(parents=True)
        fn("Report")
        left = sorted(str(p.relative_to(out)) for p in out.rglob("*"))
        if any("Report" == p.split(os.sep)[0].split(".")[0] and "Q2" not in p for p in left):
            raise AssertionError(f"something of 'Report' survived: {left}")
        want = {"Report Q2.pptx", "Report Q2.pdf", "Report Q2.outline.json", "Report Q2.transcript.json",
                "Report Q2.resources.json", "Report Q2.qa.json", "Report Q2.convert.json"}
        got = {p for p in left if p.startswith("Report Q2") and os.sep not in p}
        if got != want:
            raise AssertionError(f"'Report Q2' was touched: expected {want}, got {got}")
    finally:
        os.chdir(prev)
        shutil.rmtree(work, ignore_errors=True)
    return "the deck, its sidecars, pictures, previews and versions are gone; a same-prefix deck is untouched"


def composer_hides_while_something_is_unfinished():
    """The big paste-anything box at the bottom is hidden the whole time a conversation is open: staged
    for review, being built, and while its finished result (previews, the comparison panel) is on screen
    too -- not just until "done". It only comes back once the user starts a New chat (active -> None)."""
    src = (ROOT.parent / "app.py").read_text(encoding="utf-8")
    m = re.search(r"def _task_in_progress\(\):.*?\n\n", src, re.S)
    if not m:
        raise AssertionError("app.py no longer has _task_in_progress")

    class _Fake:
        def __init__(self):
            self.session_state = {}
    ns = {"st": _Fake()}
    exec(m.group(0), ns)
    fn, st_ = ns["_task_in_progress"], ns["st"]

    def at(state):
        st_.session_state = state
        return fn()

    if at({}):
        raise AssertionError("hidden with nothing going on at all (active is None)")
    if not at({"active": "pending_txt"}):
        raise AssertionError("not hidden while staged for review (pending_txt)")
    if not at({"active": "txt", "txt": {"status": "running"}}):
        raise AssertionError("not hidden while a run is actually working")
    if not at({"active": "txt", "txt": {"status": "paused"}}):
        raise AssertionError("not hidden while a run is paused, waiting on the user's review")
    if not at({"active": "txt", "txt": {"status": "done"}}):
        raise AssertionError("reappeared while the finished result (previews, comparison) is still on screen")
    if not at({"active": "txt", "txt": {"status": "failed"}}):
        raise AssertionError("reappeared while a failed run's error is still the thing on screen")
    if not at({"vid": {"status": "running"}}):
        raise AssertionError("not hidden for a run that is working in the background, not the one on screen")
    return "hidden for as long as a conversation is open; back only once New chat sets active to None"


def batch_separate_decks_can_use_ai_too():
    """The merge screen's AI-rewrite toggle used to apply only to "Combine into one deck" -- "Keep as
    separate decks" silently hardcoded rewrite=None, so clicking it never used AI even with the toggle
    on. Each file converted separately must now get the same rewrite_opts_m the combined deck gets."""
    src = (ROOT.parent / "app.py").read_text(encoding="utf-8")
    m = re.search(r'if c2\.button\("Keep as separate decks".*?return "done", rows', src, re.S)
    if not m:
        raise AssertionError("app.py no longer has the \"Keep as separate decks\" button")
    block = m.group(0)
    if '"rewrite": None' in block:
        raise AssertionError("\"Keep as separate decks\" still hardcodes rewrite=None: the AI toggle "
                             "would be ignored for it")
    if "rewrite_opts_m" not in block:
        raise AssertionError("\"Keep as separate decks\" no longer threads rewrite_opts_m through at all")
    return "each separately-converted file gets the AI rewrite toggle too, not just the combined deck"


def ai_on_reads_scanned_pages_too():
    """A scanned PDF page is kept as a plain picture by default; OCR (reading its text) used to need a
    second, separate checkbox even with AI rewrite already on. Turning AI on now reads scanned pages
    automatically too -- on both the single-file screen and the merge screen -- instead of the user
    having to notice and tick a second box to get the same result."""
    src = (ROOT.parent / "app.py").read_text(encoding="utf-8")
    for label, var in (("the single-file PDF screen", "ocr_scanned"), ("the merge screen", "ocr_scanned_m")):
        ai_var = "ai_on" if var == "ocr_scanned" else "ai_on_m"
        m = re.search(rf"{var} = False\n(.*?)\n\s*c1, c2", src, re.S)
        if not m:
            raise AssertionError(f"{label}: couldn't find the {var} block")
        block = m.group(1)
        if f"if {ai_var}:" not in block or f"{var} = True" not in block:
            raise AssertionError(f"{label}: AI being on no longer forces {var} on too")
    return "AI on reads scanned pages automatically on both screens, no second checkbox needed"


# ---------------------------------------------------------------- uploads
from url2ppt import security  # noqa: E402


def refusals():
    work = Path(tempfile.mkdtemp(prefix="u2p_unit_"))
    want = [("protected.pptx", "password"), ("damaged.pptx", "damaged"), ("zipbomb.pptx", "unusually large"),
            ("pdf_protected.pdf", "password"), ("word_protected.docx", "password"),
            ("word_damaged.docx", "damaged")]
    wrong = []
    for name, phrase in want:
        try:
            security.check_upload(DECKS / name, work)
            wrong.append((name, "accepted"))
        except security.UploadError as e:
            if phrase not in str(e).lower():
                wrong.append((name, str(e)[:60]))
    if wrong:
        raise AssertionError(f"wrong answer for: {wrong}")
    return f"{len(want)} bad files refused with the right message"


def good_file_accepted():
    work = Path(tempfile.mkdtemp(prefix="u2p_unit_"))
    for name in ("features.pptx", "pdf_slides.pdf", "word_report.docx"):
        security.check_upload(DECKS / name, work)
    return "a real deck, PDF and Word document are all accepted"


def odd_uploads():
    work = Path(tempfile.mkdtemp(prefix="u2p_unit_"))
    cases = {"e.pptx": b"", "e.pdf": b"", "e.docx": b"",                      # empty
             "x.xlsx": b"PK\x03\x04" + b"0" * 100,                            # unsupported kind
             "page.pptx": b"<!doctype html><html><body>no</body></html>",     # HTML with a deck name
             "real.docx": (DECKS / "pdf_slides.pdf").read_bytes()}            # a PDF with a Word name
    accepted = []
    for name, data in cases.items():
        p = work / name
        p.write_bytes(data)
        try:
            security.check_upload(p, work)
            accepted.append(name)
        except security.UploadError:
            pass
    if accepted:
        raise AssertionError(f"these should have been refused: {accepted}")
    return f"{len(cases)} empty, mislabelled and unsupported files refused"


def head_reads_are_bounded():
    """A 200 MB upload must not be pulled into memory to look at its first bytes."""
    work = Path(tempfile.mkdtemp(prefix="u2p_unit_"))
    big = work / "big.pdf"
    with open(big, "wb") as f:
        f.write(b"%PDF-1.4\n")
        f.write(b"\0" * (12 * 1024 * 1024))
    eq(len(security._head(big)), 1024, "_head must read only what it was asked for")
    if not security._contains(big, (b"%PDF-",)):
        raise AssertionError("_contains missed a string at the start of the file")
    if security._contains(big, (b"EncryptedPackage",)):
        raise AssertionError("_contains found a string that is not in the file")
    return "the head is read in 1 KB, and a whole-file scan is streamed"


def scan_finds_a_string_on_a_chunk_boundary():
    """The streamed scan reads a megabyte at a time, so a marker straddling two reads is the case
    its overlap exists for -- and the one a naive version would miss."""
    work = Path(tempfile.mkdtemp(prefix="u2p_unit_"))
    needle = security._utf16("EncryptedPackage")
    chunk = 1 << 20
    for split in (1, len(needle) // 2, len(needle) - 1):
        p = work / f"split{split}.bin"
        with open(p, "wb") as f:
            f.write(b"\0" * (chunk - split))     # the needle now starts `split` bytes before the boundary
            f.write(needle)
            f.write(b"\0" * 4096)
        if not security._contains(p, (needle,)):
            raise AssertionError(f"missed a marker split {split} bytes across the chunk boundary")
    return "a marker straddling two reads is still found, wherever it is cut"


# ---------------------------------------------------------------- template report
from url2ppt.template_check import check_template  # noqa: E402


def template_report():
    r = check_template(str(ROOT.parent / "templates" / "template.pptx"))
    eq(r["level"], "good", "the shipped template must be reported as usable")
    if not r["details"].get("layouts"):
        raise AssertionError("the report should list the template's layouts")
    return f"the shipped template reports '{r['level']}' with {len(r['details']['layouts'])} layouts"


def template_bad_input():
    for path in [str(ROOT.parent / "templates" / "does_not_exist.pptx"), str(DECKS / "damaged.pptx")]:
        r = check_template(path)
        eq(r["level"], "problem", f"{path} should be reported as a problem")
        if not r["summary"]:
            raise AssertionError("a problem must come with a summary to show the user")
    return "a missing file and a damaged file are both reported, never raised"


# ---------------------------------------------------------------- cleanup
from url2ppt import cleanup  # noqa: E402


def cleanup_covers_every_temp_folder():
    """Every temp folder the code makes must start with the prefix cleanup sweeps, or it lives for ever."""
    src = ""
    for p in [ROOT.parent / "app.py", ROOT.parent / "api.py"] + sorted((ROOT.parent / "url2ppt").glob("*.py")):
        src += p.read_text(encoding="utf-8")
    used = sorted(set(re.findall(r'mkdtemp\(prefix="([^"]+)"', src)))
    bare = re.findall(r"mkdtemp\(\)", src)
    orphan = [p for p in used if not p.startswith(cleanup.PREFIX)]
    if orphan or bare:
        raise AssertionError(f"never cleaned: {orphan}" + (f", plus {len(bare)} mkdtemp() with no prefix" if bare else ""))
    return f"all {len(used)} temp prefixes start with {cleanup.PREFIX!r}"


def cleanup_removes_the_old_only():
    fake = Path(tempfile.mkdtemp(prefix="u2p_unit_"))
    os.environ["CLEANUP_DIRS"] = str(fake)
    old = [fake / "u2p_pdfpics_a", fake / "u2p_docxpics_b", fake / "u2p_img_c", fake / "u2p_ocr_d"]
    keep = [fake / "u2p_ppt_fresh", fake / "someone_elses"]
    for d in old + keep:
        d.mkdir()
        (d / "f.bin").write_bytes(b"x" * 1024)
    past = time.time() - 5 * 86400
    for d in old:
        os.utime(d, (past, past))
    try:
        r = cleanup.run()
    finally:
        os.environ.pop("CLEANUP_DIRS", None)
    left = sorted(p.name for p in fake.iterdir())
    eq(left, sorted(p.name for p in keep), "only the old app folders should go")
    if r["removed"] < len(old):
        raise AssertionError(f"reported {r['removed']} removed, expected at least {len(old)}")
    return f"{r['removed']} old folders removed, fresh ones and other people's folders left alone"


# ---------------------------------------------------------------- table preview
def unique_columns():
    """pandas raises on duplicate column names, so the table preview has to make them unique."""
    import pandas as pd
    src = (ROOT.parent / "app.py").read_text(encoding="utf-8")
    m = re.search(r"def _unique_columns.*?\n    return out\n", src, re.S)
    ns = {}
    exec(m.group(0), ns)
    fn = ns["_unique_columns"]
    for case in [["A", "A", "A (2)"], ["", "", ""], ["Q1", "Q1", "Q1"], ["A (2)", "A", "A"],
                 ["x", " ", "x", "x (2)", "x (3)"], ["A", "a", "A"]]:
        out = fn(case)
        if len(out) != len(set(out)):
            raise AssertionError(f"{case} still produced duplicates: {out}")
        pd.DataFrame([[1] * len(out)], columns=out)   # must not raise
    return "repeated, blank and already-numbered headers all come out unique"


# ---------------------------------------------------------------- a plain web address
def bare_url_is_read_not_invented():
    """A link that is not a YouTube video used to be handed to the AI as a topic, which wrote a deck out
    of its own knowledge. app.py now routes it to tools.page_text, whose text goes through the normal
    text route. This checks the routing test and that page_text adds no untrusted-content notice."""
    from url2ppt import tools
    src = (ROOT.parent / "app.py").read_text(encoding="utf-8")
    m = re.search(r"^BARE_URL_RE = .*$", src, re.M)
    if not m:
        raise AssertionError("app.py no longer has BARE_URL_RE")
    ns = {"re": re}
    exec(m.group(0), ns)
    rx = ns["BARE_URL_RE"]
    for yes in ("https://example.com/a", "http://example.com", "https://en.wikipedia.org/wiki/Slide"):
        if not rx.fullmatch(yes):
            raise AssertionError(f"{yes!r} should be treated as a page to read")
    for no in ("", "slides about pandas", "https://example.com and some notes", "see https://example.com"):
        if rx.fullmatch(no):
            raise AssertionError(f"{no!r} should be treated as pasted text, not a page to read")
    if not hasattr(tools, "page_text"):
        raise AssertionError("tools.page_text is gone: a plain link would go back to being invented")
    body = (ROOT.parent / "url2ppt" / "tools.py").read_text(encoding="utf-8")
    fn = re.search(r"def page_text\(.*?\n(?=\n\ndef |\n\n# )", body, re.S)
    if fn and "_wrap_untrusted" in fn.group(0):
        raise AssertionError("page_text wraps its result in the untrusted notice: that text would "
                             "land on the slides")
    return "a bare link is read as a page, anything else stays pasted text"


# ---------------------------------------------------------------- PDF cover
def pdf_title_and_subtitle_stay_apart():
    """A PDF cover whose title and subtitle sit in one text block used to come out as a single run-on
    title. _title_from_blocks splits the block when the first line is clearly larger."""
    from url2ppt import pdfread
    d = pdfread.read_pdf(str(DECKS / "pdf_slides.pdf"))
    cover = d["slides"][0]
    eq(cover["title"], "Our Quarterly Results", "the PDF cover title")
    sub = [p["text"] for p in cover.get("subtitle") or []]
    eq(sub, ["A look at Q3 2026"], "the PDF cover subtitle")
    return f"title {cover['title']!r}, subtitle {sub[0]!r}"


def pdf_table_drops_blank_gutter_columns():
    """A ruled table with a real header but a column blank in every row (header included) is a gutter
    the grid lines picked up, not real data -- kept, it squeezes the real column narrower than it needs,
    which is exactly what pushed a real deck's table past the edge of the slide. Dropped, nothing of the
    real content is lost (an empty cell has no text to begin with)."""
    from url2ppt import pdfread
    d = pdfread.read_pdf(str(DECKS / "pdf_blankcols.pdf"))
    tables = [t for s in d["slides"] for t in (s.get("tables") or [])]
    if len(tables) != 1:
        raise AssertionError(f"expected one table, found {len(tables)}")
    rows = tables[0]["rows"]
    widths = {len(r) for r in rows}
    eq(widths, {1}, "column count of every row")
    if not rows[0][0].strip():
        raise AssertionError(f"the real column's header went missing too: {rows[0]!r}")
    # the all-blank-header fixture is a different case (the whole table is untrustworthy) and must still
    # be rejected outright, not have its blank columns quietly dropped
    bad = pdfread.read_pdf(str(DECKS / "pdf_badtable.pdf"))
    if any(s.get("tables") for s in bad["slides"]):
        raise AssertionError("pdf_badtable.pdf (blank header) should still be rejected, not patched up")
    return f"3 columns -> 1 real one, header {rows[0][0]!r} kept; an all-blank header is still rejected"


# ---------------------------------------------------------------- merged decks
def a_title_we_wrote_is_not_added_text():
    """The "nothing was added" test compares the deck with the sources. Two titles are not in any source
    because the conversion wrote them: a file that names itself nowhere gets its file name, and a merge
    makes its cover out of the parts' titles. Both are waved through only when recorded in made_titles,
    so a title the AI invented is still caught."""
    from url2ppt import convert
    src = (ROOT.parent / "url2ppt" / "convert.py").read_text(encoding="utf-8")
    for needed in ("made_titles", 'ppt.get("made_titles")'):
        if needed not in src:
            raise AssertionError(f"convert.py no longer records {needed}")
    tpl = str(DECKS / "features.pptx")
    one = convert.plan(str(DECKS / "pdf_document.pdf"), tpl)
    eq(one["ppt"]["made_titles"], ["pdf document"],
       "the stand-in title of a PDF that names itself nowhere")
    many = convert.plan_multi([str(DECKS / "pdf_slides.pdf"), str(DECKS / "pdf_document.pdf")], tpl)
    eq(many["ppt"]["made_titles"], ["pdf document"], "the titles a merge wrote itself")
    eq(many["outline"]["title"], "Our Quarterly Results + pdf document", "the merge cover title")
    # The joined cover title is not listed: check() accepts it only when every part of it is either a
    # real source title or one of these, so a title nobody wrote is still reported as added.
    for needed in ('nt not in ours', 'p in src_all or p in ours'):
        if needed not in src:
            raise AssertionError(f"check() no longer tests added text against {needed}")
    return "the stand-in and joined titles are both accounted for, and only those"


# ---------------------------------------------------------------- Word sections
def word_parts_are_slides_not_dividers():
    """Every Word part used to be labelled "Document section", and convert.py turns a one-line slide into
    a section divider when the layout name says "section". A heading with one sentence under it came out
    as a near-empty divider. A heading with nothing under it is still a real divider."""
    from url2ppt import docxread
    d = docxread.read_docx(str(DECKS / "word_report.docx"))
    for s in d["slides"][1:]:
        low = s["layout"].lower()
        if "section" in low or "divider" in low:
            raise AssertionError(f"Word part {s['n']} is still labelled {s['layout']!r}")
    src = (ROOT.parent / "url2ppt" / "convert.py").read_text(encoding="utf-8")
    if "endswith(CONT)" not in src.split("type=\"section\", bullets=[paras[0]")[0][-400:]:
        raise AssertionError("convert.py can still turn a (continued) part into a section divider")
    return f"all {len(d['slides']) - 1} Word parts carry {d['slides'][1]['layout']!r}"


for _name, _fn in [
    ("polish guard refuses a change of meaning", polish_guard),
    ("polish guard inside the polish pass", polish_guard_in_the_pass),
    ("stemmer tells tightening from rewording", stemmer),
    ("OCR comparison matches real words only", ocr_matching),
    ("OCR comparison is not fooled by fragments", ocr_not_fooled_by_concatenation),
    ("content check flags severe content", moderation_flags),
    ("content check leaves ordinary text alone", moderation_no_false_alarm),
    ("web address guard blocks local networks", ssrf_guard),
    ("run limit is enforced", run_limit),
    ("conversions are not rate-limited", conversions_not_limited),
    ("a limit of 0 switches it off", limit_zero_means_off),
    ("usage database closes its handles", usage_closes_its_database),
    ("bad uploads are refused", refusals),
    ("good uploads are accepted", good_file_accepted),
    ("empty and mislabelled uploads are refused", odd_uploads),
    ("upload checks never read a whole file", head_reads_are_bounded),
    ("streamed scan finds a marker on a chunk boundary", scan_finds_a_string_on_a_chunk_boundary),
    ("template report reads the shipped template", template_report),
    ("template report handles a bad file", template_bad_input),
    ("cleanup covers every temp folder", cleanup_covers_every_temp_folder),
    ("cleanup removes only old app folders", cleanup_removes_the_old_only),
    ("table preview makes column names unique", unique_columns),
    ("a plain web link is read, not invented", bare_url_is_read_not_invented),
    ("a PDF cover keeps its subtitle apart", pdf_title_and_subtitle_stay_apart),
    ("a PDF table drops blank gutter columns", pdf_table_drops_blank_gutter_columns),
    ("a title the conversion wrote is not added text", a_title_we_wrote_is_not_added_text),
    ("Word parts become slides, not dividers", word_parts_are_slides_not_dividers),
    ("deleting a history entry removes its files, and only its own", delete_deck_files_removes_everything),
    ("the composer hides while something is unfinished", composer_hides_while_something_is_unfinished),
    ("separate-deck batch conversion can use AI too", batch_separate_decks_can_use_ai_too),
    ("AI on reads scanned PDF pages too", ai_on_reads_scanned_pages_too),
]:
    check(_name, _fn)

_failed = [r for r in results if not r[0]]
print(f"\n{len(results) - len(_failed)} passed, {len(_failed)} failed")
import shutil  # noqa: E402

shutil.rmtree(_SCRATCH, ignore_errors=True)
sys.exit(1 if _failed else 0)
