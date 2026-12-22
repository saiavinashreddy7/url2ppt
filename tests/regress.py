"""Regression test for the PowerPoint -> template converter. Run after every change:

    .venv\\Scripts\\python tests\\regress.py            compare with tests/expected.json
    .venv\\Scripts\\python tests\\regress.py --save     store this run as the new expected results
    .venv\\Scripts\\python tests\\regress.py features   only decks whose name contains "features"

Converts every deck in tests/decks/ (make them with tests/make_decks.py) plus the decks listed in
tests/decks.json (your own real decks, skipped when the file is missing), into each template given there,
and checks:
- the hard rules (always): nothing missing, nothing added, every picture matches its original, links,
  bold/italic, footers and sections put back, bad files refused with the right message, macros removed
- against the expected results: no number may get worse (score, pictures, OCR, visual-check problems)
Exit code 1 when anything fails. Runs use their own in-memory run store and write to tests/out/.
"""
import json, os, sys, time, uuid, zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parent))

from dotenv import load_dotenv  # noqa: E402

load_dotenv(ROOT.parent / ".env")

# Runs use their own in-memory run store, but graph.py still reads RUNS_DB when it is imported and a
# finished conversion sweeps old runs, so point both stores at a temporary folder: a test must never
# write to, or delete anything from, the real output/runs.sqlite and output/usage.db.
import tempfile  # noqa: E402

_STORE = Path(tempfile.mkdtemp(prefix="u2p_regress_"))
os.environ["RUNS_DB"] = str(_STORE / "runs.sqlite")
os.environ["USAGE_DB"] = str(_STORE / "usage.db")
os.environ["CLEANUP_DAYS"] = "0"

from langgraph.checkpoint.memory import InMemorySaver  # noqa: E402

from url2ppt.graph import make_graph, step  # noqa: E402

DECKS = ROOT / "decks"
OUT = ROOT / "out"
DEFAULT_TPL = str(ROOT.parent / "templates" / "template.pptx")

# deck -> (what must happen, options)
CASES = {
    "features.pptx": {"expect": "ok"},
    "features_com.pptx": {"expect": "ok", "editable": "all", "note": "also added to the speaker notes"},
    # PowerPoint's own ODP export doesn't carry its proprietary "sections" extension (not part of the ODP
    # spec), and its chart round-trips through a generic axis label ("Value") that wasn't in the original
    "features.odp": {"expect": "ok", "skip_sections": True, "allowed_added": 2},
    "old_chart.pptx": {"expect": "ok", "note": "rebuilt as an editable chart"},
    # PowerPoint may refuse its own old-format file (Office file validation): then the message must say so
    "old_chart.ppt": {"expect": "ok_or_refused", "note": "rebuilt as an editable chart", "error": "safety check"},
    "long_120.pptx": {"expect": "ok"},
    "macros.pptm": {"expect": "ok", "note": "macros"},
    "protected.pptx": {"expect": "refused", "error": "password"},
    "damaged.pptx": {"expect": "refused", "error": "damaged"},
    "zipbomb.pptx": {"expect": "refused", "error": "unusually large"},
    "pdf_slides.pdf": {"expect": "ok"},
    "pdf_document.pdf": {"expect": "ok", "allowed_added": 1},
    "pdf_mixed.pdf": {"expect": "ok"},
    # default: no text layer, no OCR opt-in -- kept as a picture with no text (nothing to check against).
    # pdf_document.pdf and pdf_scanned.pdf have no slide-like page, so no title is ever extracted and a cover
    # is added with the file's own name as a stand-in title (like any deck with no title slide)
    "pdf_scanned.pdf": {"expect": "ok", "allowed_added": 1},
    "pdf_protected.pdf": {"expect": "refused", "error": "password"},
    "pdf_badtable.pdf": {"expect": "ok"},
    # a ruled table with a real header but a blank column on each side: must come out as one real column,
    # not three -- a blank gutter column kept as a column squeezed the real one narrower, until it overflowed
    "pdf_blankcols.pdf": {"expect": "ok"},
    # pages of very different sizes: the small page's picture must be cropped with that page's own scale
    "pdf_pagesizes.pdf": {"expect": "ok"},
    # Word: read as XML (structure, not geometry); the same document hand-written, saved by Word, and as .doc
    "word_report.docx": {"expect": "ok", "note": "tracked changes"},
    "word_report_word.docx": {"expect": "ok", "note": "tracked changes"},
    # Word 97-2003 can't hold a native chart: Word stores it as a picture, so it comes back as one
    "word_report.doc": {"expect": "ok", "note": "tracked changes"},
    "word_plain.docx": {"expect": "ok", "note": "no heading styles"},
    "word_protected.docx": {"expect": "refused", "error": "password"},
    "word_damaged.docx": {"expect": "refused", "error": "damaged"},
}

# phrases counted in the built deck's slides and notes, for the Word rules in hard_rules()
PROBES = ["SECRET NOTE", "draft budget", "Overview 2", "Callout: inventory is up", "Footnote 1: Figures are unaudited",
          "Check these numbers", "Pilot with two regions"]

# (deck filename, label, case) for cases that reuse a deck above under its own options and label
VARIANTS = [
    ("features.pptx", "features.pptx (translate to Spanish)",
     {"expect": "ok", "rewrite": {"tone": "Professional", "length": "Same length", "note": "",
                                  "language": "Spanish"}}),
    ("features.pptx", "features.pptx (keep cover picture)",
     {"expect": "ok", "keep_cover_picture": True, "want_cover_picture": True}),
    # AI_POLISH is on here (everywhere else in this file it's forced off, to keep those cases exact and
    # deterministic); the AI may or may not find a slide worth re-laying-out -- either is fine, the facts
    # check (if it runs) must still be clean and links/styles must still be placed
    ("features.pptx", "features.pptx (AI polish)", {"expect": "ok", "ai_polish": True}),
    # OCR opt-in: the scanned page's text (baked into the picture) must be read back and checked
    ("pdf_scanned.pdf", "pdf_scanned.pdf (OCR)", {"expect": "ok", "ocr_scanned": True, "allowed_added": 1}),
]

# (deck filenames, label, case) merged into one deck
MERGES = [
    (["features.pptx", "features_com.pptx"], "merge: features.pptx + features_com.pptx",
     {"expect": "ok", "allowed_added": 1, "min_sections": 2}),
    (["features.pptx", "features_com.pptx"], "merge: features.pptx + features_com.pptx (AI polish)",
     {"expect": "ok", "allowed_added": 1, "min_sections": 2, "ai_polish": True}),
    # a PDF and a PowerPoint combined into one deck -- plan_multi() must not care which is which
    (["features.pptx", "pdf_slides.pdf"], "merge: features.pptx + pdf_slides.pdf",
     {"expect": "ok", "allowed_added": 1, "min_sections": 2}),
    # a Word document first, then a deck: the Word file has no original slide pictures, so the deck's must still
    # line up with its own slides (the picture check compares each picture with its own original)
    (["word_report.docx", "features.pptx"], "merge: word_report.docx + features.pptx",
     {"expect": "ok", "allowed_added": 1, "min_sections": 2}),
    # two PDFs combined -- pdf_document.pdf has no title of its own (document-like), so its section divider
    # and the merged cover both get a stand-in title (the same pattern as the single-file pdf_document.pdf
    # case, plus one more for the combined cover)
    (["pdf_slides.pdf", "pdf_document.pdf"], "merge: pdf_slides.pdf + pdf_document.pdf",
     {"expect": "ok", "allowed_added": 2, "min_sections": 2}),
]


def run_one(graph, deck, template, opts):
    os.environ["AI_POLISH"] = "1" if opts.get("ai_polish") else "0"
    tid = str(uuid.uuid4())
    t0 = time.time()
    payload = {"mode": "ppt", "file": str(deck), "template": template, "out_dir": str(OUT)}
    if opts.get("rewrite"):
        payload["rewrite"] = opts["rewrite"]
    if opts.get("keep_cover_picture"):
        payload["keep_cover_picture"] = True
    if opts.get("ocr_scanned"):
        payload["ocr_scanned"] = True
    status, pay = step(graph, tid, payload)
    assert status == "paused", f"the conversion should stop for approval, it returned {status!r}"
    ans = {"editable": [int(k) for k in pay.get("editable") or {}]} if opts.get("editable") == "all" else {}
    status, r = step(graph, tid, ans, resume=True)
    assert status == "done", f"the conversion did not finish, it returned {status!r}"
    return _report(r, t0)


def run_merge(graph, decks, template, opts):
    os.environ["AI_POLISH"] = "1" if opts.get("ai_polish") else "0"
    tid = str(uuid.uuid4())
    t0 = time.time()
    status, _ = step(graph, tid, {"mode": "ppt", "files": [str(d) for d in decks], "template": template,
                                  "out_dir": str(OUT)})
    assert status == "paused", f"the merge should stop for approval, it returned {status!r}"
    status, r = step(graph, tid, {}, resume=True)
    assert status == "done", f"the merge did not finish, it returned {status!r}"
    return _report(r, t0)


def _report(r, t0=None):
    rep = r["convert"]["report"]
    pics, ocr = rep.get("pictures") or {}, rep.get("ocr") or {}
    items = " ".join(i["text"] for i in r["convert"]["source"]["items"])
    with zipfile.ZipFile(r["pptx"]) as z:
        names = z.namelist()
        xml = "".join(z.read(n).decode("utf-8", "ignore") for n in names if n.startswith("ppt/slides/slide"))
        notes = "".join(z.read(n).decode("utf-8", "ignore") for n in names if n.startswith("ppt/notesSlides/"))
        pres = z.read("ppt/presentation.xml").decode("utf-8", "ignore")
    return {
        "slides": r["slides"], "score": rep["score"], "kept": rep["kept"], "total": rep["total"],
        "missing": len(rep["missing"]), "added": len(rep["added"]), "hidden_changed": len(rep.get("hidden_changed") or []),
        "links": f"{rep.get('links_placed')}/{rep.get('links')}", "styles": f"{rep.get('styles_placed')}/{rep.get('styles')}",
        "footers": f"{rep.get('footers_placed')}/{rep.get('footers')}", "sections": rep.get("sections", 0),
        "pictures": f"{pics.get('passed', 0)}/{pics.get('checked', 0)}", "pictures_failed": len(pics.get("failed") or []),
        "ocr": f"{ocr.get('found', 0)}/{ocr.get('checked', 0)}", "qa_left": len(r["qa"]["remaining"]),
        "merged_cells": xml.count('gridSpan="') + xml.count('rowSpan="'), "alt_texts": xml.count(' descr="'),
        "native_tables": xml.count("<a:tbl>"),
        "native_charts": xml.count('uri="http://schemas.openxmlformats.org/drawingml/2006/chart"'),
        "probes": {k: (xml + notes).count(k) for k in PROBES if k in xml or k in notes},
        "macros_left": any("vbaProject" in n for n in names), "section_list": "p14:sectionLst" in pres or "sectionLst" in pres,
        "transitions": rep.get("transitions", 0), "videos_placed": rep.get("videos_placed", 0),
        "cover_picture": bool(rep.get("cover_picture")),
        "conv_mode": rep.get("mode", "exact"), "polished": rep.get("polished") or [],
        "items": items, "seconds": round(time.time() - t0) if t0 else 0,
        "detail": {"missing": rep["missing"][:5], "added": rep["added"][:5], "pictures_failed": (pics.get("failed") or [])[:5],
                   "ocr_not_found": (ocr.get("not_found") or [])[:5], "qa": r["qa"]["remaining"][:5]},
    }


def hard_rules(name, case, res):
    """Rules every run must meet, whatever the expected file says."""
    bad = []
    if case["expect"] == "ok_or_refused" and res.get("status") == "refused":
        return [] if case["error"].lower() in res.get("error", "").lower() else [f"wrong message: {res.get('error')[:120]}"]
    if case["expect"] == "refused":
        if res.get("status") != "refused":
            bad.append("should have been refused")
        elif case["error"].lower() not in res.get("error", "").lower():
            bad.append(f"refused with the wrong message: {res.get('error')[:120]}")
        return bad
    if res.get("status") != "ok":
        return [f"failed: {res.get('error', '')[:200]}"]
    allowed_added = case.get("allowed_added", 0)
    if res["missing"] or res["added"] > allowed_added:
        bad.append(f"{res['missing']} missing, {res['added']} added")
    if res["pictures_failed"]:
        bad.append(f"{res['pictures_failed']} pictures differ from the original")
    if res["hidden_changed"]:
        bad.append("hidden slides changed")
    # an AI rewrite/translate changes the wording, so links/styles (anchored to the original text) can't be
    # re-matched in the new words -- a known characteristic of that path, not a regression
    keys = ("footers",) if case.get("rewrite") else ("links", "styles", "footers")
    for key in keys:
        a, b = res[key].split("/")
        if a != b:
            bad.append(f"{key} {res[key]}")
    if case.get("note") and case["note"].lower() not in res["items"].lower():
        bad.append(f"report does not mention “{case['note']}”")
    if res["macros_left"]:
        bad.append("macro project still in the output")
    if case.get("min_sections") and res["sections"] < case["min_sections"]:
        bad.append("sections not kept")
    if case.get("want_cover_picture") and not res["cover_picture"]:
        bad.append("cover picture not kept")
    if case.get("ai_polish") and res["polished"]:
        # the AI's layout choice varies run to run, so the numbers are not compared with the expected file.
        # When it did change slides, the path that applies them still has to hold: the facts check above
        # already proves nothing was lost, and the run must say it was a polish and tell the user which
        # slides moved. tests/test_units.py drives the guard itself with a stubbed answer.
        if res["conv_mode"] != "polish":
            bad.append(f"{len(res['polished'])} slides polished but the report says mode {res['conv_mode']!r}")
        if "laid out" not in res["items"].lower() and "tightened" not in res["items"].lower():
            bad.append("slides were polished but the report does not say so")
    if name.startswith("features"):
        if res["sections"] < 2 and not case.get("skip_sections"):
            bad.append("sections not kept")
        if res["merged_cells"] < 2:
            bad.append("merged cells not kept")
        if res["alt_texts"] < 1:
            bad.append("alt text not kept")
        if res["transitions"] < 1:
            bad.append("slide transition not kept")
        if res["videos_placed"] < 1:
            bad.append("video not kept playable")
    if name == "pdf_mixed.pdf":
        # proves the table/picture/visual branching actually ran, not just "didn't crash"
        if res["native_tables"] < 1:
            bad.append("the ruled table (clean grid) was not kept as a native table")
        if int(res["pictures"].split("/")[1]) < 1:
            bad.append("no picture was pixel-checked (the photo page)")
        if int(res["ocr"].split("/")[1]) < 1:
            bad.append("no OCR check ran (the diagram's exact-picture text)")
    if name == "pdf_pagesizes.pdf":
        # the small page's diagram is cropped out of that page's render: if it were scaled by the deck
        # size (the big page) instead, the crop would miss the labels and OCR would stop finding them
        found, checked = (int(x) for x in res["ocr"].split("/"))
        if checked < 1:
            bad.append("no text was OCR-checked inside the small page's picture")
        elif found < checked:
            bad.append(f"text inside the small page's picture was not read back ({res['ocr']}): "
                       "the crop is probably scaled by the deck size, not that page's own size")
    if name.startswith("word_report"):
        probes = res.get("probes") or {}
        a, b = (int(x) for x in res["links"].split("/"))
        if b < 2:
            bad.append(f"links not read ({res['links']}): the relationship link and the HYPERLINK field")
        if res["native_tables"] < 1 or res["merged_cells"] < 2:
            bad.append("the table (with a vertical and a horizontal merge) was not rebuilt with its merges")
        if res["sections"] < 2:
            bad.append("Heading 1 did not become PowerPoint sections")
        if name.endswith(".docx") and res["native_charts"] < 1:
            bad.append("the chart was not rebuilt as a native chart from its data")
        for gone in ("SECRET NOTE", "draft budget", "Overview 2"):
            if probes.get(gone):
                bad.append(f"“{gone}” is in the deck (hidden text, a tracked deletion or the table of contents)")
        if probes.get("Callout: inventory is up") != 1:
            bad.append(f"the text box text appears {probes.get('Callout: inventory is up', 0)} times, not once "
                       "(its VML fallback copy must be skipped)")
        for kept in ("Footnote 1: Figures are unaudited", "Check these numbers"):
            if not probes.get(kept):
                bad.append(f"“{kept}” (a footnote / comment) is not in the speaker notes")
    if name == "pdf_badtable.pdf":
        # a ruled table with a blank header must fall back to an exact picture, not a broken native table
        if res["native_tables"] > 0:
            bad.append("a table with a blank header became a native table instead of falling back to a picture")
        if int(res["pictures"].split("/")[1]) < 1:
            bad.append("the bad-grid table was not kept as a picture")
    return bad


def main(args):
    save = "--save" in args
    only = [a for a in args if not a.startswith("--")]
    graph = make_graph(InMemorySaver())
    extra = json.loads((ROOT / "decks.json").read_text(encoding="utf-8")) if (ROOT / "decks.json").exists() else []
    jobs = [(DECKS / n, DEFAULT_TPL, c, n) for n, c in CASES.items()]
    jobs += [(DECKS / n, DEFAULT_TPL, c, label) for n, label, c in VARIANTS]
    jobs += [([DECKS / n for n in names], DEFAULT_TPL, c, label) for names, label, c in MERGES]
    for e in extra:  # {"file": ..., "templates": [...], "name": ...}
        for tpl in e.get("templates") or [DEFAULT_TPL]:
            if Path(e["file"]).exists() and Path(tpl).exists():
                jobs.append((Path(e["file"]), tpl, {"expect": "ok", **e.get("options", {})},
                             f"{e.get('name') or Path(e['file']).name} → {Path(tpl).name}"))
    if only:
        jobs = [j for j in jobs if any(o.lower() in j[3].lower() for o in only)]
    expected = json.loads((ROOT / "expected.json").read_text(encoding="utf-8")) if (ROOT / "expected.json").exists() else {}
    results, failed = {}, 0
    for deck, tpl, case, label in jobs:
        decks = deck if isinstance(deck, list) else [deck]
        missing_decks = [d for d in decks if not d.exists()]
        if missing_decks:
            print(f"SKIP {label}: {missing_decks[0]} not found (run tests/make_decks.py)")
            continue
        try:
            res = dict(run_merge(graph, decks, tpl, case) if isinstance(deck, list)
                       else run_one(graph, deck, tpl, case), status="ok")
        except Exception as e:
            res = {"status": "refused" if type(e).__name__ == "UploadError" else "error", "error": str(e)}
        bad = hard_rules(Path(label.split(" → ")[0]).name, case, res)
        old = expected.get(label)
        # the AI's own layout choice varies run to run (it may polish a different number of slides, or none);
        # the hard rules below already require a clean facts check whatever it decides, so skip the score-vs-
        # baseline comparison here rather than treat that natural variance as a regression
        if old and res.get("status") == "ok" and old.get("status") == "ok" and not case.get("ai_polish"):
            for key, worse in (("score", lambda a, b: a < b), ("qa_left", lambda a, b: a > b),
                               ("pictures_failed", lambda a, b: a > b)):
                if worse(res[key], old[key]):
                    bad.append(f"{key} got worse: {old[key]} → {res[key]}")
            fo, to = (int(x) for x in old["ocr"].split("/"))
            fn, tn = (int(x) for x in res["ocr"].split("/"))
            if to and tn and fn / tn < fo / to - 0.02:
                bad.append(f"OCR read back less: {old['ocr']} → {res['ocr']}")
        results[label] = {k: v for k, v in res.items() if k not in ("items",)}
        mark = "PASS" if not bad else "FAIL"
        failed += bool(bad)
        if res.get("status") == "ok":
            polish_note = f"  AI polished {len(res['polished'])}" if case.get("ai_polish") else ""
            print(f"{mark} {label:50} {res['slides']:4} slides  check {res['kept']}/{res['total']}  pictures "
                  f"{res['pictures']}  OCR {res['ocr']}  styles {res['styles']}  links {res['links']}  "
                  f"QA {res['qa_left']}{polish_note}  {res['seconds']}s")
        else:
            print(f"{mark} {label:50} {res['status']}: {res.get('error', '')[:110]}")
        for b in bad:
            print(f"      ✗ {b}")
        if bad and res.get("status") == "ok":
            print("      details:", json.dumps(res["detail"], ensure_ascii=False)[:600])
    (ROOT / "last_run.json").write_text(json.dumps(results, indent=2, ensure_ascii=False), encoding="utf-8")
    if save:
        merged = dict(expected, **results)
        (ROOT / "expected.json").write_text(json.dumps(merged, indent=2, ensure_ascii=False), encoding="utf-8")
        print("Saved as the new expected results (tests/expected.json).")
    print(f"\n{len(results) - failed} passed, {failed} failed")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
