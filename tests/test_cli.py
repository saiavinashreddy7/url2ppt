"""Tests for url2ppt/cli.py (the command line). Run after changing cli.py:

    .venv\\Scripts\\python tests\\test_cli.py

Runs the CLI as a real subprocess, the way a user does. Each run uses its own temporary working
folder, so the decks it builds land in <temp>/output and never in the project's own output/.
"""
import io, json, os, shutil, subprocess, sys, tempfile, traceback, zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
PROJECT = ROOT.parent
sys.path.insert(0, str(PROJECT))

DECKS = ROOT / "decks"
TPL = PROJECT / "templates" / "template.pptx"
SLIDES_PDF = DECKS / "pdf_slides.pdf"
DOC_PDF = DECKS / "pdf_document.pdf"
SCANNED_PDF = DECKS / "pdf_scanned.pdf"
WORD_DOC = DECKS / "word_report.docx"

results = []


def run_cli(*args, cwd):
    """The CLI in its own working folder. Returns (exit code, stdout, stderr)."""
    store = Path(tempfile.mkdtemp(prefix="u2p_clitest_"))   # never the real run store or usage log
    env = dict(os.environ, PYTHONPATH=str(PROJECT), PYTHONIOENCODING="utf-8", AI_POLISH="0",
               RUNS_DB=str(store / "runs.sqlite"), USAGE_DB=str(store / "usage.db"), CLEANUP_DAYS="0")
    p = subprocess.run([sys.executable, "-m", "url2ppt.cli", *args], cwd=str(cwd), env=env,
                       capture_output=True, text=True, timeout=600)
    return p.returncode, p.stdout, p.stderr


def result_json(stdout):
    """The {pptx, slides, title} block the CLI prints last."""
    start = stdout.rfind("{")
    assert start >= 0, f"no JSON in output: {stdout[-400:]}"
    return json.loads(stdout[start:])


def deck_xml(cwd, pptx):
    path = (Path(cwd) / pptx) if not Path(pptx).is_absolute() else Path(pptx)
    with zipfile.ZipFile(path) as z:
        return "".join(z.read(n).decode("utf-8", "ignore")
                       for n in z.namelist() if n.startswith("ppt/slides/slide"))


def check(name, fn):
    work = Path(tempfile.mkdtemp(prefix="u2p_clitest_"))
    try:
        fn(work)
        results.append((True, name, ""))
        print(f"PASS {name}")
    except Exception as e:
        detail = f"{type(e).__name__}: {e}"
        results.append((False, name, detail))
        print(f"FAIL {name}\n     {detail}")
        if os.getenv("TEST_CLI_TRACE"):
            traceback.print_exc()
    finally:
        shutil.rmtree(work, ignore_errors=True)


# ---------- argument handling (no conversion, fast) ----------
def deck_and_merge_conflict(work):
    code, out, err = run_cli("--deck", str(SLIDES_PDF), "--merge", str(SLIDES_PDF), str(DOC_PDF), cwd=work)
    assert code != 0, f"should have refused, exit {code}"
    assert "not both" in (out + err), (out + err)[-300:]


def nothing_to_do(work):
    code, out, err = run_cli(cwd=work)
    assert code != 0, f"should have refused, exit {code}"
    assert "--deck" in (out + err), (out + err)[-300:]


def rejects_unknown_editable(work):
    code, out, err = run_cli("--deck", str(SLIDES_PDF), "--editable", "sometimes", cwd=work)
    assert code != 0, f"should have refused, exit {code}"
    assert "editable" in (out + err).lower(), (out + err)[-300:]


# ---------- real conversions (slow) ----------
def converts_a_pdf(work):
    code, out, err = run_cli("--deck", str(SLIDES_PDF), "--template", str(TPL), cwd=work)
    assert code == 0, f"exit {code}: {(out + err)[-500:]}"
    got = result_json(out)
    assert got["slides"] > 0, got
    assert got["title"], got
    assert (Path(work) / got["pptx"]).exists(), f"{got['pptx']} not written under {work}"
    assert not list((PROJECT / "output").glob("Our_Quarterly_Results*")), \
        "the CLI wrote into the project's own output/ instead of its working folder"


def merges_keeping_every_file(work):
    """Both files must reach the deck -- a slide count alone can't prove that, so check the words."""
    code, out, err = run_cli("--merge", str(SLIDES_PDF), str(DOC_PDF), "--template", str(TPL), cwd=work)
    assert code == 0, f"exit {code}: {(out + err)[-500:]}"
    xml = deck_xml(work, result_json(out)["pptx"])
    for phrase, source in (("Quarterly", SLIDES_PDF.name), ("Operations Review", DOC_PDF.name)):
        assert phrase in xml, f"nothing from {source} in the merged deck (looked for '{phrase}')"


def converts_a_word_document(work):
    code, out, err = run_cli("--deck", str(WORD_DOC), "--template", str(TPL), cwd=work)
    assert code == 0, f"exit {code}: {(out + err)[-500:]}"
    got = result_json(out)
    assert got["title"] == "Annual Operations Report", got
    xml = deck_xml(work, got["pptx"])
    for phrase in ("Pilot with two regions", "Combined total"):
        assert phrase in xml, f"'{phrase}' from the Word document is not in the deck"


def ocr_scanned_flag_reaches_the_pipeline(work):
    code, out, err = run_cli("--deck", str(SCANNED_PDF), "--template", str(TPL), "--ocr-scanned", cwd=work)
    assert code == 0, f"exit {code}: {(out + err)[-500:]}"
    sidecar = Path(work) / result_json(out)["pptx"].replace(".pptx", ".convert.json")
    notes = json.dumps(json.loads(sidecar.read_text(encoding="utf-8")).get("source", {}).get("items", []))
    assert "OCR" in notes, f"--ocr-scanned did not reach the pipeline; notes: {notes[:300]}"


def main():
    for name, fn in (("--deck with --merge is refused", deck_and_merge_conflict),
                     ("no input is refused", nothing_to_do),
                     ("--editable only takes none/all", rejects_unknown_editable),
                     ("--deck converts a PDF", converts_a_pdf),
                     ("--merge keeps every file", merges_keeping_every_file),
                     ("--deck converts a Word document", converts_a_word_document),
                     ("--ocr-scanned reaches the pipeline", ocr_scanned_flag_reaches_the_pipeline)):
        check(name, fn)
    failed = [r for r in results if not r[0]]
    print(f"\n{len(results) - len(failed)} passed, {len(failed)} failed")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
