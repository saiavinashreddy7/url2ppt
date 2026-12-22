"""Tests for api.py (the HTTP API). Run after changing api.py:

    .venv\\Scripts\\python tests\\test_api.py

Covers the API's own contract -- what it accepts, what it refuses, and that its form fields really
reach the pipeline -- not the conversion itself (tests/regress.py covers that). Conversions are the
slow part, so only the cases that need a real one run one.

Output goes to a temporary folder, never to the project's own output/.
"""
import io, os, shutil, sys, tempfile, traceback, zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parent))

from dotenv import load_dotenv  # noqa: E402

load_dotenv(ROOT.parent / ".env")
os.environ["AI_POLISH"] = "0"  # deterministic and fast: this file tests the API, not the AI
# never write to the real run store or usage log: graph.py reads RUNS_DB when it is imported, and the
# conversion sweeps old runs when it finishes
_STORE = Path(tempfile.mkdtemp(prefix="u2p_apitest_"))
os.environ["RUNS_DB"] = str(_STORE / "runs.sqlite")
os.environ["USAGE_DB"] = str(_STORE / "usage.db")
os.environ["CLEANUP_DAYS"] = "0"

from fastapi.testclient import TestClient  # noqa: E402

import api  # noqa: E402

DECKS = ROOT / "decks"
TPL = str(ROOT.parent / "templates" / "template.pptx")
SLIDES_PDF = DECKS / "pdf_slides.pdf"
DOC_PDF = DECKS / "pdf_document.pdf"
WORD_DOC = DECKS / "word_report.docx"

results = []


def check(name, fn):
    try:
        fn()
        results.append((True, name, ""))
        print(f"PASS {name}")
    except Exception as e:
        detail = f"{type(e).__name__}: {e}"
        results.append((False, name, detail))
        print(f"FAIL {name}\n     {detail}")
        if os.getenv("TEST_API_TRACE"):
            traceback.print_exc()


def upload(path, name=None):
    return (name or Path(path).name, io.BytesIO(Path(path).read_bytes()), "application/pdf")


def main():
    work = Path(tempfile.mkdtemp(prefix="u2p_apitest_"))
    api.OUT = work / "output"          # keep every file this test makes out of the project's output/
    api.OUT.mkdir(parents=True)
    os.environ["API_TEMPLATE"] = TPL
    os.environ.pop("API_KEY", None)
    client = TestClient(api.app)

    # ---------- no conversion needed (fast) ----------
    def health():
        r = client.get("/health")
        assert r.status_code == 200, r.status_code
        assert r.json()["ok"] is True

    def no_file():
        r = client.post("/convert", data={})
        assert r.status_code == 400, r.status_code
        assert "file" in r.json()["detail"].lower()

    def bad_tone():
        r = client.post("/convert", files={"file": upload(SLIDES_PDF)}, data={"tone": "Grumpy"})
        assert r.status_code == 400, r.status_code
        assert "tone" in r.json()["detail"].lower()

    def bad_length():
        r = client.post("/convert", files={"file": upload(SLIDES_PDF)}, data={"length": "Medium-ish"})
        assert r.status_code == 400, r.status_code
        assert "length" in r.json()["detail"].lower()

    def too_many_files():
        limit = int(float(os.getenv("MAX_MERGE_FILES", "50")))
        many = [("files", upload(SLIDES_PDF, f"d{i}.pdf")) for i in range(limit + 1)]
        r = client.post("/convert", files=many)
        assert r.status_code == 413, r.status_code
        assert "MAX_MERGE_FILES" in r.json()["detail"]

    def template_must_be_pptx():
        r = client.post("/convert", files={"file": upload(SLIDES_PDF),
                                           "template": ("notes.txt", io.BytesIO(b"not a template"), "text/plain")})
        assert r.status_code == 400, r.status_code
        assert "pptx" in r.json()["detail"].lower()

    def api_key_required_when_set():
        os.environ["API_KEY"] = "s3cret"
        try:
            assert client.get("/health").status_code == 200, "health must stay open"
            r = client.post("/convert", files={"file": upload(SLIDES_PDF)})
            assert r.status_code == 401, r.status_code
            r = client.get("/files/anything", headers={"X-API-Key": "wrong"})
            assert r.status_code == 401, r.status_code
            r = client.get("/files/nope.pptx", headers={"X-API-Key": "s3cret"})
            assert r.status_code == 404, f"right key should get past auth, got {r.status_code}"
        finally:
            os.environ.pop("API_KEY", None)

    def files_endpoint_refuses_traversal():
        (api.OUT / "inside.txt").write_text("ok", encoding="utf-8")
        assert client.get("/files/inside.txt").status_code == 200
        for attempt in ("../../../../Windows/win.ini", "..%2f..%2f.env", "/etc/passwd"):
            r = client.get(f"/files/{attempt}")
            assert r.status_code == 404, f"{attempt} -> {r.status_code}"

    # ---------- these run a real conversion (slow) ----------
    def single_pdf():
        r = client.post("/convert", files={"file": upload(SLIDES_PDF)})
        assert r.status_code == 200, r.text[:300]
        body = r.json()
        assert body["slides"] > 0, body
        assert body["files"]["pptx"].startswith("/files/"), body["files"]
        assert body["report"]["score"] is not None, body["report"]

    def merge_keeps_every_file():
        """Two files uploaded under the SAME name must both be converted, not one of them twice.

        Checked by looking for wording unique to each source inside the built deck: a slide count
        can't tell "both files" from "one file converted twice" (it is larger either way).
        """
        r = client.post("/convert", files=[("files", upload(SLIDES_PDF, "deck.pdf")),
                                           ("files", upload(DOC_PDF, "deck.pdf"))])
        assert r.status_code == 200, r.text[:300]
        deck = client.get(r.json()["files"]["pptx"])
        assert deck.status_code == 200, deck.status_code
        with zipfile.ZipFile(io.BytesIO(deck.content)) as z:
            xml = "".join(z.read(n).decode("utf-8", "ignore")
                          for n in z.namelist() if n.startswith("ppt/slides/slide"))
        for phrase, source in (("Quarterly", "pdf_slides.pdf"), ("Operations Review", "pdf_document.pdf")):
            assert phrase in xml, f"nothing from {source} is in the merged deck (looked for '{phrase}')"

    def single_word():
        """A Word document converts, and its words (cover title, a numbered list item) are in the deck."""
        r = client.post("/convert", files={"file": upload(WORD_DOC)})
        assert r.status_code == 200, r.text[:300]
        deck = client.get(r.json()["files"]["pptx"])
        with zipfile.ZipFile(io.BytesIO(deck.content)) as z:
            xml = "".join(z.read(n).decode("utf-8", "ignore")
                          for n in z.namelist() if n.startswith("ppt/slides/slide"))
        for phrase in ("Annual Operations Report", "Pilot with two regions", "Region"):
            assert phrase in xml, f"'{phrase}' from the Word document is not in the deck"
        assert r.json()["report"]["missing"] == [], r.json()["report"]["missing"]

    def protected_word_refused():
        r = client.post("/convert", files={"file": upload(DECKS / "word_protected.docx")})
        assert r.status_code == 400, (r.status_code, r.text[:200])
        assert "password" in r.json()["detail"].lower(), r.json()

    def ocr_scanned_reaches_the_pipeline():
        scanned = DECKS / "pdf_scanned.pdf"
        off = client.post("/convert", files={"file": upload(scanned)}).json()
        on = client.post("/convert", files={"file": upload(scanned)}, data={"ocr_scanned": "true"}).json()
        notes = " ".join(n["text"] for n in on.get("notes", []))
        assert "OCR" in notes, f"ocr_scanned=true did not reach the pipeline; notes: {notes[:200]}"
        assert "OCR" not in " ".join(n["text"] for n in off.get("notes", [])), \
            "scanned page was OCR'd even though ocr_scanned was off"

    try:
        for name, fn in (("health", health), ("no file -> 400", no_file), ("bad tone -> 400", bad_tone),
                         ("bad length -> 400", bad_length), ("too many files -> 413", too_many_files),
                         ("template must be .pptx", template_must_be_pptx),
                         ("API_KEY enforced when set", api_key_required_when_set),
                         ("/files refuses traversal", files_endpoint_refuses_traversal),
                         ("convert one PDF", single_pdf),
                         ("convert a Word document", single_word),
                         ("password-protected Word document -> 400", protected_word_refused),
                         ("merge keeps every file (same name)", merge_keeps_every_file),
                         ("ocr_scanned reaches the pipeline", ocr_scanned_reaches_the_pipeline)):
            check(name, fn)
    finally:
        shutil.rmtree(work, ignore_errors=True)

    failed = [r for r in results if not r[0]]
    print(f"\n{len(results) - len(failed)} passed, {len(failed)} failed")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
