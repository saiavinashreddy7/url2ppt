"""HTTP API for the PowerPoint/PDF/Word -> template converter (start with start_api.ps1, docs at /docs).

    POST /convert   multipart form:
        file            one PowerPoint, PDF or Word document (.pptx, .ppt, ..., .pdf, .docx, .doc, .rtf, .odt)
                                                                                       one of file/files
        files           several PowerPoints/PDFs/Word documents, combined into one deck  one of file/files
        template        a .pptx template                                              optional
                        (default: API_TEMPLATE in .env, else templates/template.pptx)
        editable        "none" (exact pictures, default) or "all" (diagrams/code as editable text)
        keep_cover_picture  "true" to keep the original's own cover picture (else the template's)
        ocr_scanned     "true" to read scanned PDF pages' text with OCR (else kept as a picture only)
        tone            AI rewrite tone, e.g. "Professional", "Friendly" (empty = word for word, no AI)
        length          "Same length" | "Shorter" | "More detail"                      (with tone)
        note            extra instruction for the AI rewrite                          (with tone)
        pdf             "true" to also save a PDF
      -> JSON: title, slides, report (checks), files (download links)
    GET /files/{name}   download a file made by /convert (only files in output/)
    GET /health         is it running, is PowerPoint/LibreOffice available

It listens on 127.0.0.1 only (this PC). Set API_KEY in .env to require the header "X-API-Key: <key>".
"""
import os, secrets, shutil, tempfile, uuid
from pathlib import Path

from dotenv import load_dotenv

load_dotenv()

from fastapi import FastAPI, File, Form, Header, HTTPException, UploadFile  # noqa: E402
from fastapi.responses import FileResponse  # noqa: E402

from url2ppt import cleanup, office  # noqa: E402
from url2ppt.graph import make_graph, step  # noqa: E402
from url2ppt.rewrite import LENGTHS, TONES  # noqa: E402
from url2ppt.security import UploadError, limit  # noqa: E402
from url2ppt.usage import RateLimitError  # noqa: E402

OUT = Path("output").resolve()
app = FastAPI(title="url2ppt converter", version="1.0",
              description="Convert a PowerPoint, PDF or Word document into your template, word for word or rewritten by AI "
                          "in a tone. Several files can be combined into one deck.")
graph = make_graph()
cleanup.run()


def _auth(key):
    want = os.getenv("API_KEY", "")
    if want and not secrets.compare_digest(key or "", want):
        raise HTTPException(401, "Missing or wrong X-API-Key header.")


def _save(upload, folder, max_mb, sub=None):
    # `sub` gives each upload of a merge its own folder: two files uploaded under the same name would
    # otherwise overwrite each other, silently converting one of them twice. The name itself is kept,
    # because a file with no title of its own is titled after it.
    name = Path(upload.filename or "upload.pptx").name
    if sub is not None:
        folder = folder / str(sub)
        folder.mkdir(parents=True, exist_ok=True)
    dst = folder / name
    size = 0
    with open(dst, "wb") as f:
        while chunk := upload.file.read(1 << 20):
            size += len(chunk)
            if size > max_mb * 1e6:
                raise HTTPException(413, f"File larger than {max_mb:.0f} MB (MAX_UPLOAD_MB in .env).")
            f.write(chunk)
    return dst


def _link(path):
    p = Path(path).resolve()
    return f"/files/{p.relative_to(OUT).as_posix()}" if p.is_relative_to(OUT) and p.exists() else None


@app.get("/health")
def health():
    return {"ok": True, "renderer": office.renderer_name() or None, "ocr": os.name == "nt"}


@app.post("/convert")
def convert(file: UploadFile | None = File(None), files: list[UploadFile] | None = File(None),
            template: UploadFile | None = File(None), editable: str = Form("none"),
            keep_cover_picture: bool = Form(False), ocr_scanned: bool = Form(False),
            tone: str = Form(""), length: str = Form("Same length"), note: str = Form(""), pdf: bool = Form(False),
            x_api_key: str | None = Header(None)):
    _auth(x_api_key)
    if tone and tone not in TONES:
        raise HTTPException(400, f"tone must be one of: {', '.join(TONES)}")
    if length not in LENGTHS:
        raise HTTPException(400, f"length must be one of: {', '.join(LENGTHS)}")
    uploads = [u for u in ([file] if file else []) + (files or []) if u and u.filename]
    if not uploads:
        raise HTTPException(400, "Provide a file to convert (or several, as files, to combine into one deck).")
    max_files = limit("MAX_MERGE_FILES", "50")
    if len(uploads) > max_files:
        raise HTTPException(413, f"{len(uploads)} files; the limit is {max_files:.0f} (MAX_MERGE_FILES in .env).")
    work = Path(tempfile.mkdtemp(prefix="u2p_api_"))
    try:
        decks = [_save(u, work, limit("MAX_UPLOAD_MB", "200"), sub=i) for i, u in enumerate(uploads)]
        tpl = os.getenv("API_TEMPLATE", "templates/template.pptx")
        if template is not None and template.filename:
            tpl = str(_save(template, work, 100))
            if not tpl.lower().endswith(".pptx"):
                raise HTTPException(400, "The template must be a .pptx file.")
        tid = str(uuid.uuid4())
        rw = {"tone": tone, "length": length, "note": note} if tone else None
        source = {"file": str(decks[0])} if len(decks) == 1 else {"files": [str(d) for d in decks]}
        status, payload = step(graph, tid, {"mode": "ppt", **source, "template": tpl, "rewrite": rw,
                                            "out_dir": str(OUT), "keep_cover_picture": keep_cover_picture,
                                            "ocr_scanned": ocr_scanned})
        if status == "done":        # the route finished without asking for approval: nothing to resume
            r = payload
        elif status != "paused":
            raise HTTPException(500, f"The conversion returned an unexpected state: {status!r}.")
        else:
            answer = {}
            if editable == "all":
                answer["editable"] = [int(k) for k in (payload.get("editable") or {})]
            status, r = step(graph, tid, answer, resume=True)
            if status != "done":
                raise HTTPException(500, f"The conversion did not finish (state {status!r}).")
        out_files = {"pptx": _link(r["pptx"])}
        if pdf and office.renderer_name():
            out_files["pdf"] = _link(office.to_pdf(r["pptx"], Path(r["pptx"]).with_suffix(".pdf")))
        rep = (r.get("convert") or {}).get("report") or {}
        return {"title": r["title"], "slides": r["slides"], "version": r.get("version"),
                "report": {k: rep.get(k) for k in ("mode", "score", "kept", "total", "missing", "added", "as_picture",
                                                   "links", "links_placed", "styles", "styles_placed", "sections",
                                                   "pictures", "ocr", "tone")},
                "visual_check": {"problems_left": (r.get("qa") or {}).get("remaining", [])},
                "outline_eval": r.get("outline_eval"),
                "notes": ((r.get("convert") or {}).get("source") or {}).get("items", []), "files": out_files}
    except UploadError as e:
        raise HTTPException(400, str(e))
    except RateLimitError as e:
        raise HTTPException(429, str(e))
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(500, f"{type(e).__name__}: {str(e)[:500]}")
    finally:
        shutil.rmtree(work, ignore_errors=True)


@app.get("/files/{name:path}")
def files(name: str, x_api_key: str | None = Header(None)):
    _auth(x_api_key)
    p = (OUT / name).resolve()
    if not p.is_relative_to(OUT) or not p.is_file():
        raise HTTPException(404, "No such file.")
    return FileResponse(p, filename=p.name)
