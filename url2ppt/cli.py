"""Command line: runs the same LangGraph flow as the UI and accepts the suggestions at each pause.

  python -m url2ppt.cli <youtube-url> [--slides N] [--no-screenshots] [--template path]
  python -m url2ppt.cli --text notes.txt [--title "..."] [--images a.png b.png] [--slides N]
  python -m url2ppt.cli <youtube-url> --outline outline.json    (no LLM, no graph)
  python -m url2ppt.cli --deck notes.pptx [--template path] [--editable all]
  python -m url2ppt.cli --deck report.pdf [--ocr-scanned] [--keep-cover-picture]
  python -m url2ppt.cli --deck report.docx [--template path]        (a Word document: its headings make the slides)
  python -m url2ppt.cli --merge a.pptx b.pdf c.docx [--template path]   (combined into one deck)
  python -m url2ppt.cli --deck notes.pdf --rewrite-tone Professional [--rewrite-length Shorter] [--rewrite-note "..."]
"""
import argparse, json, uuid
from pathlib import Path
from dotenv import load_dotenv

load_dotenv()
from .graph import make_graph, step  # noqa: E402
from .pipeline import run  # noqa: E402

p = argparse.ArgumentParser()
p.add_argument("url", nargs="?")
p.add_argument("--text", help="a .txt file to turn into a deck instead of a URL")
p.add_argument("--title", default="")
p.add_argument("--images", nargs="*", default=[])
p.add_argument("--template", default="templates/template.pptx")
p.add_argument("--no-screenshots", action="store_true")
p.add_argument("--slides", type=int, help="number of slides (default: the suggestion)")
p.add_argument("--outline", help="use an existing outline.json instead of calling an LLM")
p.add_argument("--deck", help="a PowerPoint, PDF or Word document to convert into --template, instead of a URL "
                              "or --text")
p.add_argument("--merge", nargs="+", help="several PowerPoints/PDFs/Word documents to combine into one deck in "
                                          "--template")
p.add_argument("--editable", choices=["none", "all"], default="none",
               help="with --deck/--merge: copy diagrams/code as pictures (default) or as editable text")
p.add_argument("--keep-cover-picture", action="store_true",
               help="with --deck/--merge: keep the original's own cover picture instead of the template's")
p.add_argument("--ocr-scanned", action="store_true",
               help="with --deck/--merge: read scanned PDF pages' text with OCR instead of keeping them as a picture only")
p.add_argument("--rewrite-tone", default="", help="with --deck/--merge: AI rewrite tone (empty = word for word, no AI)")
p.add_argument("--rewrite-length", default="Same length", help="with --rewrite-tone: Same length | Shorter | More detail")
p.add_argument("--rewrite-note", default="", help="with --rewrite-tone: extra instruction for the AI rewrite")
a = p.parse_args()

if a.outline:
    res = run(a.url, a.template, screenshots=not a.no_screenshots, max_slides=a.slides or 12, outline_path=a.outline)
elif a.deck or a.merge:
    if a.deck and a.merge:
        p.error("give --deck or --merge, not both")
    inputs = {"mode": "ppt", "template": a.template, "keep_cover_picture": a.keep_cover_picture,
              "ocr_scanned": a.ocr_scanned,
              "rewrite": {"tone": a.rewrite_tone, "length": a.rewrite_length, "note": a.rewrite_note}
                         if a.rewrite_tone else None}
    inputs.update({"files": a.merge} if a.merge else {"file": a.deck})
    g, tid = make_graph(), str(uuid.uuid4())
    status, data = step(g, tid, inputs, progress=print)
    while status == "paused":  # "approve": accept the plan as it is (or make diagrams/code editable)
        answer = {"editable": [int(k) for k in (data.get("editable") or {})]} if a.editable == "all" else {}
        status, data = step(g, tid, answer, progress=print, resume=True)
    res = data
else:
    if a.text:
        text = Path(a.text).read_text(encoding="utf-8")
        from .pipeline import recommend_slides_text
        inputs = {"mode": "text", "title": a.title, "text": text, "images": a.images, "auto_place": True,
                  "max_slides": a.slides or recommend_slides_text(text), "template": a.template}
    elif a.url:
        inputs = {"mode": "video", "url": a.url, "screenshots": not a.no_screenshots, "template": a.template}
    else:
        p.error("give a URL, --text file, --deck or --merge")
    g, tid = make_graph(), str(uuid.uuid4())
    status, data = step(g, tid, inputs, progress=print)
    while status == "paused":  # accept the suggestion at each pause
        answer = (a.slides or data["suggested"]) if data["step"] == "confirm_slides" else {"placement": data["placement"]}
        status, data = step(g, tid, answer, progress=print, resume=True)
    res = data
print(json.dumps({k: res[k] for k in ("pptx", "slides", "title")}, indent=2))
