# URL to PPT: Project Plan, Architecture and Output

This file is the full picture of the project: the goal, the plan, how it is built, what the
Streamlit page shows, everything that is used, and what is left to do.
For day-to-day setup and running, see [README.md](README.md) (it also has the exhaustive
file-by-file and package-by-package tables; this file stays at the architecture level).

---

## 1. Goal

| Input | Output |
| --- | --- |
| A YouTube link | Transcript, resources (chapters/links), screenshots, and a deck built in your template |
| Pasted text or a transcript | A deck built in your template, with your own pictures placed in it |
| An existing PowerPoint, PDF or Word document | The same deck, **converted into your template word for word** (no AI), with a check that proves nothing was lost or added -- or several files combined into one deck |

Every path ends the same way: a **PowerPoint built inside the user's own template**, checked
visually, with previews, versions, and an optional AI layout polish / tone rewrite.

Rules the project still follows:

- **Free tools only.** No paid API is required (AI calls use free-tier LLM providers).
- **The user only gives a URL, text, or a file.** Everything else is automatic.
- **Runs on the user's own PC.** Nothing is sent anywhere except to the chosen free LLM (and only
  for the video/text path, or an opt-in rewrite/polish -- converting a file word for word uses no AI).

---

## 2. Decisions made

| Question | Decision | Why |
| --- | --- | --- |
| Interface | **Streamlit**, plus a small **FastAPI** HTTP API and a **CLI** for scripting | One page for interactive use; the API/CLI cover automation without duplicating the pipeline |
| Automation tools (Make.com, n8n, Dify) | **Tried and removed** | They only started the same Python code, added tunnels and time limits, and gave no benefit |
| LLM | **Free hosted models (Gemini, Groq, OpenRouter)**, with Ollama as a local option | Fast and free. Local Ollama works but took about 9 minutes per video |
| Long videos | **Shrink the transcript, then one LLM call** | Many small calls were too slow and hit rate limits |
| Template | **Build inside any uploaded .pptx** | The deck keeps the template's layouts, fonts and colours |
| DRM-protected video | **Not bypassed** | Breaks the platform's terms. Legitimate alternatives are in section 9 |
| Converting an existing deck | **Word for word, no AI, by default** | A deterministic read + the nothing-lost check can prove nothing was dropped/changed -- something impossible to prove once an LLM has touched the wording. AI (polish, then optional rewrite) is layered on *after* this step, never instead of it |
| PDF input library | **pdfplumber + pypdfium2** (both permissive licences), never **PyMuPDF/fitz** | PyMuPDF is AGPL, which the project avoids for production use; pdfplumber (MIT) reads text/tables/links, pypdfium2 (BSD/PDFium) renders pages for pictures and exact-picture crops |
| Word input | **Read the .docx XML directly** (lxml + zipfile), not python-docx; Word itself only for old `.doc`/`.rtf`/`.odt` | No new dependency; the raw XML is needed anyway for what python-docx doesn't expose (numbering, style inheritance, fields that span paragraphs, tracked changes, text-box fallback copies). A `.docx` is never opened in Word, so nothing in it can run |
| Word document → slides | **Headings make the slides** (top level = sections), not pages | A document has structure but no slides; page breaks fall mid-thought. Cutting a section at every table/chart/picture and at numbered-list boundaries keeps the document's own reading order on slides |
| Workflow engine | **LangGraph** | Built-in state persistence (SQLite checkpointer) so a paused run survives an app restart, and a conditional repair loop for the visual check |

---

## 3. Architecture

Every run goes through **one LangGraph workflow** (`url2ppt/graph.py`), whichever of the four
input kinds it started from:

```
                              ┌───────────── app.py (Streamlit) / api.py / cli.py ─────────────┐
                              │   upload or URL or text  →  step(graph, ...)  →  result/pause   │
                              └──────────────────────────────┬──────────────────────────────────┘
                                                              │
                                                       START → route
          ┌───────────────┬───────────────────┬──────────────┴──────────────┬─────────────────┐
          ▼               ▼                   ▼                             ▼                  ▼
       video:          text:               edit:                         ppt:            (edit of a
      analyze ──►   plan_text         outline of a              convert (word for word)   converted deck)
  confirm_slides     (pause)         finished deck                      │
     (pause)             │                 │                            ▼
          │               \               /                    polish (AI: better slide
     plan_video            \             /                      type; AI_POLISH=0 skips)
          │                 ▼           ▼                               │
          │               place_pictures / approve                      ▼
          │                    │                              [rewrite: AI in a tone]  (optional)
          └────────────────────┼──────────────────────────────────────  │
                                ▼                                       ▼
                           approve (pause)                          approve (pause)
                                │                                       │
                           build_text / build_video               build_text
                                │                                       │
                                └───────────────┬───────────────────────┘
                                                 ▼
                                   check ←→ repair (PowerPoint-measured visual check,
                                                 │    auto-fixed, at most MAX_REPAIR_ATTEMPTS times)
                                                 ▼
                                                qa  (previews, kept as output/versions/<name>/vNNN)
```

**Converting a file** (`ppt` route) reads the upload exactly (`pptread.py` for PowerPoint,
`pdfread.py` for PDF, `docxread.py` for Word -- all three produce the same shape so everything
downstream is unaware which one was used), applies AI polish automatically (unless disabled), applies an AI rewrite only if asked
for a tone, then builds, checks visually, and runs the **nothing-lost check** plus a **picture/OCR
check** of every exact picture. `convert.plan_multi()` merges any mix of PowerPoint, PDF and Word files
into one deck with no special-casing -- it just calls `plan()` once per file.

### Step by step (YouTube video)

1. **Read the URL.** yt-dlp fetches the title, duration, chapters and description.
2. **Get the transcript.** Captions are downloaded first. If there are none, the video is
   downloaded and transcribed locally with Whisper.
3. **Collect resources.** Links in the description and the chapter list.
4. **Write the outline.** The transcript is shrunk to fit the model (chapter openings, or
   evenly spaced samples). One call to the free LLM returns JSON: title, subtitle, slides
   (section, title, bullets, takeaway, screenshot timestamp, speaker notes) and resources.
5. **Take screenshots.** The video is downloaded at up to 720p and ffmpeg grabs one frame
   per chosen timestamp.
6. **Build the PowerPoint.** The template's first slide becomes the title slide, its sample
   slides are removed, and content slides are added using the template's own layouts.
7. **Save and show.** Files go to `output/`, and the page displays them.

### Step by step (converting a PowerPoint, PDF or Word document)

1. **Security check** (`security.py`): size, password-protection, damage, zip bombs, slide/page
   limits, macros stripped -- before anything is opened.
2. **Read exactly**: `pptread.read_deck()`, `pdfread.read_pdf()` or `docxread.read_docx()` into one
   common shape (title, sections, slides, each with blocks/paragraphs/tables/charts/pictures/visuals/notes).
   A PDF's pages are auto-detected as slide-shaped or document-shaped; a region that can't be
   turned into text confidently becomes an exact picture, with its text still recorded and checked.
   A Word document's headings make the sections and slides; its charts are rebuilt from their data.
3. **Plan** (`convert.plan()`): map to the target template's slide types, split long text/tables,
   build exact pictures, pick a cover.
4. **AI polish** (optional, on by default): a better slide type for already-converted content,
   without changing its words.
5. **AI rewrite** (optional, only if a tone was chosen): titles/bullets/notes rewritten in that
   tone; tables, charts, code and exact pictures are never touched.
6. **Review** (pause): per-slide edits, "make editable" toggle for exact pictures, font mapping.
7. **Build, visual check, nothing-lost check, picture + OCR check, save as the next version.**

---

## 4. What the Streamlit page shows

### Sidebar (options)

| Control | Purpose |
| --- | --- |
| Take screenshots | Turn frames on or off (video mode). Off is faster |
| Max slides | 4 to 20 |
| Free LLM provider | Gemini, Groq, OpenRouter or Ollama. Providers without a key in `.env` are marked, and **keys are never shown on the page** |
| PPT template | Upload any .pptx, with a **Template check** compatibility report |
| Usage today | AI call log, cost estimate, **Provider limits** |
| Brand rules | Logo, fonts, accent colour, tone, words to avoid/replace |
| Previous results / Unfinished runs | Reopen any earlier or paused run |

### Main area (tabs)

| Tab | What it does |
| --- | --- |
| YouTube link | Paste a link (with your own pictures, placed automatically or by hand) |
| Paste transcript / text | Turn pasted text into a deck |
| PowerPoint/PDF/Word → my template | Upload one file, or several to merge; review screen; **1. Read** then **2. Build in my template** |
| 📚 Convert many at once | Several files (any mix of PowerPoint/PDF/Word), combined or kept separate, no review step, one zip |

### Result (after a build)

| Item | Details |
| --- | --- |
| **Version** list | Restore any earlier build of the same deck |
| Visual check report | Overflow/overlap problems found and auto-fixed |
| **Nothing-lost report** (converted decks) | What matched, what's missing/added, slide numbers |
| **Edit slides and rebuild** | Change slide content and rebuild without re-reading the source |
| Preview / Slides / Pictures / Source / Resources tabs | Side-by-side original vs. new, outline view, placed pictures, transcript/resources |

---

## 5. Everything used

See **README.md → "What is used"** and **"What each file does"** for the exhaustive,
kept-up-to-date tables (every package and every module). In short:

| Area | Tool |
| --- | --- |
| Workflow | LangGraph (state persistence, conditional repair loop) |
| Video | yt-dlp, youtube-transcript-api, faster-whisper, ffmpeg (via imageio-ffmpeg) |
| AI calls | A free LLM through the `openai` SDK (Gemini default, Groq/OpenRouter/Ollama as alternatives), answers checked against Pydantic schemas |
| PowerPoint | python-pptx (build/read), PowerPoint or LibreOffice via COM/`soffice` (visual check, old-format conversion, PDF export) |
| PDF input | pdfplumber (text/tables/links) + pypdfium2 (page rendering) -- never PyMuPDF (AGPL) |
| Word input | lxml + zipfile on the .docx XML; Word via COM (`word.ps1`) or LibreOffice for old `.doc`/`.rtf`/`.odt` |
| OCR | Windows' built-in OCR, or Tesseract (pytesseract) elsewhere -- for exact-picture text checks and opt-in scanned-PDF reading |
| AI polish / rewrite | `polish.py` (on by default, layout only) / `rewrite.py` (opt-in, tone/length) |
| UI / API / CLI | Streamlit (`app.py`) / FastAPI (`api.py`) / argparse (`url2ppt/cli.py`) |
| Security | `security.py` (upload checks), `moderation.py` (best-effort content check for text/video input) |

### Settings (`.env`) -- see README.md → "Settings" for the full list; the essentials:

```
LLM_PROVIDER=gemini
GEMINI_API_KEY=...
GROQ_API_KEY=...
OPENROUTER_API_KEY=...
LLM_MODEL=              # optional override (default per provider is a small/free-tier model)
AI_POLISH=1              # 0 disables the automatic layout-polish pass
WHISPER_MODEL=base       # tiny | base | small
API_KEY=                 # optional: require X-API-Key on api.py
```

---

## 6. Project layout

```
url2ppt/
  app.py                 Streamlit UI
  api.py                 FastAPI HTTP API (PowerPoint/PDF/Word conversion, merge)
  README.md               setup and how to run (the exhaustive reference)
  PROJECT_PLAN.md          this file (architecture level)
  requirements.txt
  .env / .env.example      settings and keys (never share .env)
  templates/template.pptx  default template
  url2ppt/
    graph.py              LangGraph workflow: steps, pauses, repair loop
    pipeline.py           the steps: analyze, plan, apply edits, build, save, reopen
    schema.py             Pydantic models shared across the pipeline
    outline.py            all AI calls (outline, repair, captions, polish/rewrite prompts' model plumbing)
    extract.py            yt-dlp, transcript, Whisper, resources, screenshots
    tools.py               optional AI tools: fetch a linked page, search the web (public addresses only)
    pptread.py / pdfread.py / docxread.py   read an existing PowerPoint / PDF / Word document into one common shape
    embedded.py            old-format (binary) embedded chart reading
    convert.py             plan a read deck into the target template; the nothing-lost check
    pptgen.py              builds the deck in the template
    polish.py / rewrite.py  AI layout polish (default on) / AI tone rewrite (opt-in)
    qa.py                  visual check (PowerPoint-measured), auto-fixes, previews
    verify.py              picture check + OCR check of exact pictures
    security.py            upload validation (PowerPoint, PDF and Word)
    moderation.py           best-effort content check (text/video input)
    brand.py               brand rules: logo, fonts, accent colour, words
    template_check.py      template compatibility report
    usage.py               AI call log, cost estimate, rate limits
    cleanup.py              old temp files / unfinished runs
    cli.py                 command line: video, text, or --deck/--merge for PowerPoint/PDF/Word
    office.py / office.ps1 / render.ps1 / ocr.ps1   PowerPoint/LibreOffice/Windows-OCR automation
  output/                 .pptx + .outline/.transcript/.resources/.qa/.convert.json, versions/, previews/
  tests/                  fixtures (tests/decks/), make_decks.py, regress.py, expected.json,
                          test_units.py (the guards, no network), test_routes.py (text/video/edit),
                          test_api.py (the HTTP API), test_cli.py (the command line)
```

---

## 7. Status

| Area | State |
| --- | --- |
| YouTube: transcript, resources, screenshots, deck | **Works** |
| Paste text/transcript → deck | **Works** |
| PowerPoint → template conversion | **Works**, with the nothing-lost + picture/OCR checks |
| Word → template conversion | **Works** (shipped this phase): headings → sections/slides, lists, merged tables, charts rebuilt from data, pictures, links, formatting, code, footnotes/comments to notes; `.doc`/`.rtf`/`.odt` via Word; tracked changes, hidden text, TOC and headers/footers handled and reported |
| PDF → template conversion | **Works**: slide-like/document-like auto-detect, tables/text/links as real content, figures/diagrams/charts/scanned pages as exact pictures, OCR opt-in |
| Merging several files (any mix of PowerPoint/PDF/Word) | **Works**, in the UI, the API and the CLI; each file's original slide pictures stay lined up with its own slides |
| AI layout polish | **Works**, on by default, per-slide fact-preservation guard |
| AI tone rewrite | **Works**, opt-in, with a facts check instead of the word-for-word check |
| `api.py` / `cli.py` parity with `app.py` | **At parity** (PDF, Word, merge, `keep_cover_picture`, `ocr_scanned` all reachable from all three entry points) |
| Regression suite | 39 cases in `tests/regress.py`, all green (`tests/expected.json` is the saved baseline) |
| Tests of the guards and the other routes | `tests/test_units.py` (21 cases: polish guard, OCR comparison, content check, web-address guard, rate limits, upload checks, template report, cleanup, table preview) and `tests/test_routes.py` (5: text, edit, video) |
| Groq and OpenRouter | Wired in, lightly tested |
| Whisper fallback (no captions) | Wired in, lightly tested |
| Docker / containerization | **Not built** (deliberately deferred -- see section 9) |
| Background task queue (Celery/etc.) for the API | **Not built** (deliberately deferred -- `api.py` uses in-process threads today, fine for one instance) |

---

## 8. Known limits

- **Screenshot timing is a guess** from the transcript, so a frame can show the wrong thing.
- **Template fit:** text can overflow a text box when there are many long bullets. Unusual
  templates may need small changes in `pptgen.py` (the visual check auto-fixes most overflow).
- **Free model limits:** rate limits and busy periods (a 503 means try again). Model names change;
  the default (`gemini-3.5-flash-lite`) is the smallest/cheapest tier -- the sidebar's **Model**
  box (or `LLM_MODEL` in `.env`) picks a stronger one, at the cost of speed and free-tier headroom.
- **PDF reading order is geometric** (see `pdfread.py`'s module docstring): an unusual layout (text
  wrapped around a figure, a sidebar between the columns) can be ordered differently than a human
  would read it. Nothing is dropped -- the nothing-lost check covers it either way -- but the
  sequence of bullets may not match the page.
- **Word: no side-by-side original.** A document has no slides to render, so the original-vs-new view
  and the pixel picture check don't apply to a Word file (its pictures are copied as they are; the
  nothing-lost check covers the text). Shapes drawn directly in Word (not text boxes) keep only their
  text; equations keep their text without layout.
- **AI polish/rewrite act one slide at a time.** There is no cross-slide pass (narrative flow,
  de-duplication between slides, deck-wide tone consistency beyond the per-slide rewrite prompt).
- **Slides shown inside a video** are not read as slides, only as screenshots.
- **Text kept as a picture is counted as kept** by `convert.check()` without being read back; the OCR
  check in `verify.py` is what actually confirms it, and OCR misses roughly 7% of picture text on a
  dense deck (`html_course.pptx` reads back 478 of 512). A failed OCR read is reported, not fatal.
- **A web page other than YouTube is read as plain text** (`tools.page_text`): headings, tables and
  pictures on the page are not kept, and a page behind a login, built only by scripts, or served as a
  PDF cannot be read at all -- it says so and asks for the text or the file instead.
- **The content check only knows English** (`moderation.py`). Spacing, hyphens, accents, look-alike
  letters and digit-for-letter tricks are normalised away, but the same request in another language
  is not recognised. It also runs only on pasted text and video transcripts, not on an uploaded
  PowerPoint, PDF or Word file: those are the user's own documents, copied word for word rather than
  generated, and checking them would refuse legitimate business material.
- **The web-address guard cannot stop DNS rebinding** (`tools.py` says so in its docstring): the
  address is resolved and checked immediately before the request, but a name that resolves to a
  public address and then to a private one would need the connection pinned to the checked address.

---

## 9. Plan: what comes next

| Priority | Item | Why |
| --- | --- | --- |
| 1 | **Version control and CI** | The project is not a git repository and nothing runs the suites automatically. `regress.py` takes about ten minutes, so it is only ever run by hand; `test_units.py` takes seconds and would be the one to run on every commit |
| 2 | **Docker image** | Would need to target the LibreOffice-only path (no PowerPoint COM, no Windows OCR) since those need a real Windows+Office host -- a design call deliberately deferred, not yet started |
| 3 | **A background task queue for `api.py`** (Celery/Redis or similar) | `/convert` runs the whole conversion inside the request: a 176-slide deck holds the connection open for about 100 seconds with no progress and no way to cancel. A queue would also let several API workers run |
| 4 | **Better screenshot choice** (scene-change detection) | Frames that match the slide topic |
| 5 | **Optional Claude (Anthropic API) provider** | Better slide quality for users willing to use a paid API key |
| 6 | **Model fallback** | A 429 or 404 from the chosen model fails the run instead of dropping to another working model |
| 7 | **Cross-slide AI pass** (optional) | Narrative flow / de-duplication across slides, not just per-slide layout -- a new capability, not a gap in today's design |
| 8 | **A size cap on `output/`** | Finished decks and their version history grow without limit (`cleanup.py` deliberately never touches them) |

---

## 10. Security and responsible use

- `.env` holds API keys. Keep it private and out of git. Keys are never displayed in the page.
- Every upload (PowerPoint, PDF or Word) is checked by `security.py` before it is opened: size limits,
  password-protection, damage, zip bombs, slide/page-count limits; macros are stripped; a PDF's
  JavaScript or attachments are reported, never run or carried over. A `.docx` is read as XML with
  entity expansion and network access off, never opened in Word; an old `.doc`/`.rtf`/`.odt` is opened
  by Word with macros disabled, alerts off and a dummy password (so it can't block on a prompt).
- Pasted text/transcripts get a best-effort content check (`moderation.py`) before an outline is
  written from them.
- `api.py` listens on `127.0.0.1` only; set `API_KEY` in `.env` to require the `X-API-Key` header.
- DRM protection is **not** bypassed. Use only content you have the right to use, for your own study.
