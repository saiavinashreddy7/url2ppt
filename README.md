# URL to PPT

Give it a **YouTube link, any other web page, pasted text or a transcript, or an existing PowerPoint, PDF or
Word document** and it produces:

- the **transcript** (with timestamps),
- the **resources** (chapters and links from the description),
- **screenshots** taken from the video,
- a **PowerPoint** built in your own template, checked visually, with previews,
- and you can **review and edit** every slide (before and after the build), add your own pictures,
  go back to **earlier versions**, and apply your **brand rules** (logo, fonts, colour, words).
- An existing PowerPoint, PDF or Word document is **converted into your template word for word** (no AI),
  with a check that proves nothing was lost or added. Tables, text and links come across as real text; figures,
  diagrams, charts and scanned pages come across as an exact picture, with their text kept and checked
  separately. A Word document's headings make the slides, and its charts are rebuilt from their own data.

Everything runs on free tools and free AI models. You only supply the link or the text.

---

## Contents

1. [How it works](#how-it-works)
2. [What is used](#what-is-used)
3. [What each file does](#what-each-file-does)
4. [Setup (one time)](#setup-one-time)
5. [Settings (`.env`)](#settings-env)
6. [How to run](#how-to-run)
7. [Your own pictures in a YouTube deck](#your-own-pictures-in-a-youtube-deck)
8. [Paste a transcript or text](#paste-a-transcript-or-text)
9. [Convert a PowerPoint, PDF or Word document into your template](#convert-a-powerpoint-pdf-or-word-document-into-your-template)
10. [Slide types and design rules](#slide-types-and-design-rules)
11. [Quality checks](#quality-checks)
12. [Versions, provider limits and brand rules](#versions-provider-limits-and-brand-rules)
13. [Usage, cost and rate limits](#usage-cost-and-rate-limits)
14. [Output files](#output-files)
15. [Template notes](#template-notes)
16. [Troubleshooting](#troubleshooting)
17. [Security](#security)
18. [API (convert without the UI)](#api-convert-without-the-ui)
19. [Tests](#tests)

**Product plan (what is planned, not built yet)**

20. [Product vision](#product-vision)
21. [Target architecture](#target-architecture)
22. [User journey and UI sketches](#user-journey-and-ui-sketches)
23. [Interaction rules](#interaction-rules)
24. [Accounts, teams and plans](#accounts-teams-and-plans)
25. [Roadmap](#roadmap)
26. [Success measures and risks](#success-measures-and-risks)

---

## How it works

Every run goes through one **LangGraph** workflow (`url2ppt/graph.py`). It calls the ordinary
functions in `pipeline.py`, `extract.py`, `outline.py`, `pptgen.py` and `qa.py`, and decides the
order, the pauses for your choices, the check-and-repair loop and the visual check.

```
          ┌─ YouTube ─► analyze ─► confirm_slides (pause) ─► plan_video ─┐
START ─► route ─ text ──► plan_text ───────────────────────────────────────┤
          └─ edit ────► (outline of a finished deck) ──────────────────────┤
                                                                           ▼
                                                  check ◄──► repair (max 2)
                                                    │
     ┌──────────────────────┬───────────────────────┼──────────────────────────┐
     ▼ YouTube              ▼ YouTube + your        ▼ text                     ▼ edit
build_video            place_pictures          place_pictures            approve (pause)
     │                      ▼                       ▼                          │
     │                 approve (pause)          approve (pause)                │
     │                      ▼                       ▼                          ▼
     │                 build_video              build_text ◄────────────────────┘
     ▼                      ▼                       ▼
     └────────────────────► qa: visual check, fixes, previews, save version vNNN ─► END

          ┌─ PowerPoint ─► convert (word for word, no AI) ─► approve (pause) ─► build_text ─► qa ─► END
START ─► route
          └─ edit of a converted deck ─────────────────────► approve (pause) ─► build_text ─► qa ─► END
```

| Step | What it does |
| --- | --- |
| `analyze` | Video info (yt-dlp), captions, chapters, links, and a suggested slide count |
| `confirm_slides` | **Pause.** You confirm or change the slide count |
| `plan_video` / `plan_text` | Whisper if a video has no captions, then the LLM writes the outline (validated with Pydantic) |
| `check` | Content check without the LLM: titles, bullet count and length, table size, chart size, quote length |
| `repair` | The LLM rewrites only the slides with problems, then they are checked again (`MAX_REPAIR_ATTEMPTS`) |
| `place_pictures` | Suggests a slide for each of your pictures (llava + matching, or upload order). YouTube runs come here only when you uploaded pictures |
| `approve` | **Pause.** The review screen: edit, regenerate, reorder or drop slides, place pictures |
| `build_video` / `build_text` | Screenshots (video), the deck in your template, side files in `output/` |
| `convert` | PowerPoint path only: reads every slide of your deck (`pptread.py`) and maps it to slides for the template (`convert.py`). No AI, so no `check`/`repair` |
| `qa` | PowerPoint opens the saved deck, every text box is measured, overflowing text is shrunk, a brand logo that touches text is moved, previews are exported, and the deck is saved as the next version |

A run is refused before it starts when a rate limit is reached, and every AI call is logged
with the provider's own quota (`usage.py`). Brand rules (`brand.py`) are added to the AI prompts,
checked in `check`, and applied to the deck in `build_*`. Each run has its own id; its state is kept between pauses by LangGraph's in-memory
checkpointer (paused runs are lost when the app restarts; finished decks are not).

Two ways to start it, both using the same graph:

| Way | File | Use it for |
| --- | --- | --- |
| **Streamlit UI** | `app.py` | Normal use: YouTube link, pasted text or a PowerPoint to convert, review screen, previews, edit and rebuild |
| **Command line** | `url2ppt/cli.py` | Scripting. Accepts the suggestion at every pause |

---

## What is used

| Part | Tool |
| --- | --- |
| Workflow (steps, pauses, repair loop) | [LangGraph](https://github.com/langchain-ai/langgraph) (free, MIT licence, runs locally) |
| Checking AI answers | Pydantic models (`schema.py`); invalid answers are sent back to the model with the error |
| Video info, captions, download | [yt-dlp](https://github.com/yt-dlp/yt-dlp) |
| Transcript fallback (YouTube) | youtube-transcript-api |
| Speech-to-text when no captions | faster-whisper (local, free) |
| Screenshots | ffmpeg, bundled via imageio-ffmpeg |
| Slide outline, repair, regenerate, picture matching | A free LLM through the `openai` SDK: Gemini, Groq, OpenRouter or Ollama |
| Picture descriptions | llava in Ollama (local), through the same `openai` SDK |
| PowerPoint | python-pptx: text, native tables and native charts in your template |
| Visual check and previews | Microsoft PowerPoint through COM (`render.ps1`); an estimate when PowerPoint is missing |
| Converting a PowerPoint | python-pptx and lxml read it; PowerPoint through COM (`office.ps1`) opens old `.ppt` files and makes exact pictures of diagrams |
| Converting a PDF | pdfplumber (MIT, text/tables/links) and pypdfium2 (BSD/PDFium, page rendering); never PyMuPDF/fitz (AGPL) |
| Converting a Word document | Read directly as XML with lxml (no extra library, nothing run); old `.doc`/`.rtf`/`.odt` are saved as `.docx` by Word (`word.ps1`, macros disabled) or LibreOffice first |
| Scanned-PDF-page OCR | Windows' built-in OCR, or Tesseract via pytesseract elsewhere -- opt-in, off by default |
| AI layout polish (optional, on by default) | The same free LLM, picks a better slide type (table/two-column/quote) for already-converted content without changing its words |
| Content moderation | `moderation.py`: a best-effort check of pasted text/transcripts before an outline is written (not PowerPoint/PDF conversion) |
| Usage log and rate limits | SQLite (built into Python), file `output/usage.db` |
| Picture sizes | Pillow |
| UI | Streamlit (+ pandas for the editable tables) |
| Settings | python-dotenv (reads `.env`) |

`xxhash` is pinned to 4.0.2 in `requirements.txt`: on this PC, Windows Smart App Control blocks
the 4.1.0 file that LangGraph pulls in.

---

## What each file does

```
url2ppt/
├── app.py                    Streamlit UI
├── start_app.ps1             Starts the UI at http://localhost:8502
├── requirements.txt          Python packages to install
├── .env / .env.example       Settings and API keys (never share .env)
├── templates/template.pptx   Default PowerPoint template
├── brand/                    Brand rules and logo (made when you save brand rules)
├── url2ppt/
│   ├── graph.py              LangGraph workflow: steps, pauses, repair loop, visual check
│   ├── pipeline.py           The steps: analyze, plan, apply edits, place pictures, build, save, reopen
│   ├── schema.py             Pydantic models for slides, tables, charts, outlines, picture matches
│   ├── outline.py            AI calls: outline, check and repair, regenerate one slide, captions, matching
│   ├── pptgen.py             Builds the deck in the template: 6 slide types, agenda, fitting text and pictures
│   ├── qa.py                 Visual check of the saved deck, automatic fixes, previews
│   ├── render.ps1            Opens the deck in PowerPoint to measure text and export slide images
│   ├── pptread.py            Reads an existing PowerPoint exactly: text, levels, tables, charts, pictures, notes
│   ├── pdfread.py            Reads an uploaded PDF into the same shape pptread.py produces (text/tables/links as
│   │                         real text; figures, diagrams, charts, scanned pages as exact pictures)
│   ├── docxread.py           Reads an uploaded Word document into the same shape (headings → slides and sections,
│   │                         lists, tables, charts from their data, pictures, links, footnotes, comments)
│   ├── convert.py            PowerPoint/PDF/Word → your template: slide mapping, splitting, exact pictures, nothing-lost check
│   ├── office.py / office.ps1 PowerPoint (or LibreOffice) helper: .ppt → .pptx, slide pictures, PDF; one job at a time
│   ├── word.ps1              Word helper: an old .doc/.rtf/.odt saved as .docx (macros disabled, no password prompt)
│   ├── security.py           Upload checks: size, password, damage, zip bombs, slide/page limit, macros removed/noted
│   ├── embedded.py           Reads charts embedded as Excel/Graph objects (old .ppt files) as real chart data
│   ├── verify.py             Picture check and Windows OCR check of exact pictures (and of scanned PDF pages)
│   ├── ocr.ps1               Windows OCR (built into Windows, no download)
│   ├── polish.py             Optional AI pass (on by default): a better slide type for already-converted content,
│   │                         without changing its words
│   ├── rewrite.py            Optional AI rewrite of a converted deck in a tone (Professional, Friendly, ...)
│   ├── moderation.py         Best-effort content check before an outline is written from text/transcript
│   ├── cleanup.py            Removes old temporary files and old unfinished runs
│   ├── template_check.py     Template compatibility report
│   ├── usage.py              AI call log, cost estimate, rate limits, provider quotas (SQLite)
│   ├── brand.py              Brand rules: logo, fonts, accent colour, tone, words to avoid
│   ├── extract.py            yt-dlp, transcript, Whisper, resources, screenshots
│   ├── tools.py              Optional tools the outline AI may call: fetch a linked page, search the web
│   │                         (Tavily). Only public http(s) addresses, every redirect re-checked
│   └── cli.py                Command line entry point (video, text, or --deck/--merge for PowerPoint/PDF/Word)
├── output/
│   ├── <title>.pptx / .outline.json / .transcript.json / .resources.json / .qa.json / .convert.json
│   ├── previews/<title>/     Slide images from the visual check
│   ├── previews/<title>__original/  Slides of a converted original (side-by-side view)
│   ├── screenshots/<title>/  Video frames used in the slides
│   ├── pictures/<title>/     Your uploaded pictures, as placed in the deck
│   ├── versions/<title>/vNNN/ Every build of a deck (deck, pictures, previews)
│   ├── templates/            Uploaded templates (kept so a deck can be rebuilt later)
│   ├── usage.db              AI call and run log
│   └── runs.sqlite           Unfinished runs (resume them from the sidebar after a restart)
├── api.py / start_api.ps1    HTTP API for conversions (http://127.0.0.1:8503)
└── tests/                    Test decks and the four test files (regress, units, routes, api/cli)
```

| File | Details |
| --- | --- |
| `app.py` | Sidebar: screenshots, LLM provider (keys only from `.env`), template upload with **Template check**, **Usage today** (with **Provider limits**), **Brand rules**, **Previous results** (each entry has a 🗑
to delete it -- and what it made -- for good, with a confirm step first). Tabs: YouTube link (with your own pictures), Paste transcript / text and PowerPoint → my template. Review screen (sub-points by indenting 2 spaces, numbered lists). For converted decks: nothing-lost report and original next to new in Preview. Result: **Version** list with restore, visual check report, **Edit slides and rebuild**, tabs Preview, Slides, Pictures, Source, Resources. |
| `url2ppt/graph.py` | `make_graph()` builds the workflow; `step(graph, run_id, value, resume=...)` starts or resumes a run and returns `("paused", question)` or `("done", result)`. |
| `url2ppt/pipeline.py` | `analyze`, `plan_video`, `build_video`, `plan_text`, `plan_ppt`, `suggest_placement`, `apply_edits`, `build_text`, `check_deck`; `load_result()` and `edit_inputs()` reopen a finished deck; `save_version`, `list_versions`, `restore_version`. |
| `url2ppt/outline.py` | Provider presets, logged calls, Pydantic-checked JSON with retries, outline prompts with the design rules, `regenerate_slide`, `check_outline` / `repair_outline`, `caption_images` / `match_images`, `ping()` (reads a provider's limits); a provider's "limit reached" is raised as `ProviderLimitError`. |
| `url2ppt/pptgen.py` | `build_ppt()` fills the template; `template_frame()` finds the free area of a template (clear of its footer bars, lines and logos); `layout_support()` says which layout each slide type uses. |
| `url2ppt/pptread.py` | `read_deck()`: every slide's title, text blocks (level, numbering, links), tables, charts (type, categories, values), pictures (crop applied), diagrams to copy as pictures, notes, hidden flag. `deck_text()`: all text of a built deck, for the check. |
| `url2ppt/pdfread.py` | `read_pdf()`: the same shape as `read_deck()`, built from pdfplumber words/tables/links and a pypdfium2 render of each page; auto-detects slide-like vs. document-like pages and scanned pages (OCR opt-in). |
| `url2ppt/docxread.py` | `read_docx()`: the same shape as `read_deck()`, read from the document's own structure: heading levels make sections and slides, a Title paragraph the cover; a section is cut into parts at every table, chart and picture to keep the document's order, and wherever a numbered list starts or ends. |
| `url2ppt/convert.py` | `plan()`: cover, slide types (bullets, two columns, section, table, chart), takeaway lines, splitting long text/tables, picture montage, exact pictures; `finish()`: links and cover notes back; `check()`: the nothing-lost check. Dispatches to `pptread.read_deck()`, `pdfread.read_pdf()` or `docxread.read_docx()` by file extension. |
| `url2ppt/polish.py` | `polish_outline()`: asks the AI whether a plain-text slide fits a different type (two-column, table, quote) better. Words may be dropped and reordered, never added: the AI's version is thrown away unless it keeps every number and key term, adds none of either, uses no word that was not already on the slide (compared by stem, so reduce/reduced/reduction count as one word, while a synonym does not), and has exactly the same negations — so "revenue rose 12%" cannot come back as "revenue fell 12%", which carries identical numbers and terms. Slides with links or styling must also keep their wording exactly. A rejected slide keeps the exact conversion and the reason is reported. On by default (`AI_POLISH=0` to turn off). |
| `url2ppt/qa.py` | `check_and_fix()`: measure (PowerPoint via `render.ps1`, or an estimate), fix overflow and logo position, export previews. |
| `url2ppt/template_check.py` | `check_template()`: the sidebar's compatibility report. |
| `url2ppt/usage.py` | Call log, run limits, cost estimate, provider quotas (`provider_status`, `describe`). |
| `url2ppt/brand.py` | `load` / `save` the rules, `prompt_rules`, `apply_replacements`, `find_banned`, `apply()` (theme fonts and colour, logo), `font_warnings`. |
| `url2ppt/tools.py` | `fetch_url()` and `web_search()`, offered to the outline AI only when **web search** is on for a run. The AI picks the address and its input includes untrusted text, so only public http(s) addresses are allowed (private, loopback, link-local and cloud-metadata ranges are refused), every redirect hop is re-checked, the body is read with a byte cap, and the result is wrapped in a "treat as data" notice. |
| `url2ppt/cli.py` | `python -m url2ppt.cli <url>` or `--text notes.txt [--images a.png b.png]`. |

---

## Setup (one time)

1. Install **Python 3.11 or newer**.
2. In PowerShell, from the project folder:

   ```powershell
   python -m venv .venv
   ```

   ```powershell
   .\.venv\Scripts\python -m pip install -r requirements.txt
   ```

   If your C: drive is short on space, point pip's temp files at another drive first:

   ```powershell
   $env:TEMP="E:\tmp\t"; $env:TMP="E:\tmp\t"; $env:PIP_CACHE_DIR="E:\tmp\pipcache"
   ```

3. Create your settings file:

   ```powershell
   Copy-Item .env.example .env
   ```

4. Get a **free Gemini API key** at <https://aistudio.google.com> and paste it into `.env`:

   ```
   LLM_PROVIDER=gemini
   GEMINI_API_KEY=your-key-here
   ```

5. Put your PowerPoint template at `templates/template.pptx`.

> Tip: always run tools as `.\.venv\Scripts\python -m <tool>`. Some Windows policies block
> `pip.exe` and similar launchers, but `python -m` works.

---

## Settings (`.env`)

| Variable | Meaning | Default |
| --- | --- | --- |
| `LLM_PROVIDER` | `gemini`, `groq`, `openrouter` or `ollama` (the sidebar can change it per session) | `gemini` |
| `GEMINI_API_KEY` / `GROQ_API_KEY` / `OPENROUTER_API_KEY` | Free key for the chosen provider | empty |
| `LLM_MODEL` | Override the model name (or pick one in the sidebar's **Model** box) | provider preset |
| `LLM_BASE_URL` | Override the API address (any OpenAI-compatible server) | provider preset |
| `LLM_MAX_INPUT_CHARS` | How much transcript text is sent to the LLM | `60000` (`9000` for ollama) |
| `WHISPER_MODEL` | `tiny`, `base` or `small` (used only when there are no captions) | `base` |
| `VISION_MODEL` | Ollama vision model that describes uploaded pictures | `llava` |
| `MAX_REPAIR_ATTEMPTS` | How many times the graph may rewrite slides that are too long | `2` |
| `MAX_RUNS_PER_HOUR` / `MAX_RUNS_PER_DAY` | New decks allowed per hour / day (`0` = no limit) | `20` / `100` |
| `MAX_LLM_CALLS_PER_MINUTE` | AI calls per minute; extra calls wait (`0` = no limit) | `20` |
| `PRICE_<PROVIDER>_IN` / `_OUT` | US$ per 1M tokens, for the cost estimate (e.g. `PRICE_GROQ_IN`) | `0` |
| `QA_RENDERER` | `auto` (PowerPoint when installed) or `estimate` (never opens PowerPoint) | `auto` |
| `USAGE_DB` | Where the usage log is stored | `output/usage.db` |
| `QUOTA_<PROVIDER>_PER_DAY` / `_PER_MINUTE` | A provider's published free-tier request limits, for providers that do not report them (Gemini) | not set |
| `QA_TIMEOUT` | Seconds the PowerPoint check may take | `180` |
| `BRAND_DIR` | Folder for the brand rules and logo | `brand` |
| `MAX_UPLOAD_MB` | Largest PowerPoint accepted | `200` |
| `MAX_UNZIPPED_MB` / `MAX_ZIP_PARTS` | Safety limits on what a .pptx may unpack to (zip bombs are refused) | `2000` / `20000` |
| `MAX_SLIDES` | Most slides in one PowerPoint | `1000` |
| `MAX_PICTURE_MEGAPIXELS` | Largest picture opened | `180` |
| `CONVERT_TABLE_ROWS` | Table rows per slide before a table continues on the next slide | `8` |
| `CONVERT_MIN_PT` | Smallest text size before text continues on the next slide | `18` |
| `VERIFY_PICTURES` / `VERIFY_OCR` | Picture check and OCR check after a conversion (`0` = off) | `1` / `1` |
| `OFFICE_QUEUE_WAIT` | Seconds a job waits for PowerPoint while another job uses it | `900` |
| `SOFFICE_PATH` | LibreOffice `soffice.exe`, used when PowerPoint is not installed | found automatically |
| `CLEANUP_DAYS` | Temporary files and unfinished runs older than this are removed | `2` |
| `RUNS_DB` | Where unfinished runs are stored | `output/runs.sqlite` |
| `API_KEY` | When set, the API needs the header `X-API-Key` with this value | not set |
| `API_PORT` / `API_TEMPLATE` | API port and its default template | `8503` / `templates/template.pptx` |

### LLM providers

| `LLM_PROVIDER` | Key variable | Default model | Notes |
| --- | --- | --- | --- |
| `gemini` | `GEMINI_API_KEY` | `gemini-3.5-flash-lite` | Fast, recommended |
| `groq` | `GROQ_API_KEY` | `openai/gpt-oss-120b` | Fast, free tier |
| `openrouter` | `OPENROUTER_API_KEY` | `meta-llama/llama-3.3-70b-instruct:free` | Uses `:free` models |
| `ollama` | none | `llama3.2` | Runs on your PC. Free and offline, but slow: about 9 minutes for a one-hour video |

Model names change over time, so if you get a 404 error, check the provider's current
model list and set `LLM_MODEL`.

---

## How to run

Complete [Setup (one time)](#setup-one-time) first. Then open PowerShell in the project
folder and start the app:

```powershell
.\start_app.ps1
```

The script starts Streamlit on your computer at <http://127.0.0.1:8502>. Keep the PowerShell
window open while you use the app; press **Ctrl+C** in that window to stop it. If port 8502
is already in use, stop the other process using it before starting the app.

### Use the UI

Open <http://127.0.0.1:8502> in your browser. In **YouTube link**, enter a video URL and click
**Analyze video** (optionally upload your own pictures first), review the suggested slide count,
then click **OK, generate the deck** (with pictures, the review screen opens first). To
make a deck from notes or a transcript instead, use **Paste transcript / text**, enter the
content, click **1. Plan slides**, review the slides, and click **2. Build the deck**. When
the build finishes, use **Download PowerPoint** to save the `.pptx` file. Generated files
and supporting data are also saved in `output/`.

To run Streamlit directly instead of using the startup script:

```powershell
.\.venv\Scripts\python -m streamlit run app.py --server.port 8502
```

### Command line

Run commands from the project folder. For a YouTube video:
```powershell
.\.venv\Scripts\python -m url2ppt.cli "https://www.youtube.com/watch?v=VIDEO_ID" --slides 10
```

For a text file:

```powershell
.\.venv\Scripts\python -m url2ppt.cli --text notes.txt --title "My presentation" --slides 10
```

The CLI accepts the suggested choices automatically, prints the resulting PowerPoint path
and slide count, and saves the deck and supporting files in `output/`. Add
`--no-screenshots` to skip downloading video screenshots, or `--template path\to\file.pptx`
to use a different template.

| Option | Meaning | Default |
| --- | --- | --- |
| `--slides N` | Number of content slides | Suggested count |
| `--no-screenshots` | Skip the video download and screenshots (faster) | off |
| `--template path\to\file.pptx` | Use a different template | `templates/template.pptx` |
| `--outline outline.json` | Use an existing outline instead of generating one with an LLM | none |
| `--text notes.txt` | Create a deck from a text file instead of a video | none |
| `--title "Title"` | Set the title when using `--text` | inferred |
| `--images a.png b.png` | Include pictures when using `--text` | none |

For `--outline`, also provide the video URL as the positional argument.

**Converting a PowerPoint, PDF or Word document from the command line:**

```powershell
.\.venv\Scripts\python -m url2ppt.cli --deck report.pdf --template path\to\file.pptx
.\.venv\Scripts\python -m url2ppt.cli --deck report.docx --template path\to\file.pptx
.\.venv\Scripts\python -m url2ppt.cli --merge a.pptx b.pdf c.docx --template path\to\file.pptx
```

| Option | Meaning | Default |
| --- | --- | --- |
| `--deck path` | A single PowerPoint, PDF or Word document to convert | -- |
| `--merge path path ...` | Several PowerPoints/PDFs/Word documents, combined into one deck (give `--deck` or `--merge`, not both) | -- |
| `--editable none\|all` | Copy diagrams/code as pictures, or as editable text | `none` |
| `--keep-cover-picture` | Keep the original's own cover picture instead of the template's | off |
| `--ocr-scanned` | Read scanned PDF pages' text with OCR instead of keeping them as a picture only | off |
| `--rewrite-tone "Professional"` | AI rewrite tone (empty = word for word, no AI) | empty |
| `--rewrite-length "Shorter"` | With `--rewrite-tone`: `Same length` \| `Shorter` \| `More detail` | `Same length` |
| `--rewrite-note "..."` | With `--rewrite-tone`: extra instruction for the AI rewrite | empty |

---

## Your own pictures in a YouTube deck

In the **YouTube link** tab you can upload your own pictures under the link (optional), and tick
**Suggest a slide for each picture with llava** to have them matched to topics. After you confirm the
slide count, the review screen opens so you choose the slide for each picture (and can edit slides).
On a slide with your picture, your picture is used instead of the video screenshot; every other slide
keeps its screenshot. Pictures are resized to fit without stretching or cropping. Without pictures,
a YouTube run goes straight to the build as before.

---

## Paste a transcript or text

1. Open the **Paste transcript / text** tab and paste any transcript, notes or article.
   You can also paste a **plain web address** on its own (anything that is not a YouTube video): the page
   is fetched and its readable text is used as the transcript, so the deck is made from what the page
   actually says. If the page cannot be read (login wall, a PDF, scripts only), it says so and asks you to
   paste the text or attach the file instead -- it never writes a deck from the address alone.
2. Optionally upload pictures, and tick **Suggest a slide for each picture with llava** to have them matched to topics.
3. Set the slide count (suggested from the length) and click **1. Plan slides**.
4. The **review screen** opens:
   - **Table**: change **Order** (1 = first), untick **Keep** to drop a slide, change the **Type**, **Topic heading** or **Slide title**.
   - **Each slide** (click to open): edit the bullets, columns, table, chart data or quote, the takeaway line and the speaker notes.
   - **Ask the AI to rewrite this slide** + **Regenerate**: a new version of just that slide, e.g. "simpler words" or "make it a table".
   - **Pictures**: choose the slide for each picture, or "Don't use".
5. Click **2. Build the deck**. The deck is built, checked visually, and shown with previews.

Any finished deck (pasted text or YouTube, also from **Previous results**) can be changed later
with **Edit slides and rebuild**, which opens the same review screen and rebuilds the same file.
This also works for courses or videos that cannot be downloaded: copy their transcript and paste it here.

---

## Convert a PowerPoint, PDF or Word document into your template

1. Choose your template in the sidebar.
2. Open the **PowerPoint → my template** tab, upload a `.pptx` (or `.ppt`, `.pptm`, `.ppsx`, `.pps`,
   `.potx`, `.pot`, `.odp`; old formats need PowerPoint on this PC), **a `.pdf`**, or **a Word document**
   (`.docx`, `.docm`, `.dotx`; or `.doc`, `.rtf`, `.odt`, which need Word or LibreOffice on this PC), and click
   **Read the PowerPoint / PDF / Word document**.
3. The review screen opens with every slide. Nothing has been reworded; edit only if you want to
   (unless you switched on the AI rewrite below). **What the conversion did** lists every special case.
4. Click **2. Build in my template**. The deck is built, checked visually, then checked for nothing lost.

Reading and building run in the background with a progress bar ("Reading slide 40 of 176"), the time so far
and a **⏹ Stop** button. If the app is closed in the middle, the run is listed under **⏸ Unfinished runs**
in the sidebar and can be continued.

**Review options per slide**

- **✏️ Make this editable**: a diagram, code sample or SmartArt is copied as an exact picture by default.
  Tick this to get its text as normal editable text instead (code keeps its indents in a monospace font).
  In the code editor, lines that start with a backtick are code lines.
- **Template layout**: Automatic, or any layout of your template.
- **Fonts**: every font used in the original; keep the template's font or map it to another font.

**✨ AI rewrite (optional).** Switch on **Rewrite the words with AI in a tone of your choice** before
reading. Choose a tone (Professional, Friendly, Simple, Executive, Persuasive, Academic, Engaging,
Technical), a length (Same length, Shorter, More detail) and an optional note ("for new students").
The AI rewrites titles, bullets, takeaways and notes in that tone; tables, chart numbers, code and exact
pictures are never changed. The rewritten deck is built in your template like any other. The review screen
shows the new words so you can still edit them. Instead of the word-for-word check, a **facts check**
lists numbers, names, links and technical terms of the original that the rewrite dropped or changed, and
numbers it added. A rewrite uses the free LLM in the sidebar and counts towards the run limits.

**Many decks at once.** **📚 Convert many PowerPoints at once** converts several files (any mix of
PowerPoint, PDF and Word) without the review step (word for word, or rewritten with the AI settings above), either
combined into one deck or kept as separate decks, and gives one zip with all decks and a table of their
check results.

**Save as PDF.** Under a finished deck, **📄 Make a PDF** saves it as PDF with PowerPoint.

**Converting a PDF.** A PDF has no slides, reading order, tables-as-data or charts-as-data -- only positioned
glyphs, images and vector paths -- so the app auto-detects, per file, whether its pages are **slide-shaped**
(wide, modest text: one page becomes one slide) or **document-shaped** (text-heavy: a page's content flows
across as many slides as it needs, like long text in a converted PowerPoint). Tables with a clean ruled grid,
plain text and links come across as real, editable text. Figures, diagrams, charts, and anything the reader
can't turn into text with confidence come across as an **exact picture** of that area, with its own text still
recorded and checked (so you know the words in the picture are there, even though they aren't editable). A
scanned page (no text layer) is kept as a picture by default; tick **Read scanned PDF pages with OCR** to
read its text instead -- check OCR'd text against the original, since OCR can misread.

Two columns stay two columns even when something spans the gutter below them (a caption, a source line): the
columns are recognized and the spanning text follows on a continued slide. A PDF whose pages are genuinely
different sizes is handled per page -- the deck takes the largest page's size, but each picture is cut from its
own page at that page's scale.

One rough edge remains, specific to PDF input: reading order within a page is worked out from geometry, so an
unusual layout (text wrapped around a figure, a sidebar between the columns) can come out in a different order
than you would read it. Nothing is dropped -- the nothing-lost check covers it either way -- but the order of
the bullets may not match the page.

**Converting a Word document.** Unlike a PDF, a Word document knows its own structure, so nothing is guessed
from the page layout:

- **Headings make the slides.** With two or more heading levels, the top one (usually Heading 1) becomes a
  PowerPoint section -- and a section slide when nothing sits directly under it -- and the next one becomes the
  slides; deeper headings stay on their slide as a bold line. With one level, each heading is a slide. A
  document with no heading styles uses its short lines set entirely in bold as headings instead.
- A **Title** paragraph, with its **Subtitle** and a few short lines under it, becomes the cover.
- The document's **order is kept**: a section is cut into consecutive slides at every table, chart and picture
  (titled "(continued)"), and wherever a numbered list starts or stops -- PowerPoint numbers a whole text box,
  so an intro line never gets a number it didn't have.
- **Lists** keep their levels and numbering; **tables** keep merged cells; **charts** are rebuilt as real,
  editable charts from their own data (a chart type the builder can't draw is kept as a table of its data);
  **pictures** keep their crop and alt text; **text boxes** keep their text (once, not with Word's hidden
  fallback copy); **SmartArt** keeps its text as an indented list; **code** keeps its indents in a monospace font;
  **bold, italic, underline, strike-through, colour, super/subscript, fonts and links** are kept per phrase
  (including links written as a HYPERLINK field). Very long paragraphs are broken at sentence ends, no words
  changed.
- **Footnotes and endnotes** go into the speaker notes of the slide that refers to them; **comments** into the
  notes and the report.
- **Left out, and listed in the report:** tracked deletions (tracked changes are read as accepted), hidden text,
  the table of contents, and page headers/footers (slides have no pages; their text is listed). An equation is
  kept as plain text without its layout.
- A document has no slides to show side by side, so the original-vs-new view and the picture check don't apply;
  the nothing-lost check does. A `.doc` can't hold a native chart: Word stores it as a picture, so it arrives as
  one.


**What is kept, and how**

| In the original | In the new deck |
| --- | --- |
| Title slide | The template's cover, with the same title and subtitle lines (and its speaker notes) |
| Titles, bullets, sub-points, numbered lists | Same words, same levels; numbering continues when a list goes on to the next slide |
| A single line along the bottom | The slide's takeaway line |
| Two text columns, a comparison with headings, or a text box set in 2 columns | A two-column slide with the same headings |
| Code samples (text in a monospace font such as Courier or Consolas), text boxes set in 3+ columns | An **exact picture**, so line breaks, indents and layout stay as they were |
| Text and code/diagrams stacked in reading order (text, code, text) | One **exact picture** of the whole area, so the reading order is kept |
| Text lying on a diagram (labels, callouts) | Part of the diagram's exact picture |
| A text box repeating the title over it | The title, shown once |
| Section header | A section divider |
| Tables | Native tables with every cell; more than 8 rows continue on the next slide with the header repeated. A table without a header row stays without one |
| Column, bar, line, pie, stacked, 100% stacked, area and doughnut charts | Native charts with the same categories, series names, values, chart title and axis titles (3-D shown flat) |
| Other charts (scatter, combo, ...), SmartArt, diagrams made of shapes and connectors, embedded objects, EMF/WMF pictures, videos | An **exact picture** of that part of the original slide, made by PowerPoint |
| Pictures | The same picture with its crop; several pictures are kept together in their original arrangement |
| Links | Put back on the same words (also in titles) |
| Bold, italic, underline, strike-through, superscript and coloured words | Put back on the same words |
| Footers | Shown in the template's footer area |
| Sections | Kept, with the same names |
| Merged table cells | Kept merged (repeated on the next slide when a merged cell runs over a table break) |
| Charts embedded as Excel/Graph objects (old .ppt) | Native charts with the same numbers |
| SmartArt text | Kept with its levels (inside the exact picture, or as bullets when made editable) |
| Picture alt text | Kept |
| Comments | Listed in **What the conversion did** (not copied) |
| Speaker notes, hidden slides | Kept |
| Long text | Continues on the next slide ("(continued)") so text stays at 18 pt or larger. Nothing is cut |
| Animations, transitions, small icons, pictures on the cover | Not carried over; listed in **What the conversion did** |

Word-for-word conversions use no AI, so they don't count towards the run limits (`MAX_RUNS_PER_HOUR` / `_PER_DAY`).
Decks of any length work (slide 100 and later are matched correctly).

Word for word, nothing is reworded: there is no AI in this path, and brand word replacements and the automatic agenda
slide are switched off for converted decks (logo, fonts and accent colour from brand rules still apply).

**Nothing-lost check.** After the build, code compares both decks:

- every title, paragraph, table cell, chart label and **every chart value** of the original must be on the
  slides made from it, as many times as it was there (whole words, so `1` is not found inside `$1,000`);
- every text in the new deck must come from the original (nothing added or reworded);
- speaker notes and hidden slides must match.

The result shows under the deck: "Nothing lost: all N text items…", or the exact items that are missing or
added, with slide numbers. Text inside exact pictures is counted as kept. Changes you make in the review
show up here too. The **Preview** tab shows each original slide next to the new one, with what the checks
found under each pair, and **Show only slides with differences**.

**Picture check.** Every picture and exact picture in the new deck is compared, pixel by pixel, with the
same area of the original slide. **OCR check.** The text inside every exact picture is read back with
Windows' built-in OCR and compared with the original's text, so you know the words in pictures are there.

**Refused files** (with a clear message): password-protected, damaged, not a PowerPoint, PDF or Word document,
larger than the limits, or zip bombs. A PDF is also refused if it has too many pages; its JavaScript or attached
files, if any, are noted but never run or carried over. Macros (`.pptm`) are removed before reading; ActiveX
controls are noted. A password-protected Word document (`.docx` or `.doc`) is refused before Word is ever asked
to open it; a Word document's macros are noted (it is read as XML, so nothing in it can run).

---

## Slide types and design rules

| Type | Built as | Used for |
| --- | --- | --- |
| Bullets | The template's content layout, text sized to fit (24 down to 14 pt) | Most slides |
| Section divider | The template's **Section Header** layout, or a large centred title | Separating major parts of decks with 10+ slides |
| Two columns | The template's **Two Content / Comparison** layout, or two columns with headings | Comparing two things |
| Table | A native PowerPoint table in the theme colours (editable) | Items compared on the same attributes |
| Chart | A native PowerPoint chart: column, bar, line, pie, stacked, area or doughnut (editable, data inside); each series gets its own theme colour | Only when the source has at least 3 numbers; numbers are never invented |
| Quote | Large centred quote with the author | A memorable sentence that is really in the source |

Rules the AI is given for every slide: one idea per slide; a headline title of at most 8 words that
states the point; a short UPPERCASE topic heading; 3-5 bullets of at most 12 words with parallel
wording and no full stops; a one-line takeaway; 2-4 sentences of speaker notes; only facts from the
source. The builder adds an **Agenda** slide for decks with 6+ content slides, keeps one content area
with fixed margins, never stretches or crops pictures, uses only the template's theme colours and fonts,
and adds slide numbers when the template has a slide-number placeholder. A slide missing the data its
type needs (for example a chart without numbers) is built as a bullet slide instead.

---

## Quality checks

| Check | When | What happens |
| --- | --- | --- |
| **Pydantic validation** | Every AI answer | Wrong or missing fields are sent back to the model with the error (3 tries). Small slips are fixed (text instead of a list, unknown slide type, broken chart data). |
| **Content check** | After the outline | Long titles, too many or too long bullets, oversized tables or charts are rewritten by the AI (`repair`) |
| **Visual check** | After every build | PowerPoint opens the saved deck. Text that overflows its box, shapes outside the slide and text running into a picture, table, chart or logo are found. A brand logo touching text is moved to a free corner. Empty placeholders are removed and overflowing text is made smaller (to 12 pt body, 20 pt titles) and measured again. What is left is listed under the deck, with slide numbers. |
| **Template check** | When a template is chosen | Slide size, fonts, which slide types use the template's own layouts and which are drawn, warnings, and a sample deck built in the template |

Without PowerPoint the visual check estimates text sizes instead and there are no preview images.

---

## Usage, cost and rate limits

- Every AI call is logged in `output/usage.db`: time, provider, model, purpose (outline, repair, regenerate,
  caption, match), tokens in and out (estimated when the provider does not report them), seconds, success.
- The sidebar's **Usage today** shows decks today and in the last hour against the limits, AI calls,
  tokens and the estimated cost, with one row per model.
- A new deck is refused above `MAX_RUNS_PER_HOUR` or `MAX_RUNS_PER_DAY`, with the time to wait.
  AI calls above `MAX_LLM_CALLS_PER_MINUTE` wait instead of failing (free tiers reject bursts).
- Costs are 0 for the free tiers and Ollama. Set `PRICE_<PROVIDER>_IN` / `_OUT` if you use a paid plan.

---

## Versions, provider limits and brand rules

**Numbered versions.** Every build is kept as `output/versions/<title>/v001`, `v002`, ... with its deck,
pictures and previews. Under the deck title, **Version** lists them (time, note, slides). Pick an older one
to see its previews or download it; **Restore** makes it current again and saves that as a new version,
so nothing is lost. Decks made before versions existed are kept as v1 the first time they are opened.

**Provider limits** (sidebar, *Usage today*): the providers' own free-tier quotas, separate from this app's limits.
Groq (and OpenRouter) report them with every answer: requests left per day, tokens left per minute and when
they reset. **Check limits now** sends one tiny request to refresh them. Gemini and Ollama report nothing:
every "limit reached" answer is recorded with the provider's message, and you can set
`QUOTA_GEMINI_PER_DAY` / `_PER_MINUTE` in `.env` to compare today's use against the published limits.
Short waits asked by a provider are waited out; a daily limit stops the run with a clear message.

**Brand rules** (sidebar, *Brand rules*; saved in `brand/brand.json`): logo on every slide (in your chosen
corner, or the next one free of the template's decorations and of text; the visual check moves it if it
touches text), heading and body fonts and an accent colour written into the deck's theme (so charts, tables
and labels follow), a tone for the AI, and words to avoid: a word alone is never used and is flagged;
`old => new` is replaced automatically. A warning shows if a font is not installed.

**Template fit.** Drawn content (topic label, bullets, tables, charts, quote, takeaway, pictures) is placed in
the free area of each template: same margins as the title, below the title, and clear of the template's own
footer bars, lines, logos and side stripes. Chart text uses the template's text colour, so dark templates
work. The **Template check** shows the area used and which template shapes it keeps clear of.

---

## Output files

For each deck, `output/` gets:

| File | Contents |
| --- | --- |
| `<title>.pptx` | The PowerPoint |
| `<title>.outline.json` | The slides, their types, the source kind and where each picture goes (used to reopen and edit) |
| `<title>.transcript.json` | Timestamped transcript, or the pasted text |
| `<title>.resources.json` | Chapters and links |
| `<title>.qa.json` | The visual check report |
| `<title>.convert.json` | Converted decks: every text item of the original, the notes on what was done, and the nothing-lost report |
| `previews/<title>__original/` | Converted decks: one PNG per original slide |
| `previews/<title>/` | One PNG per slide (with PowerPoint) |
| `screenshots/<title>/` or `pictures/<title>/` | The pictures used in the slides |

`<title>` is the deck title with symbols replaced by `_`, cut to 60 characters.
Building a deck with the same title again overwrites its files.

---

## Template notes

The generator keeps the first slide of your template as the cover (title and subtitle replaced),
removes the other sample slides, and uses the template's own layouts: the content layout for most
slides, **Section Header** for dividers, **Two Content / Comparison** for two columns when they exist.
Tables and charts are native PowerPoint objects that pick up the theme colours. The **Template check**
in the sidebar shows what each slide type uses in the chosen template before you build anything.
If no template is found, a plain default PowerPoint is used.

---

## Troubleshooting

| Problem | Fix |
| --- | --- |
| `No space left on device` during install | Set `TEMP`, `TMP` and `PIP_CACHE_DIR` to another drive (see Setup) |
| `pip.exe` / `streamlit.exe` "blocked by Application Control policy" | Run through Python instead: `.\.venv\Scripts\python -m pip ...` |
| `Set GEMINI_API_KEY in .env` | Add your free key to `.env`, then restart the app (keys are never typed in the UI) |
| Gemini 404 "model no longer available" | Pick a current model in the sidebar's **Model** box (the list comes from the provider), or set `LLM_MODEL` |
| Gemini 503 "high demand" | Temporary. Retry, or try another model |
| `Connection error` with `ollama` | Start Ollama (`ollama serve`) and pull a model (`ollama pull llama3.2`) |
| "Could not get a transcript" | Private video, login needed, or DRM. Paste the transcript instead |
| "limit reached" for a provider | The provider's own free quota is used up. See **Usage today → Provider limits** for when it resets, or choose another LLM in the sidebar |
| "Run limit reached" | This app's own limit (`MAX_RUNS_PER_HOUR` / `_PER_DAY` in `.env`) |
| No preview images / "PowerPoint check failed" | PowerPoint is not installed or was busy. The check falls back to an estimate; close stuck PowerPoint windows and rebuild |
| A brand font looks wrong | The font is not installed on this PC (the Brand rules panel warns about it). Install it or pick another |
| "Old .ppt files need PowerPoint" | Install PowerPoint, or open the file in any office app and save it as `.pptx` |
| A diagram came through as bullets, not a picture | PowerPoint was not available to copy it exactly; the words are kept and the note says so |
| Nothing-lost check lists items | Look at the listed slides; if you edited them in the review, that is expected. Otherwise rebuild, or fix them with **Edit slides and rebuild** |
| LangGraph import "blocked by Application Control policy" | Keep `xxhash==4.0.2` from `requirements.txt` (Smart App Control blocks 4.1.0) |

---

## Security

- `.env` holds your API keys. Do not share it or commit it to git. Keys are read only from `.env`
  and never shown in the app.
- The app listens only on this PC (`127.0.0.1`).
- Only download content you are allowed to use.
- Uploaded PowerPoints, PDFs and Word documents are checked before they are opened (see **Refused files**).
  PowerPoint opens them with macros disabled. A Word document is read as XML with entity expansion and network
  access off; only an old `.doc`/`.rtf`/`.odt` is opened by Word, with macros disabled, alerts off and a dummy
  password, so a password prompt can never block it. Temporary copies are removed after `CLEANUP_DAYS`.
- There is no sign-in: everyone who can open the app sees all decks. Keep it on this PC only.
- **Web pages the AI fetches** (only when a run turns on web search) are restricted: `http`/`https` only,
  and only addresses that resolve outside private, loopback and link-local ranges, re-checked at every
  redirect — so a page can't steer the AI into reading this PC, your LAN, a local Ollama or a cloud
  metadata service. The body is read with a 2 MB cap. Fetched text is wrapped as untrusted data and obvious
  "ignore your instructions" lines are dropped before the model sees it — defence in depth, not a guarantee.
- `api.py` also listens on `127.0.0.1` only. Set `API_KEY` in `.env` to require `X-API-Key` on every call;
  without it, anyone who can reach the port can convert files and download anything under `output/`.

---

## API (convert without the UI)

```powershell
.\start_api.ps1
```

Runs on `http://127.0.0.1:8503` (this PC only). Endpoints:

| Endpoint | What it does |
| --- | --- |
| `GET /health` | `ok`, renderer (PowerPoint / LibreOffice / none), OCR available |
| `POST /convert` | Form fields: `file` (one PowerPoint, PDF or Word document) or `files` (several, combined into one deck), optional `template` (.pptx), `editable` (`none` or `all`), `keep_cover_picture` (`true`), `ocr_scanned` (`true`, for scanned PDF pages), `tone` / `length` / `note` (AI rewrite; leave `tone` empty for word for word), `pdf` (`true`). Returns the check results and download links |
| `GET /files/<name>` | Downloads a file the API made |

When `API_KEY` is set in `.env`, every call needs the header `X-API-Key: <value>`.

```powershell
curl.exe -F "file=@deck.pptx" -F "pdf=true" http://127.0.0.1:8503/convert
```

---

## Tests

```powershell
.venv\Scripts\python tests\make_decks.py
```

```powershell
.venv\Scripts\python tests\regress.py
```

That is the slow one (about ten minutes). Four faster suites cover what it cannot reach:

```powershell
.venv\Scripts\python tests\test_units.py     the guards, in seconds: no network, no AI, no PowerPoint
.venv\Scripts\python tests\test_routes.py    the text and edit routes end to end (--video adds YouTube)
.venv\Scripts\python tests\test_api.py       what the API accepts and refuses
.venv\Scripts\python tests\test_cli.py       what the command line accepts and refuses
```

All of them build their decks in a temporary folder, never in `output/`.

`test_units.py` is the one to run while editing: it drives the AI polish fact guard with a stubbed
answer (a reversed claim must be thrown away, a genuine tightening kept), the OCR comparison, the
content check, the web-address guard, the rate limits, the upload checks, the template report, temp
folder cleanup and the table preview. `test_routes.py` runs the real LLM, so it uses a few free-tier
calls; `regress.py` drives the conversion route and says nothing about the other three.

`make_decks.py` makes the test decks in `tests/decks/` (formatting, merged cells, code, columns, diagrams,
footers, sections, alt text, charts, hidden slides, SmartArt, comments, an old `.ppt` with an Excel chart, 120
slides, and files that must be refused: password, damaged, zip bomb; plus a `.pptm` with a fake macro project).
`regress.py` converts every test deck, plus your own decks listed in `tests/decks.json` in each template given
there, and fails when anything is lost or added, a picture differs, a link/format/footer is not put back,
a bad file is not refused, or any number is worse than in `tests/expected.json`. Use `--save` to store a
new baseline and a name (`regress.py html`) to run only some decks.

---
---

# Product plan

> Everything below this line is **planned, not built**. Sections 1-19 describe what the app does today.

## Product vision

A "Gamma-style" experience: describe it or drop it in, get a deck in seconds, and steer it with AI.
The difference from Gamma is the promise:

> **Bring anything. Get a deck in your own template. Nothing is lost or invented, and the app proves it.**

| | Gamma | url2ppt |
| --- | --- | --- |
| Starts from | A prompt | A prompt, a YouTube link, PowerPoint, PDF, Word, or several files together |
| Look | Gamma's own themes | **Your company template**: its fonts, colours and layouts |
| Trust | Nothing shown | **Nothing-lost report**, picture check, OCR check |
| Output | A web page; the PowerPoint export often needs fixing | A real `.pptx` that opens clean |

Do not try to out-Gamma Gamma on web-page decks. Win on **fidelity to your template** and **proof of accuracy**.

### Who it is for

| User | Wants | Main path |
| --- | --- | --- |
| Employee with an old deck | "Put this in our new template" | Upload PowerPoint, no AI, check |
| Analyst with a report | "Make slides from this PDF or Word file" | Upload, review, build |
| Trainer or student | "Turn this video or these notes into slides" | Link or text, AI outline, edit |
| Team lead | "Everyone's decks should look the same" | Shared template and brand kit |

---

## Target architecture

### Today

```
Streamlit (app.py) ──► LangGraph (graph.py) ──► readers / AI / builders / checks ──► output/
CLI (cli.py)     ──┘                              (runs on one Windows PC, PowerPoint via COM)
FastAPI (api.py) ──► convert only
```

### Target

```
┌─────────────────────────────── Browser ───────────────────────────────┐
│  Web app (Next.js / React)                                            │
│  Start · Outline · Style · Editor · Trust card · Share · Account      │
└──────────────┬────────────────────────────────────────────────────────┘
               │ HTTPS + sign-in token
┌──────────────▼────────────────────────────────────────────────────────┐
│  API (FastAPI): auth, plans and limits, decks, templates, share links │
│  - POST /jobs  (start a conversion or generation)                     │
│  - GET  /jobs/{id}/events  (live progress: server-sent events)        │
│  - PATCH /decks/{id}/slides/{n}  (edit)   POST /decks/{id}/ai (chat)  │
└──────┬──────────────────────────┬─────────────────────────┬───────────┘
       │ queue (Redis)            │ SQL database (Postgres) │ file storage
┌──────▼───────────────┐   users, decks, versions, usage    (S3 / disk)
│  Workers (Python)    │   templates, share links           decks, pictures,
│  existing engine:    │                                    previews
│  graph.py, readers,  │
│  convert, pptgen,    │──► AI providers (Gemini / Groq / OpenRouter / Ollama / paid)
│  qa, verify          │──► Office renderer: PowerPoint (Windows worker)
└──────────────────────┘                  or LibreOffice (Linux worker, Docker)
```

What changes and what stays:

| Part | Plan |
| --- | --- |
| Conversion engine (`graph.py`, readers, `convert.py`, `pptgen.py`, `qa.py`, `verify.py`) | **Stays.** It is the product's core and it is tested |
| Front end | Phase 1-2 stay on Streamlit; later move to React for drag-and-drop, inline editing and a smooth slide strip |
| Jobs | Long runs go to a **queue** with live progress, cancel and resume (today: a request is held open) |
| Storage | Database for users, decks and versions; files in object storage (today: `output/` and SQLite) |
| Rendering | A Windows worker with PowerPoint **and** a Linux worker with LibreOffice, in Docker |
| Security | Sign-in, per-user folders, HTTPS, upload scanning, rate limits per user |

---

## User journey and UI sketches

Five steps, one screen each. These are sketches, not final designs.

```
 1 Start  ──►  2 Outline  ──►  3 Style  ──►  4 Edit  ──►  5 Share / Export
```

### 1. Start: one box, no settings wall

```
┌──────────────────────────────────────────────────────────────────────┐
│  URL to PPT                                           [My decks] [👤] │
├──────────────────────────────────────────────────────────────────────┤
│                                                                      │
│            What do you want to turn into a deck?                     │
│                                                                      │
│   ┌──────────────────────────────────────────────────────────────┐   │
│   │ Paste a link, type notes, or drop files here…                │   │
│   │                                                              │   │
│   │            📄 PPT   📕 PDF   📝 Word   ▶ YouTube             │   │
│   └──────────────────────────────────────────────────────────────┘   │
│                                                                      │
│   Slides [ Auto ▾ ]   Tone [ Professional ▾ ]   Template [ Acme ▾ ]  │
│   ▸ More options                                        [ Continue ] │
│                                                                      │
│   ─────────────── or start from ───────────────                      │
│   ┌────────────┐ ┌────────────┐ ┌────────────┐ ┌────────────┐        │
│   │ ▶ From a   │ │ 🔄 Convert │ │ 📚 Combine │ │ ✍ From my  │        │
│   │ video      │ │ my old PPT │ │ files      │ │ notes      │        │
│   └────────────┘ └────────────┘ └────────────┘ └────────────┘        │
└──────────────────────────────────────────────────────────────────────┘
```

- The box detects the input type itself (YouTube, web page, text, PPT, PDF, Word, several files).
- Three chips only; everything else is under **More options**.
- Files go the exact, no-AI route by default; text and videos go the AI route.

### 2. Outline: steer the structure while it is cheap

```
┌──────────────────────────────────────────────────────────────────────┐
│  ← Back        Outline · 12 slides              [ + Add card ] [Next] │
├──────────────────────────────────────────────────────────────────────┤
│  ⠿ 1  Q3 results at a glance                             [✨ AI ▾] ✕ │
│       • Revenue up 12% on Q2                                         │
│       • Three new markets opened                                     │
│  ⠿ 2  Where growth came from                             [✨ AI ▾] ✕ │
│       • …                                                            │
│  ⠿ 3  ░░░░░░░░░░░░░░░░░░░░░ writing…                                 │
│                                                                      │
│  ✨ menu: Shorter · More detail · Add example · Split in two ·        │
│          Make it a table · Change tone                               │
└──────────────────────────────────────────────────────────────────────┘
```

- Cards appear as the AI writes them (streaming).
- Drag the handle `⠿` to reorder; click any text to edit; `✕` removes a card.
- Converted files skip the AI and show their own slides here, with the
  "what the conversion did" notes.

### 3. Style: pick the template, see it before building

```
┌──────────────────────────────────────────────────────────────────────┐
│  Choose a template                                                   │
│                                                                      │
│  ┌─────────┐ ┌─────────┐ ┌─────────┐ ┌ ─ ─ ─ ─ ┐                     │
│  │ Acme ✓  │ │ Plain   │ │ Dark    │   + Upload                      │
│  │ [thumb] │ │ [thumb] │ │ [thumb] │ │  yours  │                     │
│  └─────────┘ └─────────┘ └─────────┘ └ ─ ─ ─ ─ ┘                     │
│                                                                      │
│  Preview with your content:  [ slide 1 ] [ slide 4 ] [ slide 9 ]     │
│  ✔ Template check: all 6 layouts found     ▸ Brand kit (logo, fonts) │
│                                                          [ Build ]   │
└──────────────────────────────────────────────────────────────────────┘
```

### 4. Edit: slide strip, big preview, AI side panel

```
┌────────┬───────────────────────────────────────────┬─────────────────┐
│ Slides │                                           │ Slide 4         │
│ ┌────┐ │   ┌───────────────────────────────────┐   │ ─────────────── │
│ │ 1  │ │   │  Where growth came from           │   │ ✨ Rewrite       │
│ └────┘ │   │                                   │   │ ✨ Shorten       │
│ ┌────┐ │   │  • Enterprise up 18%              │   │ ✨ Make a table  │
│ │ 2  │ │   │  • New markets add 4 pts          │   │ ✨ Add a picture │
│ └────┘ │   │                                   │   │ ✨ Regenerate    │
│ ┌────┐ │   └───────────────────────────────────┘   │ ─────────────── │
│ │▶4  │ │   Notes: …                                │ Layout [Auto ▾] │
│ └────┘ │                                           │ Versions ▸      │
│  ⋮     │  ┌─────────────────────────────────────┐  │ ─────────────── │
│        │  │ 💬 Ask AI: "make slide 4 a           │  │ Trust card      │
│        │  │    comparison…"          [ Send ]    │  │ 167/167 kept ▸  │
│        │  └─────────────────────────────────────┘  │                 │
└────────┴───────────────────────────────────────────┴─────────────────┘
```

- Click text to edit. Every AI change shows **before / after** and can be undone.
- Each change is saved as a version (versions already exist today).

### 5. Share and export, with the trust card

```
┌──────────────────────────────────────────────────────────────────────┐
│  ✔ Your deck is ready: "Q3 results" · 12 slides                      │
│                                                                      │
│  [ ⬇ Download .pptx ]   [ 📄 PDF ]   [ 🔗 Share link ]               │
│                                                                      │
│  ┌─ Trust card ───────────────────────────────────────────────────┐  │
│  │ ✔ 167 / 167 text items kept     ✔ 4 / 4 pictures match         │  │
│  │ ✔ 20 / 20 picture texts read    ✔ 0 invented                   │  │
│  │ ⚠ 2 slides have small text  [ Fix them ]    ▸ See every detail │  │
│  └────────────────────────────────────────────────────────────────┘  │
└──────────────────────────────────────────────────────────────────────┘
```

### Combining files (a special case of step 2)

```
 Files:  [ report.pptx ]  [ data.pdf ]  [ notes.docx ]     ← drag to reorder
 Outline:  ■ report.pptx  (slides 1-12)   ■ data.pdf  (13-20)   ■ notes.docx  (21-29)
           Divider between files: [ Section slide ▾ ]       Title: [ Q3 pack ]
```

---

## Interaction rules

1. **One question per screen.** Never show a settings wall before the first result.
2. **Smart defaults.** Detect input type, language and length; remember each user's last template and tone.
3. **Show progress in plain words.** "Reading slide 12 of 30", "Writing the outline", "Checking the layout", with an estimate and **Stop**.
4. **Stream results.** Outline cards appear as they are written.
5. **Every AI action is reversible.** Before / after, then Accept or Undo; every build is a version.
6. **Never change facts silently.** The AI may reword; numbers, names, tables and chart data stay (existing fact guard).
7. **Say what is wrong and offer the fix.** "Slide 20 is empty: remove it?", "3 slides have small text: fix?".
8. **No dead ends.** A refused file, a failed link or a limit message always says what to do next.
9. **Keys and secrets never appear in the UI** (unchanged).
10. **Keyboard and accessibility.** Tab order, Enter to continue, Ctrl+Z to undo, alt text suggestions, contrast check.

### Fixes needed first (found in end-to-end testing)

| # | Problem | Fix |
| --- | --- | --- |
| 1 | The Conversion log is back in the sidebar (it was removed on request) | Remove it again |
| 2 | Combined decks always warn "1 added" for the joined "A + B" cover title | Count the joined title as expected |
| 3 | A PDF's title and subtitle are merged into one title | Split by font size |
| 4 | A web link that is not YouTube is treated as one word of text | Fetch the page, or refuse clearly |
| 5 | Short Word sections become empty or near-empty divider slides | Only make a divider when a section has no content |
| 6 | Bullets are a typed "→" character, not real bullets | Use real PowerPoint bullets |
| 7 | A fake YouTube link shows the raw yt-dlp error and uses a run | Friendly message, no run counted |
| 8 | "Last hour" counter counts refused files and word-for-word conversions | Count only runs that use the limit |

---

## Accounts, teams and plans

Sign-in is the first missing piece: decks, sharing, teams and billing all depend on it.

| Plan | For | Includes |
| --- | --- | --- |
| **Free** | Trying it | A few conversions a month, one template, limited AI |
| **Pro** | Individuals | Unlimited word-for-word conversions, AI rewrite and outline, several templates, versions |
| **Team** | Companies | Shared templates and brand kit, shared folders, comments, roles, usage dashboard |
| **Enterprise** | Large companies | Single sign-on, audit log, private or on-premises AI, API access |

Free AI models have request limits, so paid plans need a paid model or a "bring your own key" option.

---

## Roadmap

| Phase | Goal | Main items | Time (estimate) |
| --- | --- | --- | --- |
| **0. Fix** | Trust the base | The 8 fixes above | 1 week |
| **1. One-box start + trust card** | Simple and different | New start screen with auto-detect, outline cards with reorder and per-card AI, trust card, fix-it suggestions | 2-3 weeks |
| **2. Edit and share** | Feels like Gamma | Slide strip editor, AI chat edits with undo, share link, PDF export | 3-4 weeks |
| **3. Accounts** | Can be sold | Sign-in, saved decks per user, plans and limits, billing | 3 weeks |
| **4. Teams** | Companies | Shared template and brand kit, comments, roles | 4 weeks |
| **5. Scale** | Production | React front end, job queue, Docker, Linux/LibreOffice workers, non-English content check | ongoing |

Phases 1-2 can stay on Streamlit; moving to React is a Phase 5 decision, once the flow is proven.

---

## Success measures and risks

### How to know it works

| Measure | Target |
| --- | --- |
| Time from opening the page to the first deck | Under 60 seconds |
| Users who change a setting before their first deck | Fewer than 30% |
| Decks downloaded without a fix afterwards | Above 70% |
| Users who open the trust card | Above 25% |
| Users who convert a second file within a week | Above 40% |

### Main risks

| Risk | Why it matters | Answer |
| --- | --- | --- |
| Needs Windows and PowerPoint | Servers are usually Linux | Test and finish the LibreOffice route; Docker image; separate Windows worker |
| Free AI limits | Free tiers reject bursts and have daily caps | Paid model for paid plans, queue, "bring your own key" |
| No sign-in | Anyone with access sees every deck | Phase 3 before any public use |
| Streamlit limits | No smooth drag-and-drop or inline editing | Stay on it for Phases 1-2, then React |
| Content check is English-only | Other languages are not checked | Extend before marketing outside English |
| PDF reading order on unusual layouts | Bullets can come out in another order | Keep the nothing-lost check; improve column and sidebar detection |
