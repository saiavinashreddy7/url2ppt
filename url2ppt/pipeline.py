import copy, json, re, shutil, tempfile, time
from pathlib import Path

from . import brand, convert, extract, moderation, outline as ol, pptgen, qa
from .schema import clean_outline, clean_slide


def load_result(pptx_path):
    """Rebuild a result dict from the files a run left in output/ (used by the UI)."""
    p = Path(pptx_path)
    base = p.with_suffix("")
    meta = json.loads(base.with_suffix(".outline.json").read_text(encoding="utf-8"))
    o = meta["outline"]
    slide_pics = {int(k): v for k, v in (meta.get("slide_pictures") or {}).items()}
    if not slide_pics:  # results saved before slide_pictures existed
        for f in meta.get("screenshots") or []:
            m = re.search(r"slide(\d+)\.", Path(f).name)
            if m:
                slide_pics[int(m.group(1)) - 1] = f
        shots = meta.get("screenshots") or []
        if not slide_pics and shots:  # old video results: one shot per distinct timestamp, in time order
            ts = sorted({sl["timestamp"] for sl in o["slides"] if sl.get("timestamp") is not None})
            by_time = dict(zip(ts, shots)) if len(ts) == len(shots) else {}
            slide_pics = {k: by_time[sl["timestamp"]] for k, sl in enumerate(o["slides"])
                          if sl.get("timestamp") in by_time}
    qa_file = base.with_suffix(".qa.json")
    conv_file = base.with_suffix(".convert.json")
    return {"convert": json.loads(conv_file.read_text(encoding="utf-8")) if conv_file.exists() else None,
            "pptx": str(p), "title": meta["title"], "outline": o, "kind": meta.get("kind", "text"),
            "slides": len(o["slides"]), "screenshots": meta.get("screenshots") or [], "slide_pictures": slide_pics,
            "template": meta.get("template"),
            "transcript": json.loads(base.with_suffix(".transcript.json").read_text(encoding="utf-8")),
            "resources": json.loads(base.with_suffix(".resources.json").read_text(encoding="utf-8")),
            "qa": json.loads(qa_file.read_text(encoding="utf-8")) if qa_file.exists() else None}


def source_text(result):
    """The text a deck was made from (pasted text, or the transcript with [seconds] markers)."""
    tr = result.get("transcript") or []
    if result.get("kind") == "video":
        return "\n".join(f"[{int(s['start'])}] {s['text']}" for s in tr)
    if result.get("kind") == "ppt":
        return "\n".join(f"[Slide {int(s['start'])}] {s['text']}" for s in tr)
    return "\n".join(s["text"] for s in tr)


def edit_inputs(result):
    """Graph inputs to reopen a finished deck for editing (mode "edit")."""
    pics = result.get("slide_pictures") or {}
    images, placement = [], []
    for k in sorted(pics):
        if Path(pics[k]).exists():
            placement.append([int(k), len(images)])
            images.append(pics[k])
    return {"mode": "edit", "kind": result.get("kind", "text"), "title": result["title"],
            "outline": clean_outline(result["outline"]), "images": images, "placement": placement, "how": "kept",
            "text": source_text(result), "transcript": result.get("transcript") or [],
            "resources": result.get("resources") or {"chapters": [], "links": []},
            "ppt": (result.get("convert") or {}).get("source")}


def recommend_slides(duration, chapters, transcript):
    """Suggest how many slides fit this video: one per chapter, or about one per 4 minutes."""
    minutes = (duration or (transcript[-1]["start"] if transcript else 0)) / 60
    if chapters and len(chapters) >= 3:
        return max(4, len(chapters))
    return max(4, round(minutes / 4)) if minutes else 8


def recommend_slides_text(text):
    """About one slide per 150 words of pasted text."""
    return max(4, round(len(text.split()) / 150))


def order_placement(n_slides, n_images):
    """Spread pictures evenly over the slides: {slide_index: picture_index}."""
    out = {}
    for i in range(n_images):
        k = round(i * (n_slides - 1) / max(n_images - 1, 1)) if n_images > 1 else 0
        while k in out and k < n_slides - 1:  # one picture per slide
            k += 1
        if k not in out:
            out[k] = i
    return out


def suggest_placement(o, images, auto_place=True, progress=None):
    """Suggest {slide_index: picture_index} for the pictures. Returns (placement, how)."""
    say = progress or (lambda m: None)
    if not images:
        return {}, "none"
    if auto_place:
        caps = ol.caption_images(images, say)
        if caps is None:
            say("Vision model (llava in Ollama) not available: suggesting upload order.")
        else:
            say("Matching pictures to slides...")
            m = ol.match_images(o, caps)
            if m is not None:
                return m, "matched"
            say("Could not match pictures: suggesting upload order.")
    return order_placement(len(o["slides"]), len(images)), "order"


EDITABLE = ("type", "section", "title", "bullets", "takeaway", "notes", "left", "right", "table", "chart",
            "quote", "author", "levels", "numbered", "layout", "mono")


def apply_edits(o, slides=None, placement=()):
    """Apply the user's edits to an outline.
    slides: [{"index": original_index, <any of EDITABLE>}, ...] in the new order; slides left out are dropped.
            None keeps the outline as it is. Each edited slide is validated again (schema.Slide).
    placement: [[original_slide_index, picture_index], ...]. Returns (new_outline, placement with new indices)."""
    placement = [[int(k), int(v)] for k, v in placement or []]
    if slides is None:
        return o, placement
    old = o["slides"]
    new, where = [], {}
    for e in slides:
        i = int(e["index"])
        if not 0 <= i < len(old) or i in where:
            continue
        s = copy.deepcopy(old[i])
        for key in EDITABLE:
            if key in e and e[key] is not None:
                s[key] = e[key]
        where[i] = len(new)
        new.append(clean_slide(s))
    if not new:
        raise RuntimeError("Keep at least one slide.")
    return dict(o, slides=new), [[where[k], v] for k, v in placement if k in where]


def plan_text(title, text, images=(), max_slides=10, auto_place=True, progress=None):
    """Step 1 for pasted text: write the outline and suggest where each picture goes.
    Returns a plan the user can review; build_text() turns it into a deck."""
    say = progress or (lambda m: None)
    if not text.strip():
        raise RuntimeError("Paste some text first.")
    flagged = moderation.check(text)
    if flagged:
        raise RuntimeError(flagged)
    say(f"Writing a {max_slides}-slide outline with the free LLM...")
    o, ai_extras = ol.build_outline_from_text(title, text, max_slides)
    images = list(images)
    placement, how = suggest_placement(o, images, auto_place, say)
    return {"title": title.strip() or o.get("title") or "Presentation", "text": text, "outline": o,
            "images": images, "placement": placement, "how": how, "ai_extras": ai_extras}


def _name(title):
    return "".join(c if c.isalnum() else "_" for c in title)[:60] or "Presentation"


def _save_side_files(out, name, title, o, kind, slide_pics, transcript, res, template):
    (out / f"{name}.transcript.json").write_text(json.dumps(transcript))
    (out / f"{name}.resources.json").write_text(json.dumps(res, indent=2))
    (out / f"{name}.outline.json").write_text(json.dumps(
        {"title": title, "kind": kind, "outline": o, "template": template,
         "screenshots": [slide_pics[k] for k in sorted(slide_pics)],
         "slide_pictures": {str(k): v for k, v in slide_pics.items()}}))


def plan_ppt(path, template, progress=None, keep_cover_picture=False, ocr_scanned=False):
    """Step 1 for an uploaded PowerPoint or PDF: read it into an outline for the template, word for word
    (convert.py). ocr_scanned: for a scanned PDF page, see convert.plan()."""
    return convert.plan(path, template, progress, keep_cover_picture=keep_cover_picture, ocr_scanned=ocr_scanned)


def plan_ppt_multi(paths, template, progress=None, keep_cover_picture=False, ocr_scanned=False):
    """Step 1 for 2+ uploaded PowerPoints/PDFs combined into one deck (convert.py)."""
    return convert.plan_multi(paths, template, progress, keep_cover_picture=keep_cover_picture,
                              ocr_scanned=ocr_scanned)


def build_text(plan, placement=None, template="templates/template.pptx", out_dir="output", progress=None,
               kind="text", transcript=None, resources=None, ppt=None, font_map=None):
    """Build the deck from a plan. placement = {slide_index: picture_index}; defaults to the plan's suggestion.
    Also used to rebuild an edited deck (kind="video" keeps the video transcript and resources).
    kind="ppt" (a converted PowerPoint): the words are never changed (no brand word replacements, no agenda
    slide), links and cover notes are put back, and the nothing-lost check runs against the original."""
    say = progress or (lambda m: None)
    exact = kind == "ppt"
    o = copy.deepcopy(plan["outline"] if exact else brand.apply_replacements(plan["outline"]))
    title, images = plan["title"], plan["images"]
    o["title"] = title  # the cover slide shows the (possibly edited) deck title
    placement = plan["placement"] if placement is None else placement
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    name = _name(title)
    shots = _copy_pictures(images, placement, out / "pictures" / name)  # kept so the deck can be reopened
    deck = copy.deepcopy(o)
    for k, sl in enumerate(deck["slides"]):  # pptgen finds a slide's picture by its "timestamp" key
        sl["timestamp"] = k if k in shots else None
    say("Building PowerPoint...")
    tpl = template if template and Path(template).exists() else None
    alts = {k: (ppt.get("alts") or [])[j] for k, j in placement.items()
            if ppt and j < len(ppt.get("alts") or [])} if exact else {}
    pptx = pptgen.build_ppt(deck, shots, tpl, out / f"{name}.pptx", agenda=not exact, brand=brand.active(),
                            alts=alts)
    if transcript is None:
        transcript = [{"start": 0, "text": line} for line in plan["text"].splitlines() if line.strip()]
    res = resources or {"chapters": [], "links": o.get("resources", [])}
    conv = None
    if exact and ppt:
        say("Putting back links and notes, then checking that nothing was lost...")
        ppt = dict(ppt, originals=convert.save_originals(ppt, out / "previews" / f"{name}__original"))
        links = convert.finish(pptx, o, ppt, font_map)
        rep = dict(convert.check(pptx, o, ppt), **links)
        # the words may have changed (AI rewrite, or the AI polish re-laid-out slides):
        # the facts check replaces the word-for-word check
        if ppt.get("rewrite") or (ppt.get("polish") or {}).get("changed"):
            from . import rewrite
            rep = dict(rep, **rewrite.facts_check(pptx, o, ppt,
                                                  mode="rewrite" if ppt.get("rewrite") else "polish"))
        conv = {"source": ppt, "report": rep, "placement": {str(k): v for k, v in placement.items()},
                "font_map": font_map or {}}
        (out / f"{name}.convert.json").write_text(json.dumps(conv, indent=2))
        what = "numbers and key terms" if rep.get("mode") in ("rewrite", "polish") else "text items"
        say(f"{'Facts' if rep.get('mode') in ('rewrite', 'polish') else 'Nothing-lost'} check: {rep['kept']} of "
            f"{rep['total']} {what} kept ({rep['score']}%)."
            + (f" {len(rep['missing'])} missing, look at them below." if rep["missing"] else ""))
        if not res.get("links"):
            res = dict(res, links=sorted({l[1] for u in ppt["units"] for l in u["links"]}))
    _save_side_files(out, name, title, o, kind, shots, transcript, res, template)
    return {"pptx": str(pptx), "slides": len(o["slides"]), "title": title, "outline": o, "kind": kind,
            "transcript": transcript, "resources": res, "screenshots": [shots[k] for k in sorted(shots)],
            "slide_pictures": shots, "template": template, "convert": conv}


def analyze(url, progress=None):
    """Cheap first look: info, captions, resources and a suggested slide count. No LLM, no video download."""
    say = progress or (lambda m: None)
    raw_url = url.strip()
    url = extract.normalize_url(url)
    work = Path(tempfile.mkdtemp(prefix="u2p_video_"))
    say("Reading video info...")
    info = extract.get_info(url)
    say("Getting transcript...")
    transcript = extract.get_transcript(url, info, work, say)
    res = extract.get_resources(info)
    slim = {"title": info.get("title", ""), "duration": info.get("duration")}  # small enough to keep in graph state
    return {"url": url, "input_url": raw_url, "work": str(work), "info": slim, "transcript": transcript, "resources": res,
            "title": info.get("title", ""), "duration": info.get("duration"),
            "words": sum(len(t["text"].split()) for t in transcript),
            "chapters": len(res["chapters"]),
            "suggested": recommend_slides(info.get("duration"), res["chapters"], transcript)}


def plan_video(prepared, max_slides=12, outline_path=None, progress=None, web_search=False, thinking=False):
    """Transcript (Whisper fallback) + outline. Returns {"transcript", "outline", "video"}.
    web_search/thinking: best-effort extras for the outline LLM call (off by default)."""
    say = progress or (lambda m: None)
    url, work, info = prepared["url"], Path(prepared["work"]), prepared["info"]
    transcript, video = prepared["transcript"], None
    if not transcript:  # no captions -> download and transcribe locally with Whisper
        say("No captions found: downloading video and transcribing with Whisper...")
        video = str(extract.download_video(url, work))
        transcript = extract.whisper_transcript(video)
    if not transcript:
        raise RuntimeError("Could not get a transcript (the video has no captions and speech-to-text found nothing).")
    if not outline_path:
        flagged = moderation.check(" ".join(s["text"] for s in transcript))
        if flagged:
            raise RuntimeError(flagged)
    say(f"Writing a {max_slides}-slide outline with the free LLM...")
    ai_extras = dict(ol.NO_EXTRAS)
    if outline_path:
        o = clean_outline(json.loads(Path(outline_path).read_text(encoding="utf-8")))
    else:
        o, ai_extras = ol.build_outline(info, transcript, prepared["resources"], max_slides,
                                        web_search=web_search, thinking=thinking, progress=say)
    return {"transcript": transcript, "outline": o, "video": video, "ai_extras": ai_extras}


def _copy_pictures(images, placement, pic_dir):
    """Copy the chosen pictures next to the deck as slideNN.ext. placement = {slide_index: picture_index}."""
    data = {int(k): (Path(images[i]).suffix.lower(), Path(images[i]).read_bytes()) for k, i in placement.items()}
    pic_dir.mkdir(parents=True, exist_ok=True)
    for old in pic_dir.glob("slide*.*"):  # pictures from an earlier build of the same deck
        old.unlink()
    pics = {}
    for k, (suffix, blob) in data.items():
        dst = pic_dir / f"slide{k + 1:02d}{suffix}"
        dst.write_bytes(blob)
        pics[k] = str(dst)
    return pics


def build_video(prepared, transcript, o, template="templates/template.pptx", out_dir="output", screenshots=True,
                video=None, progress=None, title=None, images=(), placement=None):
    """Screenshots at the outline's timestamps, then the deck and the side files.
    images + placement ({slide_index: picture_index}): the user's own pictures. A slide with one of
    your pictures shows it instead of the video screenshot."""
    say = progress or (lambda m: None)
    o = brand.apply_replacements(o)
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    url, work, res = prepared["url"], Path(prepared["work"]), prepared["resources"]
    title = (title or prepared["info"]["title"]).strip()
    name = _name(title)
    own = _copy_pictures(list(images or []), placement or {}, out / "pictures" / name) if images else {}
    by_time = {}
    if screenshots:
        ts = sorted({s["timestamp"] for k, s in enumerate(o["slides"])
                     if s.get("timestamp") is not None and k not in own})
        if ts:
            say("Downloading video for screenshots...")
            video = video or extract.download_video(url, work)
            say(f"Taking {len(ts)} screenshots...")
            by_time = {t: str(p) for t, p in extract.screenshots(video, ts, out / "screenshots" / name)}
    slide_pics = {k: own.get(k) or by_time[s["timestamp"]] for k, s in enumerate(o["slides"])
                  if k in own or s.get("timestamp") in by_time}
    deck = copy.deepcopy(o)
    deck["title"] = title
    for k, sl in enumerate(deck["slides"]):  # pptgen finds a slide's picture by its "timestamp" key
        sl["timestamp"] = k if k in slide_pics else None
    say("Building PowerPoint...")
    tpl = template if template and Path(template).exists() else None
    pptx = pptgen.build_ppt(deck, slide_pics, tpl, out / f"{name}.pptx", brand=brand.active())
    _save_side_files(out, name, title, o, "video", slide_pics, transcript, res, template)
    return {"pptx": str(pptx), "slides": len(o["slides"]), "title": title, "outline": o, "kind": "video",
            "transcript": transcript, "resources": res, "screenshots": [slide_pics[k] for k in sorted(slide_pics)],
            "slide_pictures": slide_pics, "template": template}


def run(url, template="templates/template.pptx", out_dir="output", screenshots=True, max_slides=12,
        outline_path=None, progress=None, prepared=None):
    """Whole video flow without pauses (used by the CLI)."""
    prepared = prepared or analyze(url, progress)
    p = plan_video(prepared, max_slides, outline_path, progress)
    return build_video(prepared, p["transcript"], p["outline"], template, out_dir, screenshots, p["video"], progress)


def check_deck(result, progress=None):
    """Visual check of a built deck (qa.py): fixes in place, previews, report saved next to the deck."""
    pptx = Path(result["pptx"])
    name = pptx.stem
    report = qa.check_and_fix(pptx, pptx.parent / "previews" / name, progress=progress)
    pptx.with_suffix(".qa.json").write_text(json.dumps(report, indent=2))
    result = dict(result, qa=report)
    conv = result.get("convert")
    if conv and conv.get("source"):  # converted deck: compare its pictures with the original slides
        from . import verify
        (progress or (lambda m: None))("Comparing every picture with the original slide...")
        checks = verify.run(result, progress)
        conv = dict(conv, report=dict(conv["report"], **checks))
        pptx.with_suffix(".convert.json").write_text(json.dumps(conv, indent=2))
        result = dict(result, convert=conv)
    return result


# ---------- numbered versions ----------
# Every build is kept as output/versions/<name>/vNNN/ with the deck, its side files, its pictures and
# its previews. output/<name>.pptx is always the current version. Restoring copies a version back and
# saves it again as a new version, so nothing is ever lost.
VERSION_FILES = (".pptx", ".outline.json", ".transcript.json", ".resources.json", ".qa.json", ".convert.json")


def _vroot(pptx):
    p = Path(pptx)
    return p.parent / "versions" / p.stem


def _copy_deck_files(src_dir, name, dst_dir, pictures_dst, previews_dst):
    """Copy one deck (files + pictures + previews) from src_dir to dst_dir, pointing its json at the copies."""
    src_dir, dst_dir = Path(src_dir), Path(dst_dir)
    dst_dir.mkdir(parents=True, exist_ok=True)
    for ext in VERSION_FILES:
        f = src_dir / f"{name}{ext}"
        if f.exists():
            shutil.copy2(f, dst_dir / f.name)
    meta_f = dst_dir / f"{name}.outline.json"
    if meta_f.exists():
        meta = json.loads(meta_f.read_text(encoding="utf-8"))
        pics = {int(k): v for k, v in (meta.get("slide_pictures") or {}).items()}
        if pics:
            pictures_dst.mkdir(parents=True, exist_ok=True)
        new = {}
        for k, v in pics.items():
            if Path(v).exists():
                base = re.sub(r"^s\d\d_", "", Path(v).name)  # no growing prefixes when copied again
                dst = pictures_dst / f"s{k + 1:02d}_{base}"
                if Path(v).resolve() != dst.resolve():
                    shutil.copy2(v, dst)
                new[str(k)] = str(dst)
        meta["slide_pictures"] = new
        meta["screenshots"] = [new[k] for k in sorted(new, key=int)]
        meta_f.write_text(json.dumps(meta))
    qa_f = dst_dir / f"{name}.qa.json"
    if qa_f.exists():
        rep = json.loads(qa_f.read_text(encoding="utf-8"))
        prev = []
        for f in rep.get("previews") or []:
            if Path(f).exists():
                previews_dst.mkdir(parents=True, exist_ok=True)
                dst = previews_dst / Path(f).name
                if Path(f).resolve() != dst.resolve():
                    shutil.copy2(f, dst)
                prev.append(str(dst))
        rep["previews"] = prev
        qa_f.write_text(json.dumps(rep, indent=2))


def save_version(result, note=""):
    """Keep the deck just built as the next numbered version. Returns the result with "version"."""
    pptx = Path(result["pptx"])
    root = _vroot(pptx)
    nums = [int(d.name[1:]) for d in root.glob("v[0-9]*") if d.name[1:].isdigit()] if root.exists() else []
    n = max(nums, default=0) + 1
    vdir = root / f"v{n:03d}"
    _copy_deck_files(pptx.parent, pptx.stem, vdir, vdir / "pictures", vdir / "previews")
    q = result.get("qa") or {}
    (vdir / "info.json").write_text(json.dumps({
        "version": n, "created": time.time(), "note": note, "title": result.get("title"),
        "slides": result.get("slides"), "problems_left": len(q.get("remaining") or [])}))
    return dict(result, version=n)


def list_versions(pptx):
    """Versions of a deck, newest first. A deck built before versions existed is kept as v1 first."""
    pptx = Path(pptx)
    root = _vroot(pptx)
    if (not root.exists() or not any(root.glob("v[0-9]*"))) and pptx.exists() \
            and pptx.with_suffix(".outline.json").exists():
        save_version(load_result(pptx), "Deck as it was before versions were kept")
    out = []
    for d in sorted(root.glob("v[0-9]*"), reverse=True):
        info_f = d / "info.json"
        if info_f.exists() and (d / pptx.name).exists():
            out.append(dict(json.loads(info_f.read_text(encoding="utf-8")), path=str(d / pptx.name)))
    return out


def restore_version(pptx, n):
    """Make version n the current deck again (saved as a new version too). Returns the loaded result."""
    pptx = Path(pptx)
    vdir = _vroot(pptx) / f"v{int(n):03d}"
    if not (vdir / pptx.name).exists():
        raise RuntimeError(f"Version {n} not found.")
    out, name = pptx.parent, pptx.stem
    pic_dir, prev_dir = out / "pictures" / name, out / "previews" / name
    for d in (pic_dir, prev_dir):  # the current pictures/previews belong to the version being replaced
        if d.exists():
            shutil.rmtree(d)
    _copy_deck_files(vdir, name, out, pic_dir, prev_dir)
    if not (vdir / f"{name}.qa.json").exists():
        pptx.with_suffix(".qa.json").unlink(missing_ok=True)
    return save_version(load_result(pptx), f"Restored from v{int(n)}")
