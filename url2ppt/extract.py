"""Extract metadata, transcript, resources and (optionally) frames from a YouTube URL."""
import html, os, re, subprocess
from pathlib import Path
import yt_dlp
import imageio_ffmpeg

FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()
URL_RE = re.compile(r"https?://\S+")


def normalize_url(url):
    return url.strip()


def _opts(extra=None):
    o = {"quiet": True, "no_warnings": True}
    o.update(extra or {})
    return o


def get_info(url):
    with yt_dlp.YoutubeDL(_opts({"skip_download": True})) as y:
        return y.extract_info(url, download=False)


def _vtt_to_segments(path):
    segs, cur = [], None
    for line in Path(path).read_text(encoding="utf-8", errors="ignore").splitlines():
        m = re.match(r"(\d+):(\d+):([\d.]+) --> ", line)
        if m:
            cur = int(m[1]) * 3600 + int(m[2]) * 60 + float(m[3])
            continue
        line = re.sub(r"\s+", " ", html.unescape(re.sub(r"<[^>]+>", "", line))).strip()
        if cur is not None and line and not line.startswith(("WEBVTT", "Kind:", "Language:")):
            if not segs or segs[-1]["text"] != line:
                segs.append({"start": cur, "text": line})
    return segs


def get_transcript(url, info, workdir, say=None):
    """Returns list of {start, text}: yt-dlp subtitles, then youtube-transcript-api, else [] (Whisper runs later).

    A failure in one source (for example YouTube's "429 Too Many Requests") moves on to the next one
    instead of stopping the run."""
    say = say or (lambda m: None)
    workdir = Path(workdir)
    try:
        with yt_dlp.YoutubeDL(_opts({
                "skip_download": True, "writesubtitles": True, "writeautomaticsub": True,
                "subtitleslangs": ["en.*", "en"], "subtitlesformat": "vtt",
                "retries": 1, "extractor_retries": 1, "sleep_interval_subtitles": 2,
                "outtmpl": str(workdir / "sub.%(ext)s")})) as y:
            y.download([url])
    except Exception as e:
        say(f"Subtitle download failed ({_short(e)}); trying another way...")
    vtts = list(workdir.glob("sub*.vtt"))
    if vtts:
        segs = _vtt_to_segments(vtts[0])
        if segs:
            return segs
    if "youtube" in (info.get("extractor") or "").lower():
        try:
            from youtube_transcript_api import YouTubeTranscriptApi
            t = YouTubeTranscriptApi().fetch(info["id"])
            return [{"start": s.start, "text": s.text} for s in t]
        except Exception as e:
            say(f"Transcript service failed too ({_short(e)}); the video will be transcribed locally with Whisper.")
    return []


def _short(e):
    msg = re.sub(r"\x1b\[[0-9;]*m", "", str(e)).replace("ERROR:", "").strip()
    return (msg.splitlines() or [""])[0][:120]


def whisper_transcript(video):
    """Free local speech-to-text fallback when no captions exist."""
    from faster_whisper import WhisperModel
    m = WhisperModel(os.getenv("WHISPER_MODEL", "base"), compute_type="int8")
    segs, _ = m.transcribe(str(video))
    return [{"start": s.start, "text": s.text.strip()} for s in segs]


def get_resources(info):
    """Links found in description + chapters."""
    desc = info.get("description") or ""
    return {
        "links": sorted(set(URL_RE.findall(desc))),
        "chapters": [{"start": c["start_time"], "title": c["title"]} for c in info.get("chapters") or []],
        "description": desc,
    }


def download_video(url, workdir):
    out = Path(workdir) / "video.mp4"
    with yt_dlp.YoutubeDL(_opts({
            "format": "bv*[height<=720]+ba/b[height<=720]/b", "merge_output_format": "mp4",
            "outtmpl": str(out), "ffmpeg_location": FFMPEG})) as y:
        y.download([url])
    return out


def screenshots(video, timestamps, outdir):
    outdir = Path(outdir)
    outdir.mkdir(parents=True, exist_ok=True)
    paths = []
    for i, t in enumerate(timestamps):
        p = outdir / f"shot_{i:03d}.jpg"
        subprocess.run([FFMPEG, "-y", "-ss", str(t), "-i", str(video), "-frames:v", "1", "-q:v", "3", str(p)],
                       capture_output=True, check=False)
        if p.exists():
            paths.append((t, p))
    return paths
