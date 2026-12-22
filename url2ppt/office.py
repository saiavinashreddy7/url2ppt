"""Everything that opens an Office program goes through here.

- PowerPoint jobs run one at a time, also across processes (the UI, batch runs and the API share one lock
  file), because two automation jobs at once can make PowerPoint fail. A job waits for its turn and is
  retried once if PowerPoint fails.
- Macros never run: office.ps1 (PowerPoint) and word.ps1 (Word) switch macro security to "disable all" while
  they work. Word is used only to save an old .doc/.rtf/.odt as .docx; a .docx itself is read as XML.
- Without PowerPoint, LibreOffice (free, headless) is used when it is installed: old .ppt files are saved
  as .pptx, and slides are exported as pictures through a PDF (needs the pypdfium2 package).
"""
import json, os, shutil, subprocess, time
from pathlib import Path

from filelock import FileLock, Timeout

HERE = Path(__file__).parent
LOCK_FILE = Path(os.getenv("OFFICE_LOCK_FILE", str(HERE.parent / "output" / ".office.lock")))


def _lock():
    LOCK_FILE.parent.mkdir(parents=True, exist_ok=True)
    return FileLock(str(LOCK_FILE))


def powerpoint_available():
    if os.name != "nt" or os.getenv("QA_RENDERER", "auto") == "estimate":
        return False
    try:
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "PowerPoint.Application").Close()
        return True
    except OSError:
        return False


def run_ps(script, args, timeout=300, say=None, retries=1):
    """Run a PowerShell script that drives PowerPoint, one job at a time. Returns its last output line as JSON."""
    cmd = ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(HERE / script)] + \
          [str(a) for a in args]
    wait = int(os.getenv("OFFICE_QUEUE_WAIT", "900"))
    lock = _lock()
    try:
        lock.acquire(timeout=0.2)
    except Timeout:
        (say or (lambda m: None))("Waiting for PowerPoint (another job is using it)...")
        try:
            lock.acquire(timeout=wait)
        except Timeout:
            raise RuntimeError(f"PowerPoint was busy for more than {wait // 60} minutes. Try again later.")
    try:
        err = ""
        for attempt in range(retries + 1):
            try:
                r = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout, encoding="utf-8",
                                   errors="replace")
            except subprocess.TimeoutExpired:
                raise RuntimeError(f"PowerPoint did not finish within {timeout} s (a dialog may be open in "
                                   "PowerPoint, for example a password prompt).")
            if r.returncode == 0 and r.stdout.strip():
                return json.loads(r.stdout.strip().splitlines()[-1])
            err = (r.stderr or r.stdout).strip()[:400]
            if attempt < retries:
                time.sleep(3)
        raise RuntimeError(err or "PowerPoint failed")
    finally:
        lock.release()


class PasswordProtected(RuntimeError):
    """Word (or LibreOffice) could not open the file because it needs a password."""


def word_available():
    if os.name != "nt":
        return False
    try:
        import winreg
        winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Word.Application").Close()
        return True
    except OSError:
        return False


def to_docx(path, out):
    """Old .doc/.rtf/.odt (or a strict .docx) -> .docx with Word, else LibreOffice. Macros are never run."""
    out = Path(out)
    if word_available():
        res = run_ps("word.ps1", ["-Action", "save", "-Path", Path(path).resolve(), "-Out", out.resolve(),
                                  "-Format", "docx"])
        if not res.get("ok"):
            if res.get("error") == "password":
                raise PasswordProtected("password")
            raise RuntimeError(res.get("error") or "Word could not open the file")
        return out
    made = _lo_convert(path, "docx", out.parent / "lo")
    shutil.move(str(made), out)
    return out


# ---------- LibreOffice fallback ----------
def soffice():
    """Path of LibreOffice's soffice, or None."""
    for c in (os.getenv("SOFFICE_PATH"), shutil.which("soffice"),
              r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe", "/usr/bin/soffice",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if c and Path(c).exists():
            return c
    return None


def _lo_convert(path, fmt, out_dir, timeout=300):
    exe = soffice()
    if not exe:
        raise RuntimeError("Neither PowerPoint nor LibreOffice is installed")
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    wait = int(os.getenv("OFFICE_QUEUE_WAIT", "900"))   # without a timeout a stuck job waits for ever
    try:
        lock = _lock()
        lock.acquire(timeout=wait)
    except Timeout:
        raise RuntimeError(f"LibreOffice was busy for more than {wait // 60} minutes. Try again later.")
    try:
        r = subprocess.run([exe, "--headless", "--norestore", "--convert-to", fmt, "--outdir", str(out_dir),
                            str(path)], capture_output=True, text=True, timeout=timeout)
    finally:
        lock.release()
    out = out_dir / (Path(path).stem + "." + fmt.split(":")[0])
    if r.returncode != 0 or not out.exists():
        raise RuntimeError("LibreOffice could not convert the file: " + (r.stderr or r.stdout).strip()[:300])
    return out


def to_pptx(path, out):
    """Old .ppt -> .pptx with PowerPoint, else LibreOffice."""
    if powerpoint_available():
        run_ps("office.ps1", ["-Action", "topptx", "-Path", Path(path).resolve(), "-Out", Path(out).resolve()])
        return Path(out)
    made = _lo_convert(path, "pptx", Path(out).parent)
    if made != Path(out):
        shutil.move(str(made), out)
    return Path(out)


def export_slides(pptx, out_dir, width=1920, say=None):
    """slideNN.png for every slide (PowerPoint, else LibreOffice + pypdfium2). Returns [] when neither works."""
    from .qa import slide_pngs
    out_dir = Path(out_dir)
    if powerpoint_available():
        run_ps("office.ps1", ["-Action", "export", "-Path", Path(pptx).resolve(), "-Out", out_dir.resolve(),
                              "-Width", width], timeout=max(300, 3 * _count_slides(pptx)), say=say)
        return slide_pngs(out_dir)
    if not soffice():
        return []
    try:
        import pypdfium2 as pdfium
    except ImportError:
        return []
    pdf = _lo_convert(pptx, "pdf", out_dir / "_pdf")
    doc = pdfium.PdfDocument(str(pdf))
    for i, page in enumerate(doc, 1):
        scale = width / page.get_width()
        page.render(scale=scale).to_pil().save(out_dir / f"slide{i:02d}.png")
    doc.close()
    shutil.rmtree(out_dir / "_pdf", ignore_errors=True)
    return slide_pngs(out_dir)


def to_pdf(pptx, out_pdf, say=None):
    """Save a deck as PDF (PowerPoint, else LibreOffice)."""
    out_pdf = Path(out_pdf)
    if powerpoint_available():
        run_ps("office.ps1", ["-Action", "pdf", "-Path", Path(pptx).resolve(), "-Out", out_pdf.resolve()],
               timeout=max(300, 3 * _count_slides(pptx)), say=say)
        return out_pdf
    made = _lo_convert(pptx, "pdf", out_pdf.parent)
    if made != out_pdf:
        shutil.move(str(made), out_pdf)
    return out_pdf


def _count_slides(pptx):
    try:
        from pptx import Presentation
        return len(Presentation(str(pptx)).slides)
    except Exception:
        return 100


def renderer_name():
    return "PowerPoint" if powerpoint_available() else "LibreOffice" if soffice() else ""
