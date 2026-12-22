"""Checks every uploaded PowerPoint, PDF or Word document before anything reads it.

- Size limits (from .env): file size, unpacked size, number of parts, number of slides/pages, picture size.
  This also stops "zip bombs" (a small file that unpacks to gigabytes).
- Password-protected and damaged files are refused with a clear message (a password prompt would otherwise
  block PowerPoint).
- Macros are removed: .pptm/.ppsm/.potm files are saved again as plain .pptx without their macro project
  (vbaProject.bin). Macros are never run either way (office.ps1 disables them while PowerPoint works).
- PDFs (check_pdf): opened with pypdfium2 to tell "password-protected" from "damaged" for certain, page count
  limited, and any JavaScript or attachments inside are reported (nothing in a PDF is ever run or opened).
- Word documents (check_word): the same zip limits as a deck; a password-protected .docx (an encrypted package)
  or .doc (the "encrypted" flag in its header) is refused before Word is ever asked to open it, so no password
  prompt can block it; macros and ActiveX controls are reported (a .docx is only ever read as XML, never run).

check_upload(path, work) returns (path to read, notes for the report) or raises UploadError; it hands a .pdf
to check_pdf and a Word file to check_word, so any kind of upload can go through it.
"""
import os, re, zipfile
from pathlib import Path

OLE_MAGIC = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"   # old binary Office files (and encrypted new ones)
ZIP_MAGIC = b"PK\x03\x04"
OLD_EXT = (".ppt", ".pps", ".pot")
NEW_EXT = (".pptx", ".pptm", ".ppsx", ".ppsm", ".potx", ".potm")
MACRO_EXT = (".pptm", ".ppsm", ".potm")
ODP_EXT = (".odp",)
ODP_MIME = b"application/vnd.oasis.opendocument.presentation"
PDF_EXT = (".pdf",)
PDF_MAGIC = b"%PDF-"
WORD_EXT = (".docx", ".docm", ".dotx", ".dotm")          # read directly, as XML
WORD_OLD_EXT = (".doc", ".dot", ".rtf", ".odt")          # saved as .docx by Word (or LibreOffice) first
ODT_MIME = b"application/vnd.oasis.opendocument.text"
WORD_PASSWORD = ("This Word document is password-protected. Open it in Word, remove the password (File > Info > "
                 "Protect Document > Encrypt with Password), save it, and upload it again.")


class UploadError(ValueError):
    """The file can't be converted; the message says why, in plain words."""


def limit(name, default):
    try:
        return float(os.getenv(name, default))
    except ValueError:
        return float(default)


def _utf16(s):
    return s.encode("utf-16-le")


def _head(path, n=1024):
    """The first n bytes. Reading the whole file to look at its first few bytes would pull up to
    MAX_UPLOAD_MB (200 MB by default) into memory for nothing."""
    with open(path, "rb") as f:
        return f.read(n)


def _contains(path, needles, chunk=1 << 20):
    """True if any of `needles` appears anywhere in the file, read a megabyte at a time so a large
    upload is never held in memory all at once. Overlaps the reads so a match on a boundary is found."""
    longest = max(len(n) for n in needles)
    tail = b""
    with open(path, "rb") as f:
        while block := f.read(chunk):
            buf = tail + block
            if any(n in buf for n in needles):
                return True
            tail = buf[-(longest - 1):] if longest > 1 else b""
    return False


def check_pdf(path, work=None):
    """Checks an uploaded PDF. Returns (path, notes for the report) or raises UploadError."""
    path = Path(path)
    notes = []
    size_mb = path.stat().st_size / 1e6
    max_mb = limit("MAX_UPLOAD_MB", "200")
    if size_mb > max_mb:
        raise UploadError(f"The file is {size_mb:.0f} MB; the limit is {max_mb:.0f} MB (MAX_UPLOAD_MB in .env).")
    if size_mb == 0:
        raise UploadError("The file is empty.")
    if PDF_MAGIC not in _head(path):  # a few PDFs carry junk before the header, so don't demand byte 0
        raise UploadError("This file is damaged or is not a PDF (it can't be opened as one).")
    try:
        import pypdfium2 as pdfium
    except ImportError:
        raise UploadError("Reading PDFs needs the pypdfium2 package: pip install -r requirements.txt")
    try:  # opening it is the only certain way to tell "needs a password" from "damaged"
        doc = pdfium.PdfDocument(str(path))
        try:
            n_pages = len(doc)
        finally:
            doc.close()
    except UploadError:
        raise
    except Exception as e:
        if "password" in str(e).lower():
            raise UploadError("This PDF is password-protected. Open it, remove the password (or print it to a "
                              "new PDF), and upload that copy.")
        raise UploadError("This file is damaged or is not a PDF (it can't be opened as one).")
    if not n_pages:
        raise UploadError("This PDF has no pages.")
    max_pages = limit("MAX_SLIDES", "1000")
    if n_pages > max_pages:
        raise UploadError(f"The PDF has {n_pages} pages; the limit is {max_pages:.0f} (MAX_SLIDES in .env).")
    if _contains(path, (b"/JavaScript", b"/JS")):
        notes.append("The PDF contains JavaScript; it is not carried over (nothing in a PDF is ever run).")
    if _contains(path, (b"/EmbeddedFile",)):
        notes.append("The PDF has files attached to it; they are not carried over.")
    return path, notes


def _check_size(path):
    size_mb = path.stat().st_size / 1e6
    max_mb = limit("MAX_UPLOAD_MB", "200")
    if size_mb > max_mb:
        raise UploadError(f"The file is {size_mb:.0f} MB; the limit is {max_mb:.0f} MB (MAX_UPLOAD_MB in .env).")
    if size_mb == 0:
        raise UploadError("The file is empty.")


def _check_zip_limits(z):
    """Part count, unpacked size and zip-bomb ratio of an Office/OpenDocument package (any kind)."""
    infos = z.infolist()
    if len(infos) > limit("MAX_ZIP_PARTS", "20000"):
        raise UploadError(f"The file has {len(infos)} parts inside; that is more than a real document has.")
    unpacked = sum(i.file_size for i in infos) / 1e6
    max_unpacked = limit("MAX_UNZIPPED_MB", "2000")
    if unpacked > max_unpacked:
        raise UploadError(f"The file unpacks to {unpacked:.0f} MB (limit {max_unpacked:.0f} MB, "
                          "MAX_UNZIPPED_MB in .env).")
    for i in infos:  # a part that packs far tighter than any real picture or XML is a zip bomb
        if i.file_size > 50e6 and i.compress_size and i.file_size / i.compress_size > 200:
            raise UploadError("The file contains a part that unpacks to an unusually large size. "
                              "It was refused for safety.")
    return infos


def _doc_encrypted(path):
    """An old binary .doc: the "fEncrypted" bit of the header (FIB) in its WordDocument stream."""
    import olefile
    with olefile.OleFileIO(str(path)) as ole:
        if not ole.exists("WordDocument"):
            raise UploadError("This file is damaged or is not a Word document (it can't be opened as one).")
        head = ole.openstream("WordDocument").read(12)
    return len(head) >= 12 and bool(int.from_bytes(head[10:12], "little") & 0x0100)


def check_word(path, work=None):
    """Checks an uploaded Word document (.docx/.docm/.dotx/.dotm, or .doc/.dot/.rtf/.odt that Word saves as .docx
    first). Returns (path, notes for the report) or raises UploadError."""
    path = Path(path)
    ext = path.suffix.lower()
    notes = []
    _check_size(path)
    raw_head = _head(path, 16)
    damaged = "This file is damaged or is not a Word document (it can't be opened as one)."
    if ext in (".doc", ".dot"):
        if raw_head.startswith(ZIP_MAGIC):
            raise UploadError(f"This file is a new-format Word document saved with a {ext} name. Rename it to "
                              ".docx.")
        if not raw_head.startswith(OLE_MAGIC):
            if raw_head.lstrip().startswith(b"{\\rtf"):
                return path, notes  # an RTF file named .doc (Word saves these): Word reads it the same way
            raise UploadError(damaged)
        try:
            encrypted = _doc_encrypted(path)
        except UploadError:
            raise
        except Exception:
            raise UploadError(damaged)
        if encrypted:
            raise UploadError(WORD_PASSWORD)
        return path, notes
    if ext == ".rtf":
        if not raw_head.lstrip().startswith(b"{\\rtf"):
            raise UploadError("This file is damaged or is not an RTF document.")
        return path, notes
    if raw_head.startswith(OLE_MAGIC):
        if _contains(path, (_utf16("EncryptedPackage"), _utf16("EncryptedSummary"))):
            raise UploadError(WORD_PASSWORD)
        raise UploadError(f"This file is an old-format Word document saved with a {ext} name. Rename it to .doc, "
                          "or save it as .docx in Word.")
    if not raw_head.startswith(ZIP_MAGIC) or not zipfile.is_zipfile(path):
        raise UploadError(damaged)
    try:
        with zipfile.ZipFile(path) as z:
            infos = _check_zip_limits(z)
            names = {i.filename for i in infos}
            if ext == ".odt":
                if "mimetype" not in names or not z.read("mimetype").strip().startswith(ODT_MIME):
                    raise UploadError("This file is not an OpenDocument text document.")
            elif "[Content_Types].xml" not in names or not any(n.startswith("word/") for n in names):
                raise UploadError("This file is not a Word document (no document part inside).")
            bad = z.testzip()
            if bad:
                raise UploadError(f"This file is damaged (part '{bad}' can't be read). Open it in Word, save it "
                                  "again, and upload that copy.")
    except zipfile.BadZipFile:
        raise UploadError("This file is damaged (it can't be unpacked).")
    if any(n.lower().endswith("vbaproject.bin") for n in names) or ext in (".docm", ".dotm"):
        notes.append("The document contains macros; they are not carried over (nothing in it is ever run).")
    if any(n.startswith("word/activeX/") for n in names):
        notes.append("The document has ActiveX controls (boxes or buttons that run code); they are not carried "
                     "over.")
    return path, notes


def check_upload(path, work):
    path, work = Path(path), Path(work)
    notes = []
    ext = path.suffix.lower()
    if ext in PDF_EXT:
        return check_pdf(path, work)
    if ext in WORD_EXT + WORD_OLD_EXT:
        return check_word(path, work)
    if ext not in OLD_EXT + NEW_EXT + ODP_EXT:
        raise UploadError(f"'{path.name}' is not a PowerPoint, PDF or Word file. Upload .pptx, .ppt, .pptm, "
                          ".ppsx, .pps, .potx, .pot, .odp, .pdf, .docx, .doc, .docm, .dotx, .rtf or .odt.")
    _check_size(path)
    head = _head(path, 8)
    if head.startswith(OLE_MAGIC):
        if _contains(path, (_utf16("EncryptedPackage"), _utf16("EncryptedSummary"))):
            raise UploadError("This PowerPoint is password-protected. Open it in PowerPoint, remove the password "
                              "(File > Info > Protect Presentation), save it, and upload it again.")
        if ext in NEW_EXT:
            raise UploadError(f"This file is an old-format PowerPoint saved with a {ext} name. "
                              "Rename it to .ppt, or save it as .pptx in PowerPoint.")
        return path, notes  # old format: PowerPoint/LibreOffice saves it as .pptx (macros dropped)
    if ext in OLD_EXT and head.startswith(ZIP_MAGIC):
        raise UploadError(f"This file is a new-format PowerPoint saved with a {ext} name. Rename it to .pptx.")
    if not head.startswith(ZIP_MAGIC) or not zipfile.is_zipfile(path):
        raise UploadError("This file is damaged or is not a PowerPoint (it can't be opened as one).")
    odp = ext in ODP_EXT
    try:
        with zipfile.ZipFile(path) as z:
            infos = _check_zip_limits(z)
            names = {i.filename for i in infos}
            if odp:
                if ("content.xml" not in names or "mimetype" not in names
                        or not z.read("mimetype").strip().startswith(ODP_MIME)):
                    raise UploadError("This file is not an OpenDocument Presentation (no slides part inside).")
            elif "[Content_Types].xml" not in names or not any(n.startswith("ppt/") for n in names):
                raise UploadError("This file is not a PowerPoint deck (no slides part inside).")
            bad = z.testzip()
            if bad:
                raise UploadError(f"This file is damaged (part '{bad}' can't be read). Open it in PowerPoint, "
                                  "save it again, and upload that copy.")
            max_slides = limit("MAX_SLIDES", "1000")
            if odp:
                content = z.read("content.xml")
                n_slides = content.count(b"<draw:page ") + content.count(b"<draw:page>")
                macros, activex = [n for n in names if n.startswith(("Basic/", "Scripts/"))], []
            else:
                slides = [n for n in names if re.match(r"ppt/slides/slide\d+\.xml$", n)]
                n_slides = len(slides)
                macros = [n for n in names if n.lower().endswith("vbaproject.bin")]
                activex = [n for n in names if n.startswith("ppt/activeX/")]
            if n_slides > max_slides:
                raise UploadError(f"The deck has {n_slides} slides; the limit is {max_slides:.0f} "
                                  "(MAX_SLIDES in .env).")
    except zipfile.BadZipFile:
        raise UploadError("This file is damaged (it can't be unpacked).")
    if activex:
        notes.append("The deck has ActiveX controls (buttons or boxes that run code); they are not carried over.")
    if odp and macros:
        notes.append("The deck has Basic macros; they are not carried over (nothing is ever run).")
    if not odp and (macros or ext in MACRO_EXT):
        clean = work / (path.stem + "_no_macros.pptx")
        strip_macros(path, clean)
        notes.append("The deck contained macros. They were removed and never run.")
        return clean, notes
    return path, notes


MACRO_TYPES = {
    "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml":
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml":
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    "application/vnd.ms-powerpoint.template.macroEnabled.main+xml":
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml":
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml":
        "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
}


def strip_macros(src, dst):
    """Copy a deck without its macro project, as a plain .pptx."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            name = info.filename
            if name.lower().endswith(("vbaproject.bin", "vbadata.xml")) or name.lower().startswith("ppt/vba"):
                continue
            data = zin.read(name)
            if name == "[Content_Types].xml":
                text = data.decode("utf-8")
                for old, new in MACRO_TYPES.items():
                    text = text.replace(old, new)
                text = re.sub(r'<Override[^>]*PartName="/ppt/vbaProject\.bin"[^>]*/>', "", text)
                text = re.sub(r'<Default[^>]*Extension="bin"[^>]*ContentType="application/vnd\.ms-office\.vbaProject"[^>]*/>',
                              "", text)
                data = text.encode("utf-8")
            elif name.endswith(".rels"):
                text = data.decode("utf-8")
                text = re.sub(r'<Relationship[^>]*Target="[^"]*vbaProject\.bin"[^>]*/>', "", text)
                text = re.sub(r'<Relationship[^>]*Type="[^"]*/(?:vbaProject|wordVbaData|keyMapCustomizations)"[^>]*/>',
                              "", text)
                data = text.encode("utf-8")
            zout.writestr(info, data)
    return dst


def picture_limit():
    """Largest picture (pixels) Pillow will open; bigger ones are refused as decompression bombs."""
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = int(limit("MAX_PICTURE_MEGAPIXELS", "180") * 1e6)
