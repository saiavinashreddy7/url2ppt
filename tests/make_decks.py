"""Builds the test decks in tests/decks/ (run once; run again to rebuild them).

    .venv\\Scripts\\python tests\\make_decks.py

Made with python-pptx (and PowerPoint for the parts only PowerPoint can make: SmartArt, comments,
an old .ppt with an embedded Excel chart, a password-protected deck):
  features.pptx      bold/italic/colour/underline/superscript inside lines, links, merged cells, a long table,
                     code, 3 columns, a shape diagram, footers, sections, a picture with alt text, a chart,
                     a hidden slide, notes
  features_com.pptx  features.pptx + SmartArt + comments (PowerPoint)
  old_chart.ppt      old format with an embedded Excel chart (PowerPoint)
  protected.pptx     password-protected (must be refused)
  macros.pptm        a macro project inside (must be removed)
  damaged.pptx       a cut-off file (must be refused)
  zipbomb.pptx       a part that unpacks to 60 MB of zeros (must be refused)
  long_120.pptx      120 slides with diagrams (slide order of exact pictures)

Made with reportlab (PDF has no edit API like python-pptx, so these are drawn directly):
  pdf_slides.pdf      a slide-exported-looking landscape PDF: title slide, a two-column slide with a link,
                     a plain bullets slide (real text, not an image)
  pdf_document.pdf    a portrait A4 report: numbered section headings, dense wrapped paragraphs (pdfread.py
                     must read it as a document and split it over several slides)
  pdf_mixed.pdf       a photo page, a ruled table page, a vector-drawn diagram page (pictures/tables/visuals)
  pdf_scanned.pdf     one full-page picture with no text layer, the text baked into the picture itself (the
                     OCR opt-in path)

Word documents, written as raw WordprocessingML, then saved again by Word itself (word.ps1):
  word_report.docx       cover, table of contents, two heading levels + a third, formatting, links (relationship
                         and HYPERLINK field), footnote, comment, bullets, intro + numbered list, code, a merged
                         table, a chart, a picture, tracked changes, hidden text, a text box, a footer
  word_report_word.docx  the same, saved by Word (the XML Word really writes)
  word_report.doc        the same, as Word 97-2003 (the old-format path: Word saves it as .docx first)
  word_plain.docx        no heading styles: bold lines become titles; a very long paragraph
  word_protected.docx    password-protected by Word (must be refused)
  word_damaged.docx      a cut-off file (must be refused)
"""
import io, shutil, subprocess, sys, zipfile
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.util import Inches, Pt
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.lib.units import inch
from reportlab.lib.utils import ImageReader
from reportlab.pdfgen import canvas
from reportlab.platypus import Table, TableStyle
from pypdf import PdfReader, PdfWriter

ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(ROOT.parent))
OUT = ROOT / "decks"


def _layout(prs, name):
    return next(l for l in prs.slide_layouts if l.name == name)


def _footer(slide, text):
    from url2ppt.convert import _footer as put
    put(slide, text)


def features(path):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    s = prs.slides.add_slide(_layout(prs, "Title Slide"))
    s.shapes.title.text = "Feature test deck"
    s.placeholders[1].text = "Every hard case in one file"
    s.notes_slide.notes_text_frame.text = "Cover notes stay."
    cov_img = Image.new("RGB", (400, 200), (10, 120, 200))
    buf = io.BytesIO()
    cov_img.save(buf, "PNG")
    buf.seek(0)
    s.shapes.add_picture(buf, Inches(10.5), Inches(0.3), Inches(2.2), Inches(1.1))

    s = prs.slides.add_slide(_layout(prs, "Title and Content"))
    s.shapes.title.text = "Formatting inside lines"
    tf = s.placeholders[1].text_frame
    p = tf.paragraphs[0]
    for text, style in [("Revenue grew ", {}), ("37 percent", {"b": 1}), (" in the ", {}), ("first", {"i": 1}),
                        (" quarter", {})]:
        r = p.add_run()
        r.text = text
        r.font.bold = bool(style.get("b"))
        r.font.italic = bool(style.get("i"))
    p = tf.add_paragraph()
    r = p.add_run()
    r.text = "Warning: "
    r.font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
    r.font.bold = True
    r = p.add_run()
    r.text = "the old API stops in June"
    p = tf.add_paragraph()
    r = p.add_run()
    r.text = "Read the "
    r = p.add_run()
    r.text = "release notes"
    r.hyperlink.address = "https://example.com/notes"
    r = p.add_run()
    r.text = " and the "
    r = p.add_run()
    r.text = "underlined part"
    r.font.underline = True
    p = tf.add_paragraph()
    r = p.add_run()
    r.text = "Area is x"
    r = p.add_run()
    r.text = "2"
    r._r.get_or_add_rPr().set("baseline", "30000")
    p.level = 1
    _footer(s, "Confidential – test footer")

    s = prs.slides.add_slide(_layout(prs, "Title Only"))
    s.shapes.title.text = "Merged cells"
    rows = [["Region", "Q1", "Q2"]] + [[f"Team {i}", str(i * 3), str(i * 4)] for i in range(1, 13)]
    tb = s.shapes.add_table(len(rows), 3, Inches(0.7), Inches(1.6), Inches(11), Inches(5)).table
    for ri, row in enumerate(rows):
        for ci, v in enumerate(row):
            tb.cell(ri, ci).text = v
    tb.cell(1, 1).merge(tb.cell(1, 2))
    tb.cell(1, 1).text = "Both quarters: 7"
    tb.cell(3, 0).merge(tb.cell(4, 0))
    tb.cell(3, 0).text = "Teams 3 and 4"
    tb.cell(8, 0).merge(tb.cell(9, 0))  # crosses the break between table slides (rows 1-8 | 9-12)
    tb.cell(8, 0).text = "Teams 8 and 9"
    _footer(s, "Confidential – test footer")

    s = prs.slides.add_slide(_layout(prs, "Title Only"))
    s.shapes.title.text = "Code sample"
    box = s.shapes.add_textbox(Inches(0.8), Inches(1.6), Inches(11), Inches(4.5)).text_frame
    code = ["def greet(name):", "    if not name:", "        return 'Hello, world'", "    return f'Hello, {name}'",
            "", "print(greet('Ada'))"]
    for i, line in enumerate(code):
        p = box.paragraphs[0] if i == 0 else box.add_paragraph()
        r = p.add_run()
        r.text = line
        r.font.name = "Consolas"
        r.font.size = Pt(18)

    s = prs.slides.add_slide(_layout(prs, "Title Only"))
    s.shapes.title.text = "Three columns"
    tb = s.shapes.add_textbox(Inches(0.8), Inches(1.6), Inches(11.5), Inches(4.5))
    tb.text_frame._txBody.find("{http://schemas.openxmlformats.org/drawingml/2006/main}bodyPr").set("numCol", "3")
    tags = ["<article>", "<aside>", "<audio>", "<canvas>", "<details>", "<figure>", "<footer>", "<header>",
            "<main>", "<mark>", "<nav>", "<section>"]
    for i, t in enumerate(tags):
        p = tb.text_frame.paragraphs[0] if i == 0 else tb.text_frame.add_paragraph()
        p.text = t

    s = prs.slides.add_slide(_layout(prs, "Title Only"))
    s.shapes.title.text = "How a request flows"
    xs = [0.8, 4.9, 9.0]
    names = ["Browser sends request", "Server builds page", "Browser shows page"]
    boxes = []
    for x, n in zip(xs, names):
        b = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(3), Inches(3.4), Inches(1.4))
        b.text_frame.text = n
        boxes.append(b)
    for a, b in zip(boxes, boxes[1:]):
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0), Inches(0), Inches(1), Inches(1))
        c.begin_connect(a, 3)
        c.end_connect(b, 1)

    s = prs.slides.add_slide(_layout(prs, "Title Only"))
    s.shapes.title.text = "Our office"
    img = Image.new("RGB", (1200, 800), (40, 110, 180))
    d = ImageDraw.Draw(img)
    for i in range(0, 1200, 60):
        d.line([(i, 0), (1200 - i, 800)], fill=(250, 200, 40), width=6)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    buf.seek(0)
    pic = s.shapes.add_picture(buf, Inches(6.5), Inches(1.6), Inches(6), Inches(4))
    pic._element.nvPicPr.cNvPr.set("descr", "Photo of the office entrance")
    tb = s.shapes.add_textbox(Inches(0.8), Inches(1.6), Inches(5.3), Inches(4)).text_frame
    tb.text = "Open from 8 to 18"
    tb.add_paragraph().text = "Parking at the back"

    s = prs.slides.add_slide(_layout(prs, "Title Only"))
    s.shapes.title.text = "Sales by quarter"
    cd = CategoryChartData()
    cd.categories = ["Q1", "Q2", "Q3", "Q4"]
    cd.add_series("2025", (1.5, 2.25, 3.0, 4.75))
    cd.add_series("2026", (2.0, 2.5, 3.5, 5.25))
    s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(1), Inches(1.6), Inches(11), Inches(5), cd)

    s = prs.slides.add_slide(_layout(prs, "Title Only"))
    s.shapes.title.text = "Video"
    vid_buf = io.BytesIO(b"\x00\x00\x00\x18ftypmp42" + b"fake mp4 payload for tests, never played" * 10)
    poster_img = Image.new("RGB", (320, 180), (200, 80, 40))
    poster_buf = io.BytesIO()
    poster_img.save(poster_buf, "PNG")
    poster_buf.seek(0)
    s.shapes.add_movie(vid_buf, Inches(3.5), Inches(1.6), Inches(6), Inches(3.4),
                       poster_frame_image=poster_buf, mime_type="video/mp4")

    s = prs.slides.add_slide(_layout(prs, "Title and Content"))
    s.shapes.title.text = "Backup numbers (hidden)"
    s.placeholders[1].text = "Only for questions: churn 3.1%"
    s._element.set("show", "0")
    s.notes_slide.notes_text_frame.text = "Show only if asked."
    prs.save(path)
    # PowerPoint sections: Intro = slides 1-3, Details = the rest
    from url2ppt.convert import _set_sections, _set_transition
    prs = Presentation(path)
    _set_sections(prs, ["Intro"] * 3 + ["Details"] * (len(prs.slides) - 3))
    _set_transition(prs.slides[1], '<p:transition xmlns:p="http://schemas.openxmlformats.org/'
                                   'presentationml/2006/main" spd="slow"><p:fade/></p:transition>')
    prs.save(path)


def long_deck(path, n=120):
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    for i in range(1, n + 1):
        s = prs.slides.add_slide(_layout(prs, "Title Only"))
        s.shapes.title.text = f"Step {i}"
        a = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(1 + (i % 5)), Inches(2.5), Inches(2.5), Inches(1.5))
        a.text_frame.text = f"Input {i}"
        b = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(7), Inches(2.5 + (i % 3) * 0.5), Inches(3), Inches(1.5))
        b.text_frame.text = f"Output {i * 7}"
        c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(0), Inches(0), Inches(1), Inches(1))
        c.begin_connect(a, 3)
        c.end_connect(b, 1)
    prs.save(path)


def macros(src, dst):
    """A copy of src with a (harmless, fake) macro project, saved as .pptm."""
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "[Content_Types].xml":
                t = data.decode().replace(
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
                    "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml")
                t = t.replace("</Types>", '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/></Types>')
                data = t.encode()
            elif info.filename == "ppt/_rels/presentation.xml.rels":
                data = data.decode().replace("</Relationships>", '<Relationship Id="rIdVba" Type="http://schemas.'
                                             'microsoft.com/office/2006/relationships/vbaProject" '
                                             'Target="vbaProject.bin"/></Relationships>').encode()
            zout.writestr(info, data)
        zout.writestr("ppt/vbaProject.bin", b"\xd0\xcf\x11\xe0fake macro project, never run")


def damaged(src, dst):
    data = Path(src).read_bytes()
    Path(dst).write_bytes(data[: len(data) // 2])


def zipbomb(src, dst):
    shutil.copy(src, dst)
    with zipfile.ZipFile(dst, "a", zipfile.ZIP_DEFLATED) as z:
        z.writestr("ppt/media/huge.bin", b"\0" * 60_000_000)


def pdf_slides(path):
    """A slide-exported-looking landscape PDF: title slide, a two-column slide with a real link, a plain
    bullets slide. Real text throughout -- not an image of text."""
    c = canvas.Canvas(str(path), pagesize=landscape(A4))
    W, H = landscape(A4)

    c.setFont("Helvetica-Bold", 28)
    c.drawString(0.7 * inch, H - 1.6 * inch, "Our Quarterly Results")
    c.setFont("Helvetica", 16)
    c.drawString(0.7 * inch, H - 2.1 * inch, "A look at Q3 2026")
    c.showPage()

    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.7 * inch, H - 0.6 * inch, "Cloud vs On-premise")
    c.setFont("Helvetica-Bold", 16)
    c.drawString(0.7 * inch, H - 1.65 * inch, "Cloud")
    c.drawString(5.5 * inch, H - 1.65 * inch, "On-premise")
    c.setFont("Helvetica", 12)
    for i, (left, right) in enumerate([("Pay monthly", "One-off cost of 40000 USD"),
                                       ("Scales fast", "Full control"),
                                       ("99.9% uptime guaranteed", "Needs its own IT staff")]):
        y = H - 2.05 * inch - i * 0.35 * inch
        c.drawString(0.7 * inch, y, f"- {left}")
        c.drawString(5.5 * inch, y, f"- {right}")
    c.setFont("Helvetica", 11)
    link_y = 0.7 * inch
    c.drawString(0.7 * inch, link_y, "See the full comparison guide")
    c.linkURL("https://example.com/guide", (0.7 * inch, link_y - 0.2 * inch, 3 * inch, link_y + 0.2 * inch),
             relative=0)
    c.showPage()

    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.7 * inch, H - 0.6 * inch, "Key Takeaways")
    c.setFont("Helvetica", 14)
    for i, line in enumerate(["Revenue grew 37 percent in Q3", "Customer churn fell to 4 percent",
                              "Launched the new mobile app", "Hired 12 engineers this quarter"]):
        c.drawString(0.9 * inch, H - 1.65 * inch - i * 0.4 * inch, f"\u2022 {line}")
    c.showPage()
    c.save()


def pdf_document(path):
    """A portrait A4 report: numbered section headings, dense wrapped paragraphs. Must read as a document
    (not slide-shaped) and split its long text over several slides."""
    c = canvas.Canvas(str(path), pagesize=A4)
    W, H = A4
    c.setFont("Helvetica-Bold", 20)
    c.drawString(0.8 * inch, H - 1 * inch, "Annual Report: Operations Review")
    body = ("This section describes the operations review for the fiscal year, covering staffing, budget "
           "allocation, and the rollout of the new logistics platform across all regional warehouses. The "
           "team completed migration of 14 facilities ahead of schedule, reducing average order processing "
           "time by 22 percent compared to the prior year.")
    y = H - 1.5 * inch
    import textwrap
    for n in range(1, 11):
        if y < 1.2 * inch:
            c.showPage()
            y = H - 1 * inch
        c.setFont("Helvetica-Bold", 13)
        c.drawString(0.8 * inch, y, f"{n}. Section heading {n}")
        y -= 0.3 * inch
        c.setFont("Helvetica", 11)
        for line in textwrap.wrap(body, 95):
            c.drawString(0.8 * inch, y, line)
            y -= 0.22 * inch
        y -= 0.25 * inch
    c.showPage()
    c.save()


def pdf_mixed(path):
    """A photo page, a ruled table page, a vector-drawn diagram page (pictures/tables/visuals)."""
    photo = Image.new("RGB", (300, 200))
    px = photo.load()
    for x in range(300):
        for y in range(200):
            px[x, y] = (x % 256, y % 256, (x + y) % 256)

    c = canvas.Canvas(str(path), pagesize=landscape(A4))
    W, H = landscape(A4)

    c.setFont("Helvetica-Bold", 28)
    c.drawString(0.7 * inch, H - 1 * inch, "Product Photo")
    c.drawImage(ImageReader(photo), 1 * inch, H - 4.5 * inch, width=4 * inch, height=2.67 * inch)
    c.showPage()

    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.7 * inch, H - 1 * inch, "Quarterly Numbers")
    data = [["Quarter", "Revenue", "Profit"], ["Q1", "120000", "15000"],
           ["Q2", "135000", "19000"], ["Q3", "142000", "21000"]]
    t = Table(data, colWidths=[1.5 * inch, 1.5 * inch, 1.5 * inch])
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 1, colors.black),
                           ("FONT", (0, 0), (-1, 0), "Helvetica-Bold")]))
    t.wrapOn(c, W, H)
    t.drawOn(c, 0.7 * inch, H - 3.5 * inch)
    c.showPage()

    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.7 * inch, H - 1 * inch, "Process Flow")
    boxes = [("Start", 1 * inch), ("Review", 3.3 * inch), ("Ship", 5.6 * inch)]
    cy = H - 2.3 * inch
    for label, x in boxes:
        c.rect(x, cy, 1.6 * inch, 0.7 * inch, stroke=1, fill=0)
        c.setFont("Helvetica", 12)
        c.drawCentredString(x + 0.8 * inch, cy + 0.3 * inch, label)
    for i in range(len(boxes) - 1):
        x0 = boxes[i][1] + 1.6 * inch
        x1 = boxes[i + 1][1]
        c.line(x0, cy + 0.35 * inch, x1, cy + 0.35 * inch)
    c.showPage()
    c.save()


def pdf_pagesizes(path):
    """Two pages of very different sizes, each with a labelled vector diagram. The deck takes the larger
    page's size, so the small page's picture is only cropped correctly if each page is scaled by its own
    size -- otherwise the labels fall outside the crop and the OCR check stops finding them."""
    c = canvas.Canvas(str(path), pagesize=landscape(A4))
    W, H = landscape(A4)
    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.7 * inch, H - 1 * inch, "Wide Page Diagram")
    for label, x in (("Alpha", 1 * inch), ("Bravo", 3.3 * inch), ("Charlie", 5.6 * inch)):
        c.rect(x, H - 3 * inch, 1.6 * inch, 0.7 * inch, stroke=1, fill=0)
        c.setFont("Helvetica", 12)
        c.drawCentredString(x + 0.8 * inch, H - 2.75 * inch, label)
    c.line(2.6 * inch, H - 2.65 * inch, 3.3 * inch, H - 2.65 * inch)
    c.showPage()

    small = (380, 260)  # points: far smaller than the first page
    c.setPageSize(small)
    sw, sh = small
    c.setFont("Helvetica-Bold", 13)
    c.drawString(20, sh - 30, "Small Page Diagram")
    for label, x in (("Delta", 20), ("Echo", 150), ("Foxtrot", 265)):
        c.rect(x, sh - 120, 90, 40, stroke=1, fill=0)
        c.setFont("Helvetica", 10)
        c.drawCentredString(x + 45, sh - 105, label)
    c.line(110, sh - 100, 150, sh - 100)
    c.showPage()
    c.save()


def pdf_protected(path):
    """A one-page PDF, password-protected with pypdf (mirrors protected.pptx): must be refused with a clear
    "password-protected" message, via pypdfium2, before pdfplumber ever tries to read its content."""
    buf = io.BytesIO()
    c = canvas.Canvas(buf, pagesize=A4)
    c.setFont("Helvetica-Bold", 20)
    c.drawString(1 * inch, 10 * inch, "Protected")
    c.showPage()
    c.save()
    buf.seek(0)
    writer = PdfWriter()
    for page in PdfReader(buf).pages:
        writer.add_page(page)
    writer.encrypt(user_password="secret")
    with open(path, "wb") as f:
        writer.write(f)


def pdf_badtable(path):
    """A ruled table whose header row is entirely blank: _table_dict (pdfread.py) must reject it (an empty
    header is never trusted as real data) and fall back to an exact picture of the region instead."""
    c = canvas.Canvas(str(path), pagesize=landscape(A4))
    W, H = landscape(A4)
    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.7 * inch, H - 1 * inch, "Untitled Grid")
    data = [["", "", ""], ["Q1", "120000", "15000"], ["Q2", "135000", "19000"]]
    t = Table(data, colWidths=[1.5 * inch, 1.5 * inch, 1.5 * inch])
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 1, colors.black)]))
    t.wrapOn(c, W, H)
    t.drawOn(c, 0.7 * inch, H - 3.5 * inch)
    c.showPage()
    c.save()


def pdf_blankcols(path):
    """A ruled table with a real header but a blank gutter column on each side (_table_dict must drop a
    column that is blank in every row, so the real text column isn't squeezed narrower than it needs
    to be -- a real deck with this shape overflowed the slide before the fix)."""
    c = canvas.Canvas(str(path), pagesize=landscape(A4))
    W, H = landscape(A4)
    c.setFont("Helvetica-Bold", 22)
    c.drawString(0.7 * inch, H - 1 * inch, "Settings")
    data = [["", "Setting", ""], ["", "Contextual prompts", ""], ["", "Prefixes and instructions", ""],
            ["", "Fine-tuning and custom prompts", ""]]
    t = Table(data, colWidths=[0.6 * inch, 6 * inch, 0.6 * inch])
    t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 1, colors.black)]))
    t.wrapOn(c, W, H)
    t.drawOn(c, 0.7 * inch, H - 3.5 * inch)
    c.showPage()
    c.save()


def pdf_scanned(path):
    """One full-page picture with no text layer, with real readable text baked into the picture itself
    (the OCR opt-in must be able to read it; without it, the page is just kept as a picture)."""
    W, H = 1240, 1754  # A4 at ~150 dpi
    im = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(im)
    try:
        font = ImageFont.truetype("arial.ttf", 48)
    except Exception:
        font = ImageFont.load_default()
    d.text((100, 150), "Scanned Report Title", fill=(0, 0, 0), font=font)
    d.text((100, 250), "This page was scanned from paper.", fill=(0, 0, 0), font=font)
    c = canvas.Canvas(str(path), pagesize=A4)
    Wp, Hp = A4
    c.drawImage(ImageReader(im), 0, 0, width=Wp, height=Hp)
    c.showPage()
    c.save()


# ---------- Word documents ----------
# Built as raw WordprocessingML (python-docx isn't a dependency, and raw XML gives exact control over the tricky
# parts: tracked changes, fields, a text box with its VML fallback copy, a table of contents, merged cells);
# then saved again by Word itself (word.ps1), so the reader also sees the XML Word really writes.
W_NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
        'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
        'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
        'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" '
        'mc:Ignorable=""')
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
WORD_STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
 <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
 <w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/>
  <w:rPr><w:sz w:val="56"/></w:rPr></w:style>
 <w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/></w:style>
 <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/>
  <w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>
 <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/>
  <w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>
 <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/>
  <w:pPr><w:outlineLvl w:val="2"/></w:pPr><w:rPr><w:b/></w:rPr></w:style>
 <w:style w:type="paragraph" w:styleId="ListBullet"><w:name w:val="List Bullet"/><w:basedOn w:val="Normal"/>
  <w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
 <w:style w:type="paragraph" w:styleId="Code"><w:name w:val="Code"/><w:basedOn w:val="Normal"/>
  <w:rPr><w:rFonts w:ascii="Consolas" w:hAnsi="Consolas"/></w:rPr></w:style>
 <w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/></w:style>
 <w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/></w:style>
 <w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/></w:style>
 <w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>
  <w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>
 <w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/>
  <w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style>
 <w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/></w:style>
</w:styles>"""
WORD_NUMBERING = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
 <w:abstractNum w:abstractNumId="0">
  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
  <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
 </w:abstractNum>
 <w:abstractNum w:abstractNumId="1">
  <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>
  <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2."/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
 </w:abstractNum>
 <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
 <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
</w:numbering>"""
WORD_SETTINGS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
 <w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>
</w:settings>"""


def _wr(text, rpr=""):
    """One run of text (spaces kept)."""
    from xml.sax.saxutils import escape
    return f'<w:r>{"<w:rPr>" + rpr + "</w:rPr>" if rpr else ""}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def _wp(runs, style="", extra_ppr=""):
    ppr = (f'<w:pStyle w:val="{style}"/>' if style else "") + extra_ppr
    return f'<w:p>{"<w:pPr>" + ppr + "</w:pPr>" if ppr else ""}{runs}</w:p>'


def _wtc(text, span=1, vmerge=None):
    tcpr = (f'<w:gridSpan w:val="{span}"/>' if span > 1 else "") + \
        ('<w:vMerge w:val="restart"/>' if vmerge == "restart" else "<w:vMerge/>" if vmerge == "continue" else "")
    return f'<w:tc>{"<w:tcPr>" + tcpr + "</w:tcPr>" if tcpr else ""}{_wp(_wr(text) if text else "")}</w:tc>'


def _inline(rid, cx, cy, n, uri, inner, descr=""):
    return (f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/>'
            f'<wp:docPr id="{n}" name="Object {n}" descr="{descr}"/><a:graphic><a:graphicData uri="{uri}">{inner}'
            f'</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')


def _docx_package(path, body, rels, parts, overrides):
    """Write a .docx: body XML, document relationships [(id, type, target, external)], extra parts {name: bytes}
    and their content types {"/name": type}."""
    ct = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          '<Default Extension="xml" ContentType="application/xml"/>',
          '<Default Extension="png" ContentType="image/png"/>',
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.'
          'wordprocessingml.document.main+xml"/>',
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.'
          'wordprocessingml.styles+xml"/>',
          '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.'
          'wordprocessingml.numbering+xml"/>',
          '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.'
          'wordprocessingml.settings+xml"/>'] + \
         [f'<Override PartName="{k}" ContentType="{v}"/>' for k, v in overrides.items()]
    rels = [("rIdStyles", "styles", "styles.xml", False), ("rIdNumbering", "numbering", "numbering.xml", False),
            ("rIdSettings", "settings", "settings.xml", False)] + rels
    doc_rels = "".join(f'<Relationship Id="{i}" Type="{REL}{t}" Target="{tg}"'
                       f'{" TargetMode=\"External\"" if ext else ""}/>' for i, t, tg, ext in rels)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns='
                   '"http://schemas.openxmlformats.org/package/2006/content-types">' + "".join(ct) + "</Types>")
        z.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns='
                   '"http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="'
                   + REL + 'officeDocument" Target="word/document.xml"/></Relationships>')
        z.writestr("word/document.xml", f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document '
                   f'{W_NS}><w:body>{body}</w:body></w:document>')
        z.writestr("word/_rels/document.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + doc_rels + "</Relationships>")
        z.writestr("word/styles.xml", WORD_STYLES)
        z.writestr("word/numbering.xml", WORD_NUMBERING)
        z.writestr("word/settings.xml", WORD_SETTINGS)
        for name, data in parts.items():
            z.writestr(name, data)


def word_report(path):
    """A structured report: Title/Subtitle cover, a table of contents (left out), Heading 1 sections with
    Heading 2 slides and a Heading 3 (a bold line), bold/italic/colour, a link and a HYPERLINK field, a footnote,
    a comment, bullets with two levels, an intro + numbered list + closing line (must land on separate slides),
    code, a table with a horizontal and a vertical merge, a chart, a picture with alt text and a caption,
    tracked changes, hidden text, a soft line break, a text box with its VML fallback copy (must appear once),
    and a page footer."""
    from pptx.chart.xmlwriter import ChartXmlWriter
    cd = CategoryChartData()
    cd.categories = ["Q1", "Q2", "Q3", "Q4"]
    cd.add_series("Revenue", (3.1, 3.4, 3.9, 4.6))
    chart_xml = ChartXmlWriter(XL_CHART_TYPE.COLUMN_CLUSTERED, cd).xml
    im = Image.new("RGB", (800, 500), (236, 242, 250))
    d = ImageDraw.Draw(im)
    for i, (x, y) in enumerate([(60, 60), (430, 60), (60, 280), (430, 280)]):
        d.rectangle([x, y, x + 310, y + 160], outline=(30, 60, 120), width=6, fill=(200 - 30 * i, 220, 240))
    buf = io.BytesIO()
    im.save(buf, "PNG")

    textbox = ('<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor distT="0" distB="0" '
               'distL="114300" distR="114300" simplePos="0" relativeHeight="251659264" behindDoc="0" locked="0" '
               'layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column">'
               '<wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0'
               '</wp:posOffset></wp:positionV><wp:extent cx="2743200" cy="457200"/><wp:wrapSquare wrapText='
               '"bothSides"/><wp:docPr id="20" name="Text Box 1"/><a:graphic><a:graphicData uri="http://schemas.'
               'microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
               '<a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="457200"/></a:xfrm><a:prstGeom prst="rect">'
               '<a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>' + _wp(_wr("Callout: inventory is up"))
               + '</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor>'
               '</w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape id="tb1" style="width:216pt;height:36pt" '
               'type="#_x0000_t202"><v:textbox><w:txbxContent>' + _wp(_wr("Callout: inventory is up")) +
               '</w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>')
    picture = _inline("rIdImg1", 3657600, 2286000, 11, "http://schemas.openxmlformats.org/drawingml/2006/picture",
                      '<pic:pic><pic:nvPicPr><pic:cNvPr id="0" name="plan.png"/><pic:cNvPicPr/></pic:nvPicPr>'
                      '<pic:blipFill><a:blip r:embed="rIdImg1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
                      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="2286000"/></a:xfrm>'
                      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>',
                      descr="Warehouse floor plan")
    chart = _inline("rIdChart1", 5486400, 3200400, 12, "http://schemas.openxmlformats.org/drawingml/2006/chart",
                    '<c:chart r:id="rIdChart1"/>')
    table = ('<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="0" w:type="auto"/>'
             '<w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" w:noHBand="0" '
             'w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="2000"/>'
             '<w:gridCol w:w="2000"/></w:tblGrid>'
             '<w:tr>' + _wtc("Region") + _wtc("2025") + _wtc("2026") + '</w:tr>'
             '<w:tr>' + _wtc("North") + _wtc("4.1") + _wtc("4.8") + '</w:tr>'
             '<w:tr>' + _wtc("South", vmerge="restart") + _wtc("3.2") + _wtc("3.9") + '</w:tr>'
             '<w:tr>' + _wtc("", vmerge="continue") + _wtc("3.3") + _wtc("4.0") + '</w:tr>'
             '<w:tr>' + _wtc("Combined total", span=2) + _wtc("16.7") + '</w:tr></w:tbl>')
    body = "".join([
        _wp(_wr("Annual Operations Report"), "Title"),
        _wp(_wr("Fiscal year 2026 review"), "Subtitle"),
        _wp(_wr("Prepared by the Operations Team")),
        '<w:sdt><w:sdtPr><w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/>'
        '</w:docPartObj></w:sdtPr><w:sdtContent>' + _wp(_wr("Contents"), "TOCHeading")
        + _wp(_wr("Overview 2"), "TOC1") + _wp(_wr("Results 4"), "TOC1") + '</w:sdtContent></w:sdt>',
        _wp(_wr("Overview"), "Heading1"),
        _wp(_wr("This report covers ") + _wr("revenue growth", "<w:b/>") + _wr(", ")
            + _wr("customer retention", "<w:i/>") + _wr(" and ") + _wr("risk areas", '<w:color w:val="C00000"/>')
            + _wr(". See the ") + '<w:hyperlink r:id="rIdLink1">' + _wr("company site", '<w:rStyle w:val="Hyperlink"/>')
            + '</w:hyperlink>' + _wr(" for details.")
            + '<w:commentRangeStart w:id="0"/>' + _wr(" All figures are in millions.") + '<w:commentRangeEnd w:id="0"/>'
            + '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="1"/></w:r>'
            + '<w:r><w:commentReference w:id="0"/></w:r>'),
        _wp(_wr("Goals"), "Heading2"),
        _wp(_wr("Grow recurring revenue"), "ListBullet"),
        _wp(_wr("Enterprise renewals"), "ListBullet", '<w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>'),
        _wp(_wr("Reduce churn below 3 percent"), "ListBullet"),
        _wp(_wr("Rollout steps"), "Heading2"),
        _wp(_wr("The rollout follows these steps:")),
        _wp(_wr("Pilot with two regions"), "", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'),
        _wp(_wr("Train the support team"), "", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'),
        _wp(_wr("Launch everywhere"), "", '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>'),
        _wp(_wr("Each step has a named owner.")),
        _wp(_wr("Code sample"), "Heading2"),
        _wp(_wr("def total(xs):"), "Code"),
        _wp(_wr("    return sum(xs)"), "Code"),
        _wp(_wr("Results"), "Heading1"),
        _wp(_wr("Regional numbers"), "Heading2"),
        _wp(_wr("Revenue by region, in millions:")),
        table,
        _wp(_wr("North grew fastest.")),
        _wp(_wr("Growth chart"), "Heading2"),
        _wp(chart),
        _wp(_wr("Field photo"), "Heading2"),
        _wp(picture),
        _wp(_wr("Figure 1: The new warehouse layout"), "Caption"),
        _wp(_wr("Tracked edits"), "Heading2"),
        _wp(_wr("The ") + '<w:del w:id="1" w:author="Editor" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>'
            'draft budget</w:delText></w:r></w:del><w:ins w:id="2" w:author="Editor" w:date="2026-01-01T00:00:00Z">'
            + _wr("approved budget") + '</w:ins>' + _wr(" is final.")),
        _wp(_wr("Visible words ") + _wr("SECRET NOTE", "<w:vanish/>") + _wr("stay.")),
        _wp(_wr("Read the ") + '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space='
            '"preserve"> HYPERLINK "https://example.com/policy" </w:instrText></w:r><w:r><w:fldChar w:fldCharType='
            '"separate"/></w:r>' + _wr("travel policy", '<w:rStyle w:val="Hyperlink"/>')
            + '<w:r><w:fldChar w:fldCharType="end"/></w:r>' + _wr(" before booking.")),
        _wp(_wr("Line one of the address") + "<w:r><w:br/></w:r>" + _wr("Line two of the address")),
        _wp(_wr("A note beside the numbers.") + textbox),
        _wp(_wr("Next steps detail"), "Heading3"),
        _wp(_wr("Review again in Q3.")),
        '<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter1"/><w:pgSz w:w="12240" w:h="15840"/>'
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" '
        'w:gutter="0"/></w:sectPr>',
    ])
    w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    footnotes = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes {w}>'
                 '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
                 '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r>'
                 '</w:p></w:footnote><w:footnote w:id="1"><w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>'
                 '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r>'
                 + _wr(" Figures are unaudited.") + '</w:p></w:footnote></w:footnotes>')
    comments = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments {w}><w:comment w:id="0" '
                'w:author="Reviewer" w:date="2026-01-01T00:00:00Z" w:initials="R">'
                + _wp(_wr("Check these numbers")) + '</w:comment></w:comments>')
    footer = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr {w}>' + \
        _wp(_wr("Company Confidential")) + '</w:ftr>'
    wml = "application/vnd.openxmlformats-officedocument.wordprocessingml."
    _docx_package(path, body,
                  [("rIdLink1", "hyperlink", "https://example.com/ops", True),
                   ("rIdImg1", "image", "media/image1.png", False),
                   ("rIdChart1", "chart", "charts/chart1.xml", False),
                   ("rIdFootnotes", "footnotes", "footnotes.xml", False),
                   ("rIdComments", "comments", "comments.xml", False),
                   ("rIdFooter1", "footer", "footer1.xml", False)],
                  {"word/media/image1.png": buf.getvalue(), "word/charts/chart1.xml": chart_xml,
                   "word/footnotes.xml": footnotes, "word/comments.xml": comments, "word/footer1.xml": footer},
                  {"/word/charts/chart1.xml": "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
                   "/word/footnotes.xml": wml + "footnotes+xml", "/word/comments.xml": wml + "comments+xml",
                   "/word/footer1.xml": wml + "footer+xml"})


def word_plain(path):
    """No heading styles at all (common in real documents): short all-bold lines must become the slide titles,
    and a paragraph far too long for one slide must be broken at sentence ends with no words changed."""
    long_para = " ".join(f"Sentence {i} of the long paragraph explains one more detail about the plan." for i in
                         range(1, 16))
    body = "".join([
        _wp(_wr("Background", "<w:b/>")),
        _wp(_wr("The team reviewed the vendor options during the spring.")),
        _wp(_wr(long_para)),
        _wp(_wr("Decision", "<w:b/>")),
        _wp(_wr("We chose the second vendor for its support terms.")),
        _wp(_wr("A bold phrase", "<w:b/>") + _wr(" inside a normal line is not a heading.")),
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>',
    ])
    _docx_package(path, body, [], {}, {})


def word_damaged(src, dst):
    data = Path(src).read_bytes()
    Path(dst).write_bytes(data[: len(data) // 3])


def word_saved_by_word(src, dst, fmt="docx", password=""):
    """Save a document again with Word itself (word.ps1), to get the XML (or .doc) Word really writes."""
    from url2ppt import office
    if not office.word_available():
        print(f"Word is not installed: {Path(dst).name} not made")
        return False
    args = ["-Action", "save", "-Path", Path(src).resolve(), "-Out", Path(dst).resolve(), "-Format", fmt]
    res = office.run_ps("word.ps1", args + (["-Password", password] if password else []), timeout=180)
    if not res.get("ok"):
        print(f"Word could not save {Path(dst).name}: {res}")
        return False
    return True


if __name__ == "__main__":
    OUT.mkdir(parents=True, exist_ok=True)
    features(str(OUT / "features.pptx"))
    long_deck(str(OUT / "long_120.pptx"))
    macros(OUT / "features.pptx", OUT / "macros.pptm")
    damaged(OUT / "features.pptx", OUT / "damaged.pptx")
    zipbomb(OUT / "features.pptx", OUT / "zipbomb.pptx")
    pdf_slides(OUT / "pdf_slides.pdf")
    pdf_document(OUT / "pdf_document.pdf")
    pdf_mixed(OUT / "pdf_mixed.pdf")
    pdf_scanned(OUT / "pdf_scanned.pdf")
    pdf_protected(OUT / "pdf_protected.pdf")
    pdf_badtable(OUT / "pdf_badtable.pdf")
    pdf_blankcols(OUT / "pdf_blankcols.pdf")
    pdf_pagesizes(OUT / "pdf_pagesizes.pdf")
    word_report(OUT / "word_report.docx")
    word_plain(OUT / "word_plain.docx")
    word_damaged(OUT / "word_report.docx", OUT / "word_damaged.docx")
    word_saved_by_word(OUT / "word_report.docx", OUT / "word_report_word.docx")
    word_saved_by_word(OUT / "word_report.docx", OUT / "word_report.doc", fmt="doc")
    word_saved_by_word(OUT / "word_report.docx", OUT / "word_protected.docx", password="secret")
    r = subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File",
                        str(ROOT / "make_com.ps1"), "-Dir", str(OUT)], capture_output=True, text=True)
    print(r.stdout.strip() or r.stderr.strip()[:500])
    for p in sorted(OUT.iterdir()):
        print(f"{p.name:22} {p.stat().st_size // 1024:6} KB")
