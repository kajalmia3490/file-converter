"""
File conversion engine — pure Python, no LibreOffice / MS Word / Poppler needed.
Supported:
  Word (.docx) <-> PDF
  PDF -> Excel (.xlsx), Excel -> PDF, Excel <-> CSV, CSV -> PDF
  PDF -> Image (JPG/PNG/JPEG, ZIP if multiple pages), Image -> PDF
  Image <-> Image (JPG/JPEG/PNG/WebP/BMP/GIF/TIFF)
  PDF -> TXT (bonus)

PDF generation uses fpdf2 + HarfBuzz text shaping with the bundled
Hind Siliguri font (fonts/), so Bengali (and other complex scripts)
render correctly — unlike simple Helvetica/reportlab output.
"""
import io
import os
import tempfile
import zipfile
from xml.sax.saxutils import escape

IMAGE_EXTS = {"jpg", "jpeg", "png", "webp", "bmp", "gif", "tiff", "tif"}
_FONT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fonts")


# ---------------------------------------------------------------- PDF helper
def _make_pdf(title=""):
    """Create an fpdf2 document with the bundled Unicode (Bengali) font."""
    from fpdf import FPDF

    pdf = FPDF(orientation="portrait", unit="mm", format="A4")
    pdf.set_margins(18, 18, 18)
    pdf.set_auto_page_break(True, margin=18)
    pdf.set_title(title or "Converted document")

    reg = os.path.join(_FONT_DIR, "HindSiliguri-Regular.ttf")
    bold = os.path.join(_FONT_DIR, "HindSiliguri-Bold.ttf")
    if os.path.exists(reg) and os.path.exists(bold):
        pdf.add_font("Hind", "", reg)
        pdf.add_font("Hind", "B", bold)
        pdf.add_font("Hind", "I", reg)   # no true italic in Hind Siliguri
        pdf.add_font("Hind", "BI", bold)
        pdf.family = "Hind"
    else:  # fallback: core font (English only) — fonts/ should be in the repo
        pdf.family = "helvetica"
    try:
        pdf.set_text_shaping(True)  # HarfBuzz: correct Bengali conjuncts/matras
    except Exception:
        pass
    return pdf


def _add_table(pdf, rows, font_size=10, header=True, weights=None):
    """Render rows (list[list[str]]) as a styled table that spans pages."""
    from fpdf.fonts import FontFace

    if not rows:
        return
    ncols = max(len(r) for r in rows)
    if ncols == 0:
        return
    rows = [(list(r) + [""] * ncols)[:ncols] for r in rows]

    if weights and len(weights) == ncols:
        total = float(sum(weights)) or 1
        col_widths = tuple(w / total * 100 for w in weights)
    else:
        col_widths = tuple(100 / ncols for _ in range(ncols))

    head_style = FontFace(family=pdf.family, emphasis="B", color=255,
                          fill_color=(68, 114, 196), size_pt=font_size)
    cell_style = FontFace(family=pdf.family, size_pt=font_size)
    with pdf.table(headings_style=head_style if header else cell_style,
                   text_align="LEFT", line_height=max(5.0, font_size * 0.62),
                   first_row_as_headings=header, col_widths=col_widths) as table:
        for r_i, row in enumerate(rows):
            tr = table.row()
            for val in row:
                txt = "" if val is None else str(val).replace("\r", " ").replace("\n", " ")
                tr.cell(txt, style=head_style if (header and r_i == 0) else cell_style)


# ---------------------------------------------------------------- images
def convert_image(in_path, out_path, target_ext):
    """Convert any image to another image format (or PDF)."""
    from PIL import Image, ImageOps

    target_ext = target_ext.lower().lstrip(".")
    if target_ext == "jpeg":
        target_ext = "jpg"

    with Image.open(in_path) as im:
        try:
            im.seek(0)
        except EOFError:
            pass
        im = ImageOps.exif_transpose(im)  # respect phone photo rotation

        if target_ext == "pdf":
            if im.mode in ("RGBA", "LA", "P"):
                src = im.convert("RGBA")
                bg = Image.new("RGB", src.size, (255, 255, 255))
                bg.paste(src, mask=src.split()[-1])
                im = bg
            else:
                im = im.convert("RGB")
            im.save(out_path, "PDF", resolution=200.0)
            return out_path

        fmt_map = {"jpg": "JPEG", "png": "PNG", "webp": "WEBP",
                   "bmp": "BMP", "gif": "GIF", "tiff": "TIFF"}
        fmt = fmt_map[target_ext]

        if fmt == "JPEG":
            if im.mode in ("RGBA", "LA") or (im.mode == "P" and "transparency" in im.info):
                src = im.convert("RGBA")
                bg = Image.new("RGB", src.size, (255, 255, 255))
                bg.paste(src, mask=src.split()[-1])
                im = bg
            elif im.mode in ("P", "CMYK") or im.mode != "RGB":
                im = im.convert("RGB")
            im.save(out_path, fmt, quality=95, optimize=True)
        elif fmt == "WEBP":
            if im.mode == "P":
                im = im.convert("RGBA")
            im.save(out_path, fmt, quality=92)
        elif fmt == "BMP":
            if im.mode in ("RGBA", "P", "LA"):
                im = im.convert("RGB")
            im.save(out_path, fmt)
        elif fmt == "GIF":
            if im.mode not in ("P", "L"):
                im = im.convert("P", palette=Image.ADAPTIVE)
            im.save(out_path, fmt)
        elif fmt == "TIFF":
            im.save(out_path, fmt)
        else:  # PNG
            if im.mode == "CMYK":
                im = im.convert("RGB")
            im.save(out_path, fmt, optimize=True)
    return out_path


def pdf_to_image(in_path, out_path, target_ext):
    """
    Render PDF pages to images with PyMuPDF (no Poppler needed).
    Single page -> single image. Multi page -> ZIP of images.
    """
    import fitz  # PyMuPDF

    target_ext = target_ext.lower().lstrip(".")
    if target_ext == "jpeg":
        target_ext = "jpg"
    pil_fmt = {"jpg": "JPEG", "png": "PNG", "webp": "WEBP"}.get(target_ext, "JPEG")

    doc = fitz.open(in_path)
    if len(doc) == 0:
        raise ValueError("PDF file khali / page nai.")
    if len(doc) == 1:
        pix = doc[0].get_pixmap(dpi=200)
        _pix_to_pil(pix).save(out_path, pil_fmt,
                             quality=92 if pil_fmt == "JPEG" else None)
        doc.close()
        return out_path

    zip_path = os.path.splitext(out_path)[0] + ".zip"
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, page in enumerate(doc, start=1):
            pix = page.get_pixmap(dpi=200)
            buf = io.BytesIO()
            _pix_to_pil(pix).save(buf, pil_fmt,
                                  quality=92 if pil_fmt == "JPEG" else None)
            zf.writestr(f"page-{i:03d}.{target_ext}", buf.getvalue())
    doc.close()
    return zip_path


def _pix_to_pil(pix):
    from PIL import Image
    mode = "RGB" if pix.n < 4 else "RGBA"
    return Image.frombytes(mode, (pix.width, pix.height), pix.samples)


def image_to_pdf(in_path, out_path):
    return convert_image(in_path, out_path, "pdf")


# ---------------------------------------------------------------- Word -> PDF
def docx_to_pdf(in_path, out_path):
    """DOCX -> PDF: python-docx (read) + fpdf2/HarfBuzz (write). Bengali-safe."""
    from docx import Document
    from docx.oxml.ns import qn
    from docx.table import Table
    from docx.text.paragraph import Paragraph as DocxPara

    doc = Document(in_path)
    pdf = _make_pdf(os.path.splitext(os.path.basename(in_path))[0])
    pdf.add_page()
    temp_images = []

    def para_markup(p):
        parts = []
        for run in p.runs:
            txt = escape(run.text).replace("\n", "<br/>")
            if not txt:
                continue
            if run.bold:
                txt = f"<b>{txt}</b>"
            if run.italic:
                txt = f"<i>{txt}</i>"
            if run.underline:
                txt = f"<u>{txt}</u>"
            parts.append(txt)
        return "".join(parts)

    def para_images(p):
        imgs = []
        for run in p.runs:
            for blip in run._element.iter():
                if blip.tag.endswith("}blip"):
                    r_id = blip.get(qn("a:embed"))
                    if r_id and r_id in doc.part.rels:
                        blob = doc.part.rels[r_id].target_part.blob
                        try:
                            from PIL import Image as PILImage
                            pil = PILImage.open(io.BytesIO(blob))
                            ext = (pil.format or "PNG").lower()
                            if ext == "jpeg":
                                ext = "jpg"
                            f = tempfile.NamedTemporaryFile(
                                delete=False, suffix="." + ext, prefix="docx_img_")
                            f.write(blob)
                            f.close()
                            imgs.append(f.name)
                            temp_images.append(f.name)
                        except Exception:
                            pass
        return imgs

    def style_for(p):
        name = p.style.name or "Normal"
        if name == "Title":
            return (20, "B", 6)
        if name.startswith("Heading"):
            level = name.split()[-1]
            sizes = {"1": (16, "B", 5), "2": (14, "B", 4), "3": (12, "B", 4)}
            return sizes.get(level, (11, "B", 3))
        return (11, "", 3)

    try:
        for child in doc.element.body.iterchildren():
            if child.tag.endswith("}p"):
                p = DocxPara(child, doc)
                for img_path in para_images(p):
                    try:
                        pdf.image(img_path, w=170)
                        pdf.ln(4)
                    except Exception:
                        pass
                if not p.text.strip():
                    pdf.ln(3)
                    continue
                size, style, after = style_for(p)
                prefix = "• " if (p.style.name and "List" in p.style.name) else ""
                pdf.set_font(pdf.family, style, size)
                pdf.write_html(prefix + para_markup(p), font_family=pdf.family)
                pdf.ln(after)
            elif child.tag.endswith("}tbl"):
                table = Table(child, doc)
                rows = []
                for row in table.rows:
                    rows.append([" ".join(cell.text.split()) for cell in row.cells])
                if rows:
                    widths = []
                    ncols = max(len(r) for r in rows)
                    for c in range(ncols):
                        widths.append(max(4, min(35, max(
                            len(r[c]) if c < len(r) else 0 for r in rows))))
                    pdf.ln(2)
                    _add_table(pdf, rows, font_size=10, header=True, weights=widths)
                    pdf.ln(5)
            elif child.tag.endswith("}sectPr"):
                continue

        if pdf.page == 0:
            pdf.set_font(pdf.family, "", 11)
            pdf.multi_cell(0, 6, "Empty document")
        pdf.output(out_path)
    finally:
        for pth in temp_images:
            try:
                os.remove(pth)
            except OSError:
                pass
    return out_path


# ---------------------------------------------------------------- PDF -> Word
def pdf_to_docx(in_path, out_path):
    import logging
    for _name in ("pdf2docx", "fontTools", "fontTools.subset", "PIL"):
        logging.getLogger(_name).setLevel(logging.WARNING)
    from pdf2docx import Converter
    cv = Converter(in_path)
    try:
        cv.convert(out_path)
    finally:
        cv.close()
    return out_path


# ---------------------------------------------------------------- PDF -> Excel
def pdf_to_excel(in_path, out_path):
    import pdfplumber
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()
    wb.remove(wb.active)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill("solid", fgColor="4472C4")

    with pdfplumber.open(in_path) as pdfdoc:
        if not pdfdoc.pages:
            raise ValueError("PDF e kono page nai.")
        for idx, page in enumerate(pdfdoc.pages, start=1):
            ws = wb.create_sheet(f"Page {idx}"[:31])
            tables = page.extract_tables() or []
            written = 0
            row_offset = 0
            for ti, table in enumerate(tables):
                if not table:
                    continue
                table = [r for r in table if any(c and str(c).strip() for c in r)]
                if not table:
                    continue
                if ti > 0:
                    row_offset += 2
                for r_i, row in enumerate(table):
                    for c_i, val in enumerate(row, start=1):
                        cell = ws.cell(row=row_offset + r_i + 1, column=c_i,
                                       value=(val or "").strip() if isinstance(val, str) else val)
                        if row_offset == 0 and r_i == 0:
                            cell.font = header_font
                            cell.fill = header_fill
                row_offset += len(table)
                written += 1

            if not written:
                text = page.extract_text() or ""
                lines = [ln.strip() for ln in text.split("\n") if ln.strip()]
                if not lines:
                    lines = ["(ei page e text/table pawa jaini)"]
                ws["A1"] = "Text (table pawa jayni — page er text)"
                ws["A1"].font = header_font
                ws["A1"].fill = header_fill
                for r_i, line in enumerate(lines, start=2):
                    ws.cell(row=r_i, column=1, value=line)

            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 28
            ws.sheet_properties.pageSetUpPr.fitToPage = True

    if not wb.sheetnames:
        wb.create_sheet("Sheet1")["A1"] = "(khali PDF)"
    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------- Excel -> PDF
def _read_excel_sheets(in_path):
    """Return {sheet_name: [[cell,...], ...]} for .xlsx/.xls/.csv"""
    ext = os.path.splitext(in_path)[1].lower()
    sheets = {}
    if ext == ".csv":
        import csv
        with open(in_path, newline="", encoding="utf-8-sig") as f:
            sheets["Sheet1"] = list(csv.reader(f))
        return sheets
    if ext == ".xls":
        import xlrd
        book = xlrd.open_workbook(in_path)
        for s in book.sheets():
            sheets[s.name] = [[s.cell_value(r, c) for c in range(s.ncols)]
                              for r in range(s.nrows)]
        return sheets
    from openpyxl import load_workbook
    wb = load_workbook(in_path, data_only=True)
    for ws in wb.worksheets:
        sheets[ws.title] = [list(row) for row in ws.iter_rows(values_only=True)]
    return sheets


def excel_to_pdf(in_path, out_path):
    sheets = _read_excel_sheets(in_path)
    pdf = _make_pdf(os.path.splitext(os.path.basename(in_path))[0])
    any_data = False

    for sheet_name, rows in sheets.items():
        rows = [r for r in rows if any(v not in (None, "") for v in r)]
        if not rows:
            continue
        max_cols = max(len(r) for r in rows)
        rows = [(r + [None] * max_cols)[:max_cols] for r in rows]
        while max_cols > 1 and all(r[-1] in (None, "") for r in rows):
            rows = [r[:-1] for r in rows]
            max_cols -= 1

        orientation = "landscape" if max_cols > 6 else "portrait"
        pdf.add_page(orientation=orientation)
        any_data = True

        pdf.set_font(pdf.family, "B", 14)
        pdf.multi_cell(0, 8, str(sheet_name))
        pdf.ln(3)

        weights = []
        for c in range(max_cols):
            weights.append(max(4, min(35, max(
                len(str(r[c])) if r[c] is not None else 0 for r in rows))))
        font_size = 8 if max_cols > 10 else (9 if max_cols > 6 else 10)
        _add_table(pdf, rows, font_size=font_size, header=True, weights=weights)

    if not any_data:
        pdf.add_page()
        pdf.set_font(pdf.family, "", 12)
        pdf.multi_cell(0, 7, "Empty file — kono data nai.")
    pdf.output(out_path)
    return out_path


# ---------------------------------------------------------------- CSV helpers
def excel_to_csv(in_path, out_path):
    import csv
    sheets = _read_excel_sheets(in_path)
    first = next(iter(sheets.values()), [])
    with open(out_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        for row in first:
            w.writerow(["" if v is None else v for v in row])
    return out_path


def csv_to_excel(in_path, out_path):
    from openpyxl import Workbook
    sheets = _read_excel_sheets(in_path)
    wb = Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        ws = wb.create_sheet(name[:31])
        for row in rows:
            ws.append(row)
    wb.save(out_path)
    return out_path


def pdf_to_text(in_path, out_path):
    import fitz
    doc = fitz.open(in_path)
    parts = []
    for i, page in enumerate(doc, start=1):
        parts.append(f"----- Page {i} -----\n{page.get_text()}")
    doc.close()
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n\n".join(parts))
    return out_path


# ---------------------------------------------------------------- dispatcher
ALLOWED = {
    "docx": ["pdf"],
    "pdf": ["docx", "xlsx", "jpg", "png", "jpeg", "txt"],
    "xlsx": ["pdf", "csv"],
    "xls": ["pdf", "csv", "xlsx"],
    "csv": ["xlsx", "pdf"],
    "jpg": ["png", "jpeg", "webp", "bmp", "pdf"],
    "jpeg": ["png", "jpg", "webp", "bmp", "pdf"],
    "png": ["jpg", "jpeg", "webp", "bmp", "pdf"],
    "webp": ["png", "jpg", "jpeg", "bmp", "pdf"],
    "bmp": ["png", "jpg", "jpeg", "webp", "pdf"],
    "gif": ["png", "jpg", "jpeg", "pdf"],
    "tiff": ["png", "jpg", "jpeg", "pdf"],
    "tif": ["png", "jpg", "jpeg", "pdf"],
}


def convert(in_path, out_path_no_ext_or_path, source_ext, target_ext):
    """Convert in_path -> out_path. Returns actual output path (may be .zip)."""
    source_ext = source_ext.lower().lstrip(".")
    target_ext = target_ext.lower().lstrip(".")

    base, _ = os.path.splitext(out_path_no_ext_or_path)
    out_path = base + "." + target_ext

    if source_ext in IMAGE_EXTS and target_ext in (IMAGE_EXTS | {"pdf"}):
        return convert_image(in_path, out_path, target_ext)
    if source_ext == "docx" and target_ext == "pdf":
        return docx_to_pdf(in_path, out_path)
    if source_ext == "pdf" and target_ext == "docx":
        return pdf_to_docx(in_path, out_path)
    if source_ext == "pdf" and target_ext in ("jpg", "png", "jpeg", "webp"):
        return pdf_to_image(in_path, out_path, target_ext)
    if source_ext == "pdf" and target_ext == "xlsx":
        return pdf_to_excel(in_path, out_path)
    if source_ext == "pdf" and target_ext == "txt":
        return pdf_to_text(in_path, out_path)
    if source_ext in ("xlsx", "xls", "csv") and target_ext == "pdf":
        return excel_to_pdf(in_path, out_path)
    if source_ext in ("xlsx", "xls") and target_ext == "csv":
        return excel_to_csv(in_path, out_path)
    if source_ext == "xls" and target_ext == "xlsx":
        from openpyxl import Workbook
        sheets = _read_excel_sheets(in_path)
        wb = Workbook()
        wb.remove(wb.active)
        for name, rows in sheets.items():
            ws = wb.create_sheet(name[:31])
            for row in rows:
                ws.append(row)
        wb.save(out_path)
        return out_path
    if source_ext == "csv" and target_ext == "xlsx":
        return csv_to_excel(in_path, out_path)

    raise ValueError(f"Conversion support nai: .{source_ext} -> .{target_ext}")
