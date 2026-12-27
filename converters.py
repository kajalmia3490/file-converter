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
        raise ValueError("PDF file is empty or has no pages.")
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
_BENGALI_RE = None


def _font_family_for(text, font_name):
    # Core fonts (helvetica/times/courier) are latin-1 only: anything
    # beyond that (Bengali, bullet, em dash, curly quotes, other scripts)
    # must go through the bundled Unicode font or fpdf2 raises.
    if text and any(ord(ch) > 255 for ch in text):
        return "Hind"
    name = (font_name or "").lower()
    if any(k in name for k in ("times", "georgia", "garamond", "serif", "roman")):
        return "times"
    if any(k in name for k in ("courier", "mono", "consolas", "fixed")):
        return "courier"
    return "helvetica"


def _hex_to_rgb(hex6):
    if not hex6 or len(hex6) != 6:
        return None
    try:
        return tuple(int(hex6[i:i + 2], 16) for i in (0, 2, 4))
    except ValueError:
        return None


def _try_libreoffice_docx_to_pdf(in_path, out_path):
    """Best-fidelity path when LibreOffice is installed on the host.
    Falls back silently to the built-in rebuild otherwise."""
    import shutil
    import subprocess

    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        for cand in (r"C:\Program Files\LibreOffice\program\soffice.exe",
                     r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
            if os.path.exists(cand):
                exe = cand
                break
    if not exe:
        return False
    try:
        with tempfile.TemporaryDirectory(prefix="lo_convert_") as td:
            profile_uri = "file:///" + os.path.join(td, "profile").replace("\\", "/")
            cmd = [exe, "--headless", "--norestore",
                   f"-env:UserInstallation={profile_uri}",
                   "--convert-to", "pdf", "--outdir", td,
                   os.path.abspath(in_path)]
            subprocess.run(cmd, timeout=240, stdout=subprocess.DEVNULL,
                           stderr=subprocess.DEVNULL, check=False)
            produced = os.path.join(
                td, os.path.splitext(os.path.basename(in_path))[0] + ".pdf")
            if os.path.exists(produced) and os.path.getsize(produced) > 0:
                shutil.copyfile(produced, out_path)
                return True
    except Exception:
        return False
    return False


def docx_to_pdf(in_path, out_path):
    """DOCX -> PDF preserving the original formatting as faithfully as
    possible in pure Python: paragraph alignment/spacing, per-run font
    family/size/color/bold/italic/underline/strike/super/subscript,
    hyperlinks, lists with numbering, page breaks, exact table column
    widths with cell shading/merges/alignment, inline image sizes,
    section page size/margins and header/footer text. Bengali text uses
    the bundled Hind Siliguri font with HarfBuzz shaping. If LibreOffice
    is available on the host it is used instead (near-perfect fidelity).
    """
    if _try_libreoffice_docx_to_pdf(in_path, out_path):
        return out_path
    return _docx_to_pdf_rebuilt(in_path, out_path)


def _docx_to_pdf_rebuilt(in_path, out_path):
    from docx import Document
    from docx.oxml.ns import qn
    from docx.text.paragraph import Paragraph as DocxPara
    from docx.text.run import Run as DocxRun
    from fpdf import FPDF
    from fpdf.fonts import FontFace, TextStyle

    doc = Document(in_path)
    sections = list(doc.sections)
    first = sections[0] if sections else None

    def sec_dims(sec):
        if sec is None:
            return ("portrait", (210.0, 297.0), 18.0, 18.0, 20.0, 18.0)
        w = sec.page_width.mm if sec.page_width else 210.0
        h = sec.page_height.mm if sec.page_height else 297.0
        orient = "landscape" if w > h else "portrait"
        left = min(40.0, max(8.0, sec.left_margin.mm)) if sec.left_margin else 18.0
        right = min(40.0, max(8.0, sec.right_margin.mm)) if sec.right_margin else 18.0
        top = min(40.0, max(8.0, sec.top_margin.mm)) if sec.top_margin else 20.0
        bottom = min(40.0, max(10.0, sec.bottom_margin.mm)) if sec.bottom_margin else 18.0
        return (orient, (w, h), left, right, top, bottom)

    orient, fmt, ml, mr, mt, mb = sec_dims(first)
    pdf = FPDF(orientation=orient, unit="mm", format=fmt)
    pdf.set_margins(ml, mt, mr)
    pdf.set_auto_page_break(True, margin=mb)
    pdf.set_title(os.path.splitext(os.path.basename(in_path))[0])
    reg = os.path.join(_FONT_DIR, "HindSiliguri-Regular.ttf")
    bold_f = os.path.join(_FONT_DIR, "HindSiliguri-Bold.ttf")
    if os.path.exists(reg) and os.path.exists(bold_f):
        pdf.add_font("Hind", "", reg)
        pdf.add_font("Hind", "B", bold_f)
        pdf.add_font("Hind", "I", reg)
        pdf.add_font("Hind", "BI", bold_f)
    try:
        pdf.set_text_shaping(True)  # HarfBuzz: Bengali conjuncts stay correct
    except Exception:
        pass

    _HIND_OK = os.path.exists(reg) and os.path.exists(bold_f)

    def fam_for(text, font_name):
        f = _font_family_for(text, font_name)
        return f if (f != "Hind" or _HIND_OK) else "helvetica"

    temp_files = []

    def _save_image_blob(blob):
        try:
            from PIL import Image as PILImage
            pil = PILImage.open(io.BytesIO(blob))
            ext = (pil.format or "PNG").lower()
            if ext == "jpeg":
                ext = "jpg"
        except Exception:
            ext = "png"
        f = tempfile.NamedTemporaryFile(delete=False, suffix="." + ext,
                                        prefix="docx_img_")
        f.write(blob)
        f.close()
        temp_files.append(f.name)
        return f.name

    def _image_blobs_in(element):
        blobs = []
        for blip in element.iter():
            if blip.tag.endswith("}blip"):
                r_id = blip.get(qn("r:embed")) or blip.get(qn("a:embed"))
                if r_id and r_id in doc.part.rels:
                    try:
                        blobs.append(doc.part.rels[r_id].target_part.blob)
                    except Exception:
                        pass
        return blobs

    # ---------------- run / paragraph markup helpers ----------------
    def run_props(run, style):
        rf, sf = run.font, (style.font if style is not None else None)

        def pick(run_v, style_v, default=None):
            if run_v is not None:
                return run_v
            if style_v is not None:
                return style_v
            return default

        name = pick(rf.name, sf.name if sf else None, "") or ""
        size = pick(rf.size.pt if rf.size else None,
                    sf.size.pt if (sf and sf.size) else None)
        bold = bool(pick(rf.bold, sf.bold if sf else None, False))
        italic = bool(pick(rf.italic, sf.italic if sf else None, False))
        underline = bool(pick(rf.underline, sf.underline if sf else None, False))
        strike = bool(pick(rf.strike, sf.strike if sf else None, False))
        color = None
        try:
            if rf.color and rf.color.rgb is not None:
                color = str(rf.color.rgb)
        except Exception:
            pass
        if color is None and sf is not None:
            try:
                if sf.color and sf.color.rgb is not None:
                    color = str(sf.color.rgb)
            except Exception:
                pass
        vert = None
        rPr = run._r.find(qn("w:rPr"))
        if rPr is not None:
            va = rPr.find(qn("w:vertAlign"))
            if va is not None:
                vert = va.get(qn("w:val"))
        return {"name": name, "size": size, "bold": bold, "italic": italic,
                "underline": underline, "strike": strike,
                "color": color, "vert": vert}

    def piece_markup(text, props, href, base_family, base_size, base_color):
        txt = escape(text)
        if props["vert"] == "superscript":
            txt = f"<sup>{txt}</sup>"
        elif props["vert"] == "subscript":
            txt = f"<sub>{txt}</sub>"
        if props["strike"]:
            txt = f"<s>{txt}</s>"
        if props["underline"]:
            txt = f"<u>{txt}</u>"
        if props["italic"]:
            txt = f"<i>{txt}</i>"
        if props["bold"]:
            txt = f"<b>{txt}</b>"
        fam = fam_for(text, props["name"])
        attrs = []
        if fam != base_family:
            attrs.append(f'face="{fam}"')
        if props["size"] and base_size and abs(props["size"] - base_size) >= 0.6:
            attrs.append(f'size="{int(round(props["size"]))}"')
        if props["color"] and props["color"] != base_color:
            attrs.append(f'color="#{props["color"]}"')
        if attrs:
            txt = "<font " + " ".join(attrs) + f">{txt}</font>"
        if href:
            safe_href = escape(href).replace('"', "&quot;")
            txt = f'<a href="{safe_href}">{txt}</a>'
        return txt

    PAGEBREAK = "\x00PAGEBREAK\x00"

    def para_segments(p, base_family, base_size, base_color):
        style = p.style
        segments = []
        current = ""
        for r_el in p._p.iter(qn("w:r")):
            run = DocxRun(r_el, p)
            props = run_props(run, style)
            href = None
            for anc in r_el.iterancestors():
                if anc.tag.endswith("}hyperlink"):
                    rid = anc.get(qn("r:id"))
                    if rid and rid in p.part.rels:
                        try:
                            href = p.part.rels[rid].target_ref
                        except Exception:
                            href = None
                    break
            for child in r_el:
                if child.tag.endswith("}t"):
                    txt = child.text or ""
                    if txt:
                        current += piece_markup(txt, props, href, base_family,
                                                base_size, base_color)
                elif child.tag.endswith("}tab"):
                    current += "    "
                elif child.tag.endswith("}br"):
                    if child.get(qn("w:type")) == "page":
                        segments.append(current)
                        segments.append(PAGEBREAK)
                        current = ""
                    else:
                        current += "<br/>"
                elif child.tag.endswith("}cr"):
                    current += "<br/>"
        segments.append(current)
        return segments

    def para_plain_text(p):
        parts = []
        for r_el in p._p.iter(qn("w:r")):
            for child in r_el:
                if child.tag.endswith("}t"):
                    parts.append(child.text or "")
                elif child.tag.endswith("}tab"):
                    parts.append(" ")
                elif child.tag.endswith("}br") or child.tag.endswith("}cr"):
                    parts.append(" ")
        return "".join(parts)

    def style_defaults(p):
        name = p.style.name or "Normal"
        defaults = {"Title": (20, True, 6), "Heading 1": (16, True, 5),
                    "Heading 2": (14, True, 4), "Heading 3": (12, True, 4)}
        return defaults.get(name, (11, False, 3)), name

    ALIGN_MAP = {0: "left", 1: "center", 2: "right", 3: "justify", 4: "justify"}

    # ---------------- header / footer ----------------
    def section_header_footer(sec):
        header_paras, footer_paras, footer_has_page = [], [], False
        try:
            if not sec.header.is_linked_to_previous:
                header_paras = [p for p in sec.header.paragraphs if p.text.strip()]
        except Exception:
            pass
        try:
            if not sec.footer.is_linked_to_previous:
                footer_paras = [p for p in sec.footer.paragraphs if p.text.strip()]
                footer_has_page = "PAGE" in sec.footer._element.xml
        except Exception:
            pass
        return header_paras, footer_paras, footer_has_page

    def install_header_footer(sec):
        if sec is None:
            return
        h_paras, f_paras, f_page = section_header_footer(sec)
        if h_paras:
            h_text = "  ".join(p.text for p in h_paras)
            h_align = ALIGN_MAP.get(h_paras[0].alignment) or "center"
            h_family = fam_for(h_text, None)

            def _hdr(pdf=pdf, text=h_text, align=h_align, fam=h_family):
                pdf.set_y(10)
                pdf.set_font(fam, "", 9)
                pdf.set_text_color(110, 110, 110)
                pdf.cell(0, 6, text, align=align.upper())
                pdf.set_text_color(0, 0, 0)
            pdf.header = _hdr
        if f_paras or f_page:
            f_text = "  ".join(p.text for p in f_paras)
            f_align = ALIGN_MAP.get(f_paras[0].alignment) if f_paras else "center"
            f_family = fam_for(f_text, None)

            def _ftr(pdf=pdf, text=f_text, align=f_align or "center",
                     fam=f_family, has_page=f_page):
                pdf.set_y(-12)
                pdf.set_font(fam, "", 9)
                pdf.set_text_color(110, 110, 110)
                shown = text if text else (f"Page {{page}}" if has_page else "")
                if has_page and "{page}" not in shown:
                    shown = (shown + "  {page}").strip() if shown else "{page}"
                pdf.cell(0, 6, shown.replace("{page}", str(pdf.page_no())),
                         align=align.upper())
                pdf.set_text_color(0, 0, 0)
            pdf.footer = _ftr

    # ---------------- tables ----------------
    def cell_plain_and_props(cell):
        total_chars = bold_chars = 0
        max_size = 0.0
        color = None
        family = None
        texts = []
        for p in cell.paragraphs:
            t = para_plain_text(p)
            if t.strip():
                texts.append(t.strip())
            for r_el in p._p.iter(qn("w:r")):
                run = DocxRun(r_el, p)
                props = run_props(run, p.style)
                n = len(run.text or "")
                if n == 0:
                    continue
                total_chars += n
                if props["bold"]:
                    bold_chars += n
                if props["size"]:
                    max_size = max(max_size, props["size"])
                if color is None and props["color"]:
                    color = props["color"]
                if family is None and (run.text or "").strip():
                    family = fam_for(run.text, props["name"])
        text = " ".join(texts)
        bold = total_chars > 0 and bold_chars >= 0.6 * total_chars
        return {"text": text, "bold": bold, "size": max_size or None,
                "color": color, "family": family}

    def docx_table_data(table):
        # map tc element -> _Cell for Paragraph construction
        cell_by_tc = {}
        for row in table.rows:
            for cell in row.cells:
                cell_by_tc[id(cell._tc)] = cell

        matrix = []  # rows of dicts with col_start, colspan, vmerge, info
        for tr in table._tbl.tr_lst:
            row_cells = []
            col = 0
            for tc in tr.tc_lst:
                tcPr = tc.find(qn("w:tcPr"))
                colspan = 1
                vmerge = None
                fill = None
                valign = None
                if tcPr is not None:
                    gs = tcPr.find(qn("w:gridSpan"))
                    if gs is not None:
                        try:
                            colspan = max(1, int(gs.get(qn("w:val")) or 1))
                        except ValueError:
                            colspan = 1
                    vm = tcPr.find(qn("w:vMerge"))
                    if vm is not None:
                        vmerge = vm.get(qn("w:val")) or "continue"
                    shd = tcPr.find(qn("w:shd"))
                    if shd is not None:
                        f = shd.get(qn("w:fill"))
                        if f and len(f) == 6 and f.lower() != "auto":
                            fill = f
                    va = tcPr.find(qn("w:vAlign"))
                    if va is not None:
                        valign = va.get(qn("w:val"))
                cell = cell_by_tc.get(id(tc))
                if cell is not None:
                    info = cell_plain_and_props(cell)
                    align = ALIGN_MAP.get(cell.paragraphs[0].alignment) if cell.paragraphs else None
                    img_blob = None
                    for p in cell.paragraphs:
                        blobs = _image_blobs_in(p._p)
                        if blobs:
                            img_blob = blobs[0]
                            break
                else:
                    info = {"text": "", "bold": False, "size": None,
                            "color": None, "family": None}
                    align = None
                    img_blob = None
                row_cells.append({"col": col, "colspan": colspan,
                                  "vmerge": vmerge, "fill": fill,
                                  "valign": valign, "align": align,
                                  "img": _save_image_blob(img_blob) if img_blob else None,
                                  **info})
                col += colspan
            matrix.append(row_cells)

        # rowspan: count following vMerge-continue cells in same column
        for ri, row_cells in enumerate(matrix):
            for c in row_cells:
                if c["vmerge"] == "continue":
                    c["rowspan"] = 0
                    continue
                span = 1
                for rj in range(ri + 1, len(matrix)):
                    nxt = [x for x in matrix[rj] if x["col"] == c["col"]]
                    if nxt and nxt[0]["vmerge"] == "continue":
                        span += 1
                    else:
                        break
                c["rowspan"] = span

        rows_out = [[c for c in row if c["vmerge"] != "continue"]
                    for row in matrix]

        # column widths: tblGrid first, else first-row cell widths
        weights = []
        if table._tbl.tblGrid is not None:
            for gc in table._tbl.tblGrid.findall(qn("w:gridCol")):
                try:
                    weights.append(int(float(gc.get(qn("w:w")) or 0)))
                except ValueError:
                    weights.append(0)
        if (not weights or sum(weights) <= 0) and table.rows:
            weights = []
            for cell in table.rows[0].cells:
                weights.append(int(cell.width) if cell.width else 0)
        if not weights or sum(weights) <= 0:
            ncols = max((len(r) for r in rows_out), default=1)
            weights = [1] * ncols

        # header row?
        header = False
        if table._tbl.tr_lst:
            trPr = table._tbl.tr_lst[0].find(qn("w:trPr"))
            if trPr is not None and trPr.find(qn("w:tblHeader")) is not None:
                header = True

        # borders?
        borders = True
        tblPr = table._tbl.tblPr
        if tblPr is not None:
            tb = tblPr.find(qn("w:tblBorders"))
            if tb is not None:
                vals = [(el.get(qn("w:val")) or "").lower()
                        for el in tb if el.tag.endswith("Borders") is False]
                border_vals = [el.get(qn("w:val")) or ""
                               for el in tb]
                if border_vals and all(v == "none" for v in border_vals):
                    borders = False
        style_name = (table.style.name or "").lower() if table.style else ""
        if "no border" in style_name or "layout" in style_name:
            borders = False
        return rows_out, weights, header, borders

    def render_table(table):
        rows, weights, header, borders = docx_table_data(table)
        if not rows:
            return
        ncols = sum(weights) and len(weights) or 1
        total_w = float(sum(weights)) or 1.0
        col_widths = tuple(w / total_w * 100 for w in weights)
        sizes = [c["size"] for row in rows for c in row if c["size"]]
        max_pt = max(sizes) if sizes else 10.0

        head_style = FontFace(family="helvetica", emphasis="B", color=255,
                              fill_color=(68, 114, 196), size_pt=10)
        with pdf.table(headings_style=head_style if header else None,
                       borders_layout="ALL" if borders else "NONE",
                       text_align="LEFT",
                       line_height=max(4.5, max_pt * 0.5),
                       first_row_as_headings=header,
                       col_widths=col_widths) as t:
            for ri, row in enumerate(rows):
                tr = t.row()
                for c in row:
                    fam = c["family"] or "helvetica"
                    emphasis = "B" if (c["bold"] or (header and ri == 0)) else ""
                    color = _hex_to_rgb(c["color"]) if c["color"] else None
                    if header and ri == 0 and color is None:
                        color = 255
                    fill = _hex_to_rgb(c["fill"]) if c["fill"] else None
                    if header and ri == 0 and fill is None:
                        fill = (68, 114, 196)
                    style = FontFace(family=fam, emphasis=emphasis or None,
                                     size_pt=c["size"] or 10,
                                     color=color, fill_color=fill)
                    align = (c["align"] or ("center" if header and ri == 0 else "left")).upper()
                    valign = ({"top": "TOP", "center": "MIDDLE",
                               "bottom": "BOTTOM"}.get(c["valign"] or "top", "TOP"))
                    kwargs = {"style": style, "align": align, "v_align": valign}
                    if c["colspan"] > 1:
                        kwargs["colspan"] = c["colspan"]
                    if c["rowspan"] > 1:
                        kwargs["rowspan"] = c["rowspan"]
                    if c["img"] and not c["text"]:
                        tr.cell(img=c["img"], **kwargs)
                    else:
                        tr.cell(c["text"], **kwargs)

    # ---------------- main flow ----------------
    shape_widths = []
    try:
        shape_widths = [s.width.mm for s in doc.inline_shapes if s.width]
    except Exception:
        pass
    shape_idx = [0]

    def next_shape_width():
        i = shape_idx[0]
        shape_idx[0] += 1
        if i < len(shape_widths):
            return min(shape_widths[i], pdf.epw)
        return min(170.0, pdf.epw)

    if first is not None:
        install_header_footer(first)
    pdf.add_page()
    list_counters = {}
    current_section = 0
    pending_section = None  # (index, break_type)

    def apply_pending_section():
        nonlocal pending_section, current_section, ml, mr, mt, mb
        if pending_section is None:
            return
        idx, btype = pending_section
        pending_section = None
        if idx >= len(sections):
            return
        current_section = idx
        sec = sections[idx]
        if btype == "continuous":
            return
        o2, f2, ml2, mr2, mt2, mb2 = sec_dims(sec)
        install_header_footer(sec)
        pdf.add_page(orientation=o2, format=f2)
        pdf.set_margins(ml2, mt2, mr2)
        pdf.set_auto_page_break(True, margin=mb2)
        ml, mr, mt, mb = ml2, mr2, mt2, mb2
        install_header_footer(sec)
        list_counters.clear()

    try:
        for child in doc.element.body.iterchildren():
            if child.tag.endswith("}p"):
                apply_pending_section()
                p = DocxPara(child, doc)
                pPr = p._p.find(qn("w:pPr"))
                sect_el = pPr.find(qn("w:sectPr")) if pPr is not None else None

                # images in this paragraph (before its text, as flow)
                p_align = ALIGN_MAP.get(p.alignment, "left")
                for blob in _image_blobs_in(p._p):
                    w_mm = next_shape_width()
                    x = pdf.l_margin
                    if p_align == "center":
                        x = pdf.l_margin + max(0.0, (pdf.epw - w_mm) / 2)
                    elif p_align == "right":
                        x = pdf.l_margin + max(0.0, pdf.epw - w_mm)
                    try:
                        pdf.image(_save_image_blob(blob), x=x, w=w_mm)
                        pdf.ln(4)
                    except Exception:
                        pass

                (def_size, def_bold, def_after_pt), style_name = style_defaults(p)
                style = p.style
                sf = style.font if style is not None else None
                base_size = (sf.size.pt if (sf and sf.size) else None) or def_size
                # explicit run sizes win for the paragraph base when larger runs exist
                run_sizes = []
                for r_el in p._p.iter(qn("w:r")):
                    r = DocxRun(r_el, p)
                    if r.font and r.font.size:
                        run_sizes.append(r.font.size.pt)
                if run_sizes and p.style.name == "Normal":
                    base_size = max(run_sizes)
                base_bold = bool(sf.bold) if (sf and sf.bold is not None) else def_bold
                base_italic = bool(sf.italic) if (sf and sf.italic) else False
                base_color = None
                try:
                    if sf and sf.color and sf.color.rgb is not None:
                        base_color = str(sf.color.rgb)
                except Exception:
                    pass
                plain = para_plain_text(p)
                base_family = fam_for(plain, sf.name if sf else None)

                pf = p.paragraph_format
                space_before_mm = pf.space_before.mm if pf.space_before else 0.0
                space_after_mm = (pf.space_after.mm if pf.space_after
                                  else def_after_pt * 0.3528)
                space_before_mm = min(space_before_mm, 14.0)
                space_after_mm = min(space_after_mm, 14.0)

                if not plain.strip():
                    if pdf.y > pdf.t_margin + 0.5:
                        pdf.ln(min(14.0, space_before_mm + base_size * 0.42
                                   + space_after_mm))
                    continue

                if pf.page_break_before and pdf.page > 0 and pdf.y > pdf.t_margin + 0.5:
                    pdf.add_page()

                # lists
                prefix = ""
                is_list = bool(p.style and "List" in (p.style.name or ""))
                ilvl = 0
                if pPr is not None:
                    numPr = pPr.find(qn("w:numPr"))
                    if numPr is not None:
                        il = numPr.find(qn("w:ilvl"))
                        if il is not None:
                            try:
                                ilvl = int(il.get(qn("w:val")) or 0)
                            except ValueError:
                                ilvl = 0
                if is_list:
                    lname = (p.style.name or "").lower()
                    indent_spaces = "    " * ilvl
                    if "number" in lname or "ordinal" in lname:
                        key = ("num", ilvl)
                        list_counters[key] = list_counters.get(key, 0) + 1
                        for k in list(list_counters):
                            if k[0] == "num" and k[1] > ilvl:
                                list_counters[k] = 0
                        prefix = f"{indent_spaces}{list_counters[key]}.  "
                    else:
                        prefix = f"{indent_spaces}\u2022  "
                    p_align = "left"
                else:
                    list_counters.clear()
                if prefix and _HIND_OK and any(ord(c) > 255 for c in prefix):
                    base_family = "Hind"

                if pdf.y > pdf.t_margin + 0.5 and space_before_mm > 0:
                    pdf.ln(space_before_mm)

                emph = ("B" if base_bold else "") + ("I" if base_italic else "")
                pdf.set_font(base_family, emph, base_size)
                if base_color:
                    rgb = _hex_to_rgb(base_color)
                    if rgb:
                        pdf.set_text_color(*rgb)
                    else:
                        pdf.set_text_color(0, 0, 0)
                else:
                    pdf.set_text_color(0, 0, 0)

                segments = para_segments(p, base_family, base_size, base_color)
                if prefix and segments and segments[0] != PAGEBREAK:
                    segments[0] = escape(prefix) + segments[0]

                # line height (paragraph_format.line_spacing)
                lh = None
                try:
                    ls = pf.line_spacing
                    if isinstance(ls, float) and ls > 0:
                        lh = ls
                    elif ls is not None:
                        lh = max(0.8, (ls.pt / 20.0) / (1.2 * base_size))
                except Exception:
                    lh = None

                align_attr = f' align="{p_align}"' if p_align != "left" else ""
                indent_mm = pf.left_indent.mm if pf.left_indent else 0.0
                tag_styles = None
                if indent_mm > 1.0 and not is_list and p_align in ("left", "justify"):
                    try:
                        tag_styles = {"p": TextStyle(l_margin=min(indent_mm, 40.0))}
                    except Exception:
                        tag_styles = None
                for seg in segments:
                    if seg == PAGEBREAK:
                        pdf.add_page()
                        continue
                    if not seg:
                        continue
                    html = f"<p{align_attr}>{seg}</p>"
                    kwargs = {"font_family": base_family}
                    if lh:
                        kwargs["tag_styles"] = None
                        html = (f'<p{align_attr} style="line-height:{lh:.2f}">'
                                f"{seg}</p>")
                    if tag_styles:
                        kwargs["tag_styles"] = tag_styles
                    pdf.write_html(html, **kwargs)
                pdf.ln(space_after_mm)

                if sect_el is not None and current_section + 1 < len(sections):
                    btype = "nextPage"
                    t_el = sect_el.find(qn("w:type"))
                    if t_el is not None:
                        btype = t_el.get(qn("w:val")) or "nextPage"
                    pending_section = (current_section + 1, btype)

            elif child.tag.endswith("}tbl"):
                apply_pending_section()
                render_table(DocxPara_table(child, doc))
                pdf.ln(4)
            elif child.tag.endswith("}sectPr"):
                continue

        if pdf.page == 0:
            pdf.set_font("helvetica", "", 11)
            pdf.multi_cell(0, 6, "Empty document")
        pdf.output(out_path)
    finally:
        for fpath in temp_files:
            try:
                os.remove(fpath)
            except OSError:
                pass
    return out_path


def DocxPara_table(tbl_el, doc):
    from docx.table import Table
    return Table(tbl_el, doc)


# ---------------------------------------------------------------- PDF -> Word
def _twips(emu):
    return int(round(emu / 635.0)) if emu else 0


def _fix_table_widths(table, avail_twips):
    """Make gridCol widths == cell widths and keep table inside the page.

    pdf2docx writes equal gridCol widths but proportional tcW cell widths,
    plus a tblInd indent. Renderers that prefer the grid (LibreOffice)
    then push the table past the right margin. We sync grid to cells and
    scale everything so indent + table width <= available width.
    """
    from docx.oxml.ns import qn

    tbl = table._tbl
    grid_cols = tbl.tblGrid.findall(qn("w:gridCol")) if tbl.tblGrid is not None else []
    if not grid_cols:
        return
    ncols = len(grid_cols)

    def cell_span(cell):
        tcPr = cell._tc.find(qn("w:tcPr"))
        if tcPr is not None:
            gs = tcPr.find(qn("w:gridSpan"))
            if gs is not None:
                try:
                    return max(1, int(gs.get(qn("w:val")) or 1))
                except ValueError:
                    return 1
        return 1

    def cell_width_twips(cell):
        tcPr = cell._tc.find(qn("w:tcPr"))
        if tcPr is not None:
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is not None:
                try:
                    return int(float(tcW.get(qn("w:w")) or 0))
                except ValueError:
                    return 0
        return 0

    col_widths = [0] * ncols
    for row in table.rows:
        trial = [0] * ncols
        col = 0
        ok = True
        for cell in row.cells:
            span = cell_span(cell)
            w = cell_width_twips(cell)
            if w <= 0 or col + span > ncols:
                ok = False
                break
            for k in range(span):
                trial[col + k] = w // span
            col += span
        if ok and sum(trial) > 0:
            col_widths = trial
            break
    if sum(col_widths) <= 0:
        try:
            col_widths = [int(float(gc.get(qn("w:w")) or 0)) for gc in grid_cols]
        except ValueError:
            return
    if sum(col_widths) <= 0:
        return

    tblPr = tbl.tblPr
    indent_twips = 0
    if tblPr is not None:
        ind = tblPr.find(qn("w:tblInd"))
        if ind is not None:
            try:
                indent_twips = int(float(ind.get(qn("w:w")) or 0))
            except ValueError:
                indent_twips = 0
    target = min(sum(col_widths), avail_twips - indent_twips)
    if target <= 0:
        target = avail_twips
        indent_twips = 0
        if tblPr is not None:
            ind = tblPr.find(qn("w:tblInd"))
            if ind is not None:
                ind.set(qn("w:w"), "0")

    total = sum(col_widths)
    new_widths = [max(50, int(round(w * target / total))) for w in col_widths]
    new_widths[-1] += target - sum(new_widths)  # exact total (absorbs rounding)

    for gc, w in zip(grid_cols, new_widths):
        gc.set(qn("w:w"), str(w))

    if tblPr is not None:
        tblW = tblPr.find(qn("w:tblW"))
        if tblW is None:
            tblW = tblPr.makeelement(qn("w:tblW"), {})
            tblPr.insert(0, tblW)
        tblW.set(qn("w:type"), "dxa")
        tblW.set(qn("w:w"), str(target))

    for row in table.rows:
        col = 0
        for cell in row.cells:
            span = cell_span(cell)
            if col + span > ncols:
                break
            w = sum(new_widths[col:col + span])
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = tcPr.makeelement(qn("w:tcW"), {})
                tcPr.append(tcW)
            tcW.set(qn("w:type"), "dxa")
            tcW.set(qn("w:w"), str(w))
            col += span


def _fix_docx_layout(docx_path):
    """Clean up pdf2docx output so it renders tidily in Word/LibreOffice:

    * tables fit inside the page (grid synced to cell widths, no overflow)
    * centered lines that pdf2docx encodes as right-align + huge right
      indent become real CENTER alignment (they drift otherwise when the
      viewer substitutes fonts)
    * oversized paragraph indents/spacing are capped, exact line spacing
      becomes proportional (no clipped lines on font substitution)
    * stray lone-bullet paragraphs and over-wide inline images are fixed
    """
    from docx import Document
    from docx.oxml.ns import qn

    doc = Document(docx_path)
    if not doc.sections:
        return
    sec = doc.sections[0]
    avail_twips = _twips(sec.page_width - sec.left_margin - sec.right_margin)
    avail_emu = sec.page_width - sec.left_margin - sec.right_margin
    if avail_twips <= 0 or avail_emu <= 0:
        return

    # --- tables (recursive: tables can nest inside layout tables) ---
    def iter_tables(tables):
        for t in tables:
            yield t
            for cell in t.rows[0].cells if t.rows else []:
                yield from iter_tables(cell.tables)

    seen = set()
    for t in iter_tables(doc.tables):
        if id(t._tbl) in seen:
            continue
        seen.add(id(t._tbl))
        try:
            _fix_table_widths(t, avail_twips)
        except Exception:
            pass

    # --- paragraphs ---
    def iter_paras():
        for p in doc.paragraphs:
            yield p
        stack = list(doc.tables)
        while stack:
            t = stack.pop()
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        yield p
                    stack.extend(cell.tables)

    stray = ("•", "·", "●", "-", "–", "—", ".")
    for p in list(iter_paras()):
        text = p.text or ""
        # Remove lone bullet/dot paragraphs (stray artifacts), but never
        # ones containing a drawing/image.
        xml = p._p.xml
        if text.strip() in stray and "<w:drawing" not in xml and "<w:pict" not in xml:
            parent = p._p.getparent()
            if parent is not None:
                parent.remove(p._p)
            continue

        pPr = p._p.find(qn("w:pPr"))
        if pPr is None:
            continue

        ind = pPr.find(qn("w:ind"))
        left = right = first = 0
        if ind is not None:
            for attr, var in (("w:left", "left"), ("w:right", "right"),
                              ("w:firstLine", "first")):
                raw = ind.get(qn(attr))
                try:
                    val = int(float(raw)) if raw else 0
                except ValueError:
                    val = 0
                if var == "left":
                    left = val
                elif var == "right":
                    right = val
                else:
                    first = val

        jc_el = pPr.find(qn("w:jc"))
        jc = jc_el.get(qn("w:val")) if jc_el is not None else None
        single_line = "\n" not in text.strip()

        if ind is not None:
            # Keep the original layout (indents/alignment) wherever it fits
            # inside the page; only pull in values that would squeeze the
            # text or push it off the page.
            max_total_indent = int(avail_twips * 0.65)
            if jc == "center":
                # Identical visual result without indents (centered
                # within the text area either way), and stable across
                # font substitution in the viewer.
                left = right = first = 0
            elif jc == "right":
                if single_line and len(text.strip()) <= 90 and right > 720:
                    # Centered in the PDF, encoded as right + right indent.
                    jc_el.set(qn("w:val"), "center")
                    jc = "center"
                    left = right = first = 0
                else:
                    # Genuinely right-aligned: keep its right inset,
                    # bounded so the line still fits comfortably.
                    left = first = 0
                    right = min(right, int(avail_twips * 0.35))
            else:  # left / justified / unspecified
                if left + right > max_total_indent and (left + right) > 0:
                    scale = max_total_indent / float(left + right)
                    left = int(left * scale)
                    right = int(right * scale)
                left = min(left, int(avail_twips * 0.45))
                right = min(right, max_total_indent - left)
                first = min(first, 1440)
            ind.set(qn("w:left"), str(left))
            ind.set(qn("w:right"), str(right))
            ind.set(qn("w:firstLine"), str(first))

        spacing = pPr.find(qn("w:spacing"))
        if spacing is not None:
            for attr, cap in (("w:before", 1200), ("w:after", 720)):
                raw = spacing.get(qn(attr))
                if raw:
                    try:
                        if int(float(raw)) > cap:
                            spacing.set(qn(attr), str(cap))
                    except ValueError:
                        pass
            if spacing.get(qn("w:lineRule")) == "exact":
                line_twips = 0
                try:
                    line_twips = int(float(spacing.get(qn("w:line")) or 0))
                except ValueError:
                    pass
                max_pt = 0.0
                for run in p.runs:
                    sz = run._r.find(qn("w:rPr"))
                    sz_el = sz.find(qn("w:sz")) if sz is not None else None
                    if sz_el is not None:
                        try:
                            max_pt = max(max_pt, int(sz_el.get(qn("w:val"))) / 2.0)
                        except (TypeError, ValueError):
                            pass
                if line_twips and max_pt:
                    ratio = min(1.6, max(1.0, (line_twips / 20.0) / (1.2 * max_pt)))
                    spacing.set(qn("w:line"), str(int(round(ratio * 240))))
                    spacing.set(qn("w:lineRule"), "auto")

    # --- inline images wider than the page text area ---
    for shape in doc.inline_shapes:
        try:
            if shape.width and shape.width > avail_emu:
                ratio = avail_emu / shape.width
                shape.height = int(shape.height * ratio) if shape.height else shape.height
                shape.width = avail_emu
        except Exception:
            pass

    doc.save(docx_path)


def pdf_to_docx(in_path, out_path):
    import logging
    for _name in ("pdf2docx", "fontTools", "fontTools.subset", "PIL"):
        logging.getLogger(_name).setLevel(logging.WARNING)
    from pdf2docx import Converter
    cv = Converter(in_path)
    try:
        cv.convert(out_path, multi_processing=False)
    finally:
        cv.close()
    try:
        _fix_docx_layout(out_path)
    except Exception:
        pass  # never fail a conversion because of cosmetic cleanup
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
            raise ValueError("PDF has no pages.")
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
                    lines = ["(no text or table found on this page)"]
                ws["A1"] = "Text (no table found — page text)"
                ws["A1"].font = header_font
                ws["A1"].fill = header_fill
                for r_i, line in enumerate(lines, start=2):
                    ws.cell(row=r_i, column=1, value=line)

            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 28
            ws.sheet_properties.pageSetUpPr.fitToPage = True

    if not wb.sheetnames:
        wb.create_sheet("Sheet1")["A1"] = "(empty PDF)"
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
        pdf.multi_cell(0, 7, "Empty file — no data.")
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

    raise ValueError(f"Conversion not supported: .{source_ext} -> .{target_ext}")
