# -*- coding: utf-8 -*-
"""Proforma export: Excel (.xlsx) and PDF, laid out like the paper proforma.

proforma: dict(number, applicant, address, invoice_date, total, logo_path)
items:    list of dict(model, description, quantity, unit_price, total_price)
settings: dict(proforma_logo_path, notes, notes2)  (see settings.py)
"""
import math
import os
from pathlib import Path

HERE = Path(__file__).parent
TITLE = "پیش فاکتور"
HEADERS = ["ردیف", "مدل", "شرح", "مقدار", "واحد (تومان)", "قیمت کل"]


def _n(v):
    try:
        return int(round(float(v)))
    except (TypeError, ValueError):
        return 0


def _logo_ok(settings):
    s = settings or {}
    # Proforma exports use their own logo (old "logo_path" as fallback).
    p = s.get("proforma_logo_path") or s.get("logo_path") or ""
    return p if p and os.path.isfile(p) else ""


def _proforma_logo(proforma, settings):
    """Logo for a specific proforma invoice.

    Each proforma can carry its own logo (stored per-invoice in the database).
    When that path is empty or the file is missing, fall back to the global
    settings logo so older invoices keep printing a logo.
    """
    p = str((proforma or {}).get("logo_path") or "").strip()
    if not (p and os.path.isfile(p)):
        p = _logo_ok(settings)
    return p


def _notes(settings):
    """Footer lines: part 1 (notes) followed by part 2 (notes2)."""
    s = settings or {}
    text = str(s.get("notes") or "")
    part2 = str(s.get("notes2") or "")
    if part2.strip():
        text = f"{text}\n{part2}" if text.strip() else part2
    return [ln.strip() for ln in text.split("\n") if ln.strip()]


def _product_image_path(product_id):
    """Return the product's photo file path from data/category.db.

    Empty string when the product has no image, the file is missing, or the
    database cannot be read (the photo column is optional in the export).
    """
    if not product_id:
        return ""
    try:
        import db as dbm
        conn = dbm.CategoryDB(dbm.default_db_path()).conn
        try:
            row = conn.execute(
                "SELECT image_path FROM products WHERE id=?",
                (product_id,)).fetchone()
        finally:
            conn.close()
        p = (row[0] if row and row[0] else "") or ""
        return p if p and os.path.isfile(p) else ""
    except Exception:
        return ""


# ------------------------------------------------------------------ Excel

def build_xlsx(path, proforma, items, settings):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "پیش فاکتور"
    ws.sheet_view.rightToLeft = True          # column A is drawn at the right

    widths = [8, 24, 62, 9, 18, 20, 20]       # ردیف مدل شرح مقدار واحد کل عکس
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    thin = Side(style="thin", color="000000")
    box = Border(left=thin, right=thin, top=thin, bottom=thin)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    right = Alignment(horizontal="right", vertical="center", wrap_text=True,
                      readingOrder=2)
    bold = Font(name="Tahoma", bold=True, size=11)
    norm = Font(name="Tahoma", size=10)

    # Title
    ws.merge_cells("A1:G1")
    ws["A1"] = f"(( {TITLE} ))"
    ws["A1"].font = Font(name="Tahoma", bold=True, size=16, color="C00000")
    ws["A1"].alignment = center
    ws.row_dimensions[1].height = 30

    # Applicant / address (right side), number / date (left side), logo (middle)
    ws.merge_cells("A2:B2")
    ws["A2"] = f"متقاضی: {proforma.get('applicant') or ''}"
    ws.merge_cells("A3:B4")
    ws["A3"] = f"آدرس: {proforma.get('address') or ''}"
    ws.merge_cells("E2:F2")
    ws["E2"] = f"شماره: {proforma.get('number') or ''}"
    ws.merge_cells("E3:F3")
    ws["E3"] = f"تاریخ: {proforma.get('invoice_date') or ''}"
    for ref in ("A2", "A3", "E2", "E3"):
        ws[ref].font = bold
        ws[ref].alignment = right
    for r in (2, 3, 4):
        ws.row_dimensions[r].height = 24

    logo = _proforma_logo(proforma, settings)
    if logo:
        try:
            from openpyxl.drawing.image import Image as XlImage
            from openpyxl.drawing.spreadsheet_drawing import (OneCellAnchor,
                                                              AnchorMarker)
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            from openpyxl.utils.units import pixels_to_EMU
            from PIL import Image as PILImage
            with PILImage.open(logo) as pil:
                lw, lh = pil.size
            max_h = 62
            scale = min(max_h / lh, 1.0)            # cap height, no upscaling
            img_h = int(lh * scale)
            img_w = int(lw * scale)
            # Row 5 becomes the logo row (the bottom of the header area).
            ws.row_dimensions[5].height = int(img_h * 72 / 96) + 10
            col_px = int((ws.column_dimensions["C"].width or 10) * 7 + 5)
            row_px = int(ws.row_dimensions[5].height * 96 / 72)
            col_off = max(0, (col_px - img_w) // 2)   # center in column C
            row_off = max(0, (row_px - img_h) // 2)   # center within row 5
            img = XlImage(logo)
            img.width, img.height = img_w, img_h
            marker = AnchorMarker(col=2, colOff=pixels_to_EMU(col_off),
                                  row=4, rowOff=pixels_to_EMU(row_off))
            ext = XDRPositiveSize2D(cx=pixels_to_EMU(img_w),
                                    cy=pixels_to_EMU(img_h))
            ws.add_image(img, OneCellAnchor(_from=marker, ext=ext))
        except Exception:
            pass                              # logo is optional

    # Table header
    hr = 6
    fill = PatternFill("solid", start_color="DBEAFE", end_color="DBEAFE")
    for c, h in enumerate(HEADERS + ["عکس"], 1):
        cell = ws.cell(hr, c, h)
        cell.font, cell.fill = bold, fill
        cell.alignment, cell.border = center, box
    ws.row_dimensions[hr].height = 26

    # Lines
    r = hr + 1
    for i, it in enumerate(items, 1):
        desc = str(it.get("description") or "")
        lines = sum(max(1, math.ceil(len(p) / 58)) for p in desc.split("\n")) \
            if desc else 1
        values = [i, it.get("model") or "", desc, _n(it.get("quantity")),
                  _n(it.get("unit_price")), _n(it.get("total_price"))]
        for c, v in enumerate(values, 1):
            cell = ws.cell(r, c, v)
            cell.font, cell.border = norm, box
            cell.alignment = right if c in (2, 3) else center
            if c in (5, 6):
                cell.number_format = "#,##0"
        # Product photo in column G (from data/category.db via product_id),
        # fitted to a small box and centered within the G cell.
        photo = _product_image_path(it.get("product_id"))
        nw = nh = 0
        if photo:
            try:
                from PIL import Image as PILImage
                with PILImage.open(photo) as pil:
                    iw, ih = pil.size
                bw, bh = 60, 40                        # small photo box (px)
                scale = min(bw / iw, bh / ih, 1.0)     # fit box, never upscale
                nw, nh = int(iw * scale), int(ih * scale)
            except Exception:
                photo = ""                              # photo is optional
        # Row height must fit both the description text and the (centered) photo.
        ws.row_dimensions[r].height = max(24, 15 * lines + 6,
                                          int(nh * 0.75 + 8) if nh else 24)
        if photo:
            from openpyxl.drawing.image import Image as XlImage
            from openpyxl.drawing.spreadsheet_drawing import (OneCellAnchor,
                                                              AnchorMarker)
            from openpyxl.drawing.xdr import XDRPositiveSize2D
            from openpyxl.utils.units import pixels_to_EMU
            col_px = int((ws.column_dimensions["G"].width or 20) * 7 + 5)
            row_px = int(ws.row_dimensions[r].height * 96 / 72)
            img = XlImage(photo)
            img.width, img.height = nw, nh
            col_off = max(0, (col_px - nw) // 2)
            row_off = max(0, (row_px - nh) // 2)
            marker = AnchorMarker(col=6, colOff=pixels_to_EMU(col_off),
                                  row=r - 1, rowOff=pixels_to_EMU(row_off))
            ext = XDRPositiveSize2D(cx=pixels_to_EMU(nw), cy=pixels_to_EMU(nh))
            ws.add_image(img, OneCellAnchor(_from=marker, ext=ext))
        r += 1

    # Total
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    ws.cell(r, 1, "جمع کل:").font = Font(name="Tahoma", bold=True, size=13)
    ws.cell(r, 1).alignment = right
    tot = ws.cell(r, 6, sum(_n(it.get("total_price")) for it in items))
    tot.font, tot.number_format = Font(name="Tahoma", bold=True, size=13), "#,##0"
    tot.alignment = center
    tot_word = ws.cell(r, 7, "تومان")
    tot_word.font, tot_word.alignment = Font(name="Tahoma", bold=True, size=13), center
    for c in range(1, 8):
        ws.cell(r, c).border = box
    ws.row_dimensions[r].height = 28
    r += 1

    for note in _notes(settings):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        ws.cell(r, 1, note).font = norm
        ws.cell(r, 1).alignment = right
        ws.row_dimensions[r].height = 22
        r += 1

    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    wb.save(path)


# -------------------------------------------------------------------- PDF

def _find_fonts():
    """(regular, bold) TTF paths that contain Arabic-script glyphs."""
    win = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    candidates = [
        (HERE / "assets" / "Vazirmatn-Regular.ttf",
         HERE / "assets" / "Vazirmatn-Bold.ttf"),
        (win / "tahoma.ttf", win / "tahomabd.ttf"),
        (win / "arial.ttf", win / "arialbd.ttf"),
        (Path("/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"),
         Path("/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf")),
    ]
    for reg, bld in candidates:
        if reg.exists():
            return str(reg), str(bld if bld.exists() else reg)
    raise RuntimeError(
        "فونت فارسی پیدا نشد. فایل Vazirmatn-Regular.ttf را در پوشهٔ assets بگذارید.")


def build_pdf(path, proforma, items, settings):
    from fpdf import FPDF
    from fpdf.fonts import FontFace

    reg, bld = _find_fonts()
    pdf = FPDF(orientation="P", unit="mm", format="A4")
    pdf.set_margins(10, 10, 10)
    pdf.set_auto_page_break(True, 12)
    pdf.add_font("F", "", reg)
    pdf.add_font("F", "B", bld)
    pdf.set_text_shaping(True)               # joins letters + RTL order (needs uharfbuzz)
    pdf.add_page()
    W = 190

    pdf.set_font("F", "B", 18)
    pdf.set_text_color(192, 0, 0)
    pdf.cell(W, 12, f"(( {TITLE} ))", align="C",
             new_x="LMARGIN", new_y="NEXT")
    pdf.set_text_color(0, 0, 0)

    top = pdf.get_y() + 2
    logo = _proforma_logo(proforma, settings)

    # right: applicant / address ; left: number / date
    pdf.set_font("F", "B", 11)
    pdf.set_xy(130, top)
    pdf.multi_cell(70, 7, f"متقاضی: {proforma.get('applicant') or ''}", align="R",
                   new_x="LEFT", new_y="NEXT")
    pdf.set_font("F", "", 10)
    pdf.set_x(130)
    pdf.multi_cell(70, 6, f"آدرس: {proforma.get('address') or ''}", align="R",
                   new_x="LEFT", new_y="NEXT")
    right_end = pdf.get_y()
    pdf.set_font("F", "B", 11)
    pdf.set_xy(10, top)
    pdf.cell(60, 7, f"شماره: {proforma.get('number') or ''}", align="L",
             new_x="LEFT", new_y="NEXT")
    pdf.cell(60, 7, f"تاریخ: {proforma.get('invoice_date') or ''}", align="L",
             new_x="LEFT", new_y="NEXT")
    header_bottom = max(right_end, top + 22) + 3

    # Centered logo line at the bottom of the header, just above the table.
    if logo and os.path.isfile(logo):
        try:
            from PIL import Image as PILImage
            with PILImage.open(logo) as im:
                lw, lh = im.size
            logo_h = 16.0
            logo_w = logo_h * lw / lh
            pdf.image(logo, x=105 - logo_w / 2, y=header_bottom,
                      h=logo_h, w=logo_w)
            header_bottom += logo_h + 3
        except Exception:
            pass                                  # logo is optional
    pdf.set_y(header_bottom)

    # ---- Table (manual, so product photos can be embedded in a last column).
    # Physical left->right order is the reverse of the logical RTL order, with a
    # trailing photo column:  کل | واحد | مقدار | شرح | مدل | ردیف | عکس
    pdf.set_auto_page_break(False)
    ty = pdf.get_y()
    left = pdf.l_margin
    col_w = [18, 30, 28, 14, 62, 28, 10]       # عکس|کل|واحد|مقدار|شرح|مدل|ردیف
    head_texts = ["عکس"] + list(reversed(HEADERS))
    line_h = 5.5
    img_h = 16

    def next_y(h):
        if pdf.get_y() + h > pdf.h - pdf.b_margin:
            pdf.add_page()
            return pdf.t_margin
        return pdf.get_y()

    def row_box(x, y, h, widths):
        total = sum(widths)
        pdf.line(x, y, x + total, y)
        pdf.line(x, y + h, x + total, y + h)
        cx = x
        for w in widths:
            pdf.line(cx, y, cx, y + h)
            cx += w
        pdf.line(cx, y, cx, y + h)

    def cell_text(x, y, w, h, text, align="CENTER", bold=False, font_size=9):
        pdf.set_font("F", "B" if bold else "", font_size)
        pdf.set_xy(x, y + (h - font_size) / 2)
        pdf.cell(w, font_size, text, align=align, border=0,
                 new_x="RIGHT", new_y="TOP")

    def place_photo(x, y, w, h, photo):
        if not photo:
            return
        try:
            from PIL import Image
            with Image.open(photo) as im:
                iw, ih = im.size
            s = min((w - 4) / iw, (h - 4) / ih, 1.0)   # fit, never upscale
            dw, dh = iw * s, ih * s
            pdf.image(photo, x + (w - dw) / 2, y + (h - dh) / 2, w=dw, h=dh)
        except Exception:
            pass                                         # photo is optional

    pdf.set_text_color(0, 0, 0)

    # Header row
    hdr_h = 8
    y0 = next_y(hdr_h)
    pdf.set_fill_color(219, 234, 254)
    pdf.rect(left, y0, W, hdr_h, style="F")
    row_box(left, y0, hdr_h, col_w)
    x = left
    for t, w in zip(head_texts, col_w):
        cell_text(x, y0, w, hdr_h, t, "CENTER", bold=True, font_size=10)
        x += w
    pdf.set_y(y0 + hdr_h)

    # Item rows
    for i, it in enumerate(items, 1):
        photo = _product_image_path(it.get("product_id"))
        desc = str(it.get("description") or "")
        pdf.set_font("F", "", 9)
        if desc:
            dlines = pdf.multi_cell(col_w[4] - 4, line_h, desc, align="R",
                                    split_only=True) or []
        else:
            dlines = []
        n = len(dlines) if dlines else 1
        rh = max(n * line_h + 4, 12)
        if photo:
            rh = max(rh, img_h + 4)
        y0 = next_y(rh)
        row_box(left, y0, rh, col_w)
        x = left
        # col0: product photo (leftmost = end of the RTL table)
        place_photo(x, y0, col_w[0], rh, photo)
        x += col_w[0]
        # col1: total price
        cell_text(x, y0, col_w[1], rh, f"{_n(it.get('total_price')):,}", "CENTER")
        x += col_w[1]
        # col2: unit price
        cell_text(x, y0, col_w[2], rh, f"{_n(it.get('unit_price')):,}", "CENTER")
        x += col_w[2]
        # col3: quantity
        cell_text(x, y0, col_w[3], rh, str(_n(it.get("quantity"))), "CENTER")
        x += col_w[3]
        # col4: description (multi-line, right aligned)
        if dlines:
            pdf.set_font("F", "", 9)
            pdf.set_xy(x + 1.5, y0 + 1.5)
            pdf.multi_cell(col_w[4] - 3, line_h, desc, align="R", border=0,
                           new_x="LEFT", new_y="NEXT")
        x += col_w[4]
        # col5: model
        cell_text(x, y0, col_w[5], rh, str(it.get("model") or ""), "RIGHT")
        x += col_w[5]
        # col6: row number (rightmost = first in RTL reading)
        cell_text(x, y0, col_w[6], rh, str(i), "CENTER")
        x += col_w[6]
        pdf.set_y(y0 + rh)

    # Total row: «تومان» in the leftmost (photo) column, number in "کل".
    total = sum(_n(it.get("total_price")) for it in items)
    th = 10
    y0 = next_y(th)
    block_start = left + col_w[0] + col_w[1]
    row_box(left, y0, th, [col_w[0], col_w[1], sum(col_w[2:])])
    cell_text(left, y0, col_w[0], th, "تومان", "CENTER", bold=True,
              font_size=10)
    cell_text(left + col_w[0], y0, col_w[1], th, f"{total:,}", "CENTER",
              bold=True, font_size=11)
    cell_text(block_start, y0, left + W - block_start, th, "جمع کل:", "RIGHT",
              bold=True, font_size=10)
    pdf.set_y(y0 + th)
    pdf.set_auto_page_break(True, 12)


    pdf.ln(3)
    pdf.set_font("F", "", 10)
    for note in _notes(settings):
        pdf.multi_cell(W, 6, note, align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.output(path)
