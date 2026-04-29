#!/usr/bin/env python3
"""
gen_mad.py — LCD Controller IP Micro-Architecture Document Generator
Output  : lcd_controller_mad.docx
Version : Step 1 — Skeleton: styles, page layout, cover page, TOC, headers/footers
"""

import os
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ============================================================
# PATHS
# ============================================================
OUTPUT_FILE = "lcd_controller_mad.docx"
IMAGES_DIR  = "images"

# ============================================================
# COLORS (ARM / Synopsys datasheet palette)
# ============================================================
CLR_NAVY    = RGBColor(0x1F, 0x4E, 0x79)   # Heading 1
CLR_BLUE    = RGBColor(0x2E, 0x75, 0xB6)   # Heading 2
CLR_DKGRAY  = RGBColor(0x40, 0x40, 0x40)   # Heading 3
CLR_BODY    = RGBColor(0x1A, 0x1A, 0x1A)   # Body text
CLR_WHITE   = RGBColor(0xFF, 0xFF, 0xFF)   # Table header text
CLR_ALTROW  = RGBColor(0xD9, 0xD9, 0xD9)   # Alternating table row
CLR_NOTEBG  = RGBColor(0xFF, 0xF2, 0xCC)   # NOTE box background
CLR_CAPTION = RGBColor(0x60, 0x60, 0x60)   # Figure/table captions
CLR_COVER_LINE = RGBColor(0x1F, 0x4E, 0x79)  # Cover page accent line

# Hex strings for XML (no '#')
HEX_TBLHDR  = "000000"   # Table header background (black)
HEX_ALTROW  = "D9D9D9"
HEX_NOTEBG  = "FFF2CC"
HEX_COVER_BG= "1F4E79"   # Cover title band
HEX_LTGRAY  = "E8E8E8"   # Placeholder image box

# ============================================================
# DOCUMENT CONSTANTS
# ============================================================
DOC_TITLE    = "Micro-Architecture Document"
DOC_SUBTITLE = "LCD Controller IP"
DOC_VERSION  = "Rev 1.0"
DOC_DATE     = "2026-04-28"
DOC_STATUS   = "Final"
DOC_COMPANY  = "[COMPANY NAME]"
DOC_CONFID   = "Confidential"
DOC_COPYRIGHT= f"© {DOC_COMPANY} 2026. All Rights Reserved."

# ============================================================
# XML HELPERS
# ============================================================

def _set_cell_shading(cell, fill_hex):
    """Apply solid background colour to a table cell."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    # Remove any existing shading
    for existing in tcPr.findall(qn('w:shd')):
        tcPr.remove(existing)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  fill_hex)
    tcPr.append(shd)


def _set_cell_borders(cell, color_hex="AAAAAA", sz="4"):
    """Apply thin border to all four sides of a cell."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn('w:tcBorders')):
        tcPr.remove(existing)
    tcBdr = OxmlElement('w:tcBorders')
    for side in ('top', 'left', 'bottom', 'right'):
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'),   'single')
        el.set(qn('w:sz'),    sz)
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), color_hex)
        tcBdr.append(el)
    tcPr.append(tcBdr)


def _set_para_spacing(para, before=0, after=60, line=None):
    """Set paragraph spacing (before/after in twips, line in twips)."""
    pPr  = para._p.get_or_add_pPr()
    for existing in pPr.findall(qn('w:spacing')):
        pPr.remove(existing)
    sp = OxmlElement('w:spacing')
    sp.set(qn('w:before'), str(before))
    sp.set(qn('w:after'),  str(after))
    if line:
        sp.set(qn('w:line'),     str(line))
        sp.set(qn('w:lineRule'), 'auto')
    pPr.append(sp)


def _add_bottom_border_to_para(para, color_hex, sz="8"):
    """Draw a bottom border line under a paragraph (used for H1 rule)."""
    pPr = para._p.get_or_add_pPr()
    for existing in pPr.findall(qn('w:pBdr')):
        pPr.remove(existing)
    pBdr   = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'),   'single')
    bottom.set(qn('w:sz'),    sz)
    bottom.set(qn('w:space'), '1')
    bottom.set(qn('w:color'), color_hex)
    pBdr.append(bottom)
    pPr.append(pBdr)


def _insert_field(run, field_code):
    """Insert a Word field (e.g. PAGE, NUMPAGES) into a run."""
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    run._r.append(fldChar1)

    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = field_code
    run._r.append(instr)

    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar2)


def _disable_autospace(para):
    """Disable auto-spacing between Asian and Latin text (cosmetic)."""
    pPr = para._p.get_or_add_pPr()
    for tag in ('w:autoSpaceDE', 'w:autoSpaceDN'):
        el = OxmlElement(tag)
        el.set(qn('w:val'), '0')
        pPr.append(el)


# ============================================================
# DOCUMENT SETUP
# ============================================================

def _setup_styles(doc):
    """Modify built-in styles for professional semiconductor datasheet look."""
    styles = doc.styles

    # --- Normal (body text) ---
    normal = styles['Normal']
    normal.font.name       = 'Calibri'
    normal.font.size       = Pt(10)
    normal.font.color.rgb  = CLR_BODY

    # --- Heading 1 ---
    h1 = styles['Heading 1']
    h1.font.name      = 'Calibri'
    h1.font.size      = Pt(16)
    h1.font.bold      = True
    h1.font.color.rgb = CLR_NAVY
    h1.font.italic    = False
    h1.paragraph_format.space_before = Pt(18)
    h1.paragraph_format.space_after  = Pt(4)

    # --- Heading 2 ---
    h2 = styles['Heading 2']
    h2.font.name      = 'Calibri'
    h2.font.size      = Pt(13)
    h2.font.bold      = True
    h2.font.color.rgb = CLR_BLUE
    h2.font.italic    = False
    h2.paragraph_format.space_before = Pt(12)
    h2.paragraph_format.space_after  = Pt(3)

    # --- Heading 3 ---
    h3 = styles['Heading 3']
    h3.font.name      = 'Calibri'
    h3.font.size      = Pt(11)
    h3.font.bold      = True
    h3.font.color.rgb = CLR_DKGRAY
    h3.font.italic    = False
    h3.paragraph_format.space_before = Pt(8)
    h3.paragraph_format.space_after  = Pt(2)

    # --- List Bullet ---
    try:
        lb = styles['List Bullet']
        lb.font.name      = 'Calibri'
        lb.font.size      = Pt(10)
        lb.font.color.rgb = CLR_BODY
    except KeyError:
        pass


def _set_page_layout(doc):
    """A4 page, 2.5 cm margins on all sides."""
    section = doc.sections[0]
    section.page_width    = Cm(21.0)
    section.page_height   = Cm(29.7)
    section.left_margin   = Cm(2.5)
    section.right_margin  = Cm(2.5)
    section.top_margin    = Cm(2.5)
    section.bottom_margin = Cm(2.5)


def _setup_headers_footers(doc):
    """
    Header  : [COMPANY NAME] (left) | LCD Controller IP — MAD (right)
    Footer  : Rev 1.0 | 2026-04-28 (left) | CONFIDENTIAL (centre) | Page X of Y (right)
    A thin separator line is placed on the header via a bottom border.
    """
    section = doc.sections[0]

    # ---- HEADER ----
    header = section.header
    header.is_linked_to_previous = False

    # Clear default content
    for para in header.paragraphs:
        for run in para.runs:
            run.text = ''

    # Use a 1-row, 2-col table for left / right alignment
    hdr_tbl = header.add_table(rows=1, cols=2, width=Cm(16.0))
    hdr_tbl.style = 'Table Grid'
    # Remove all visible borders from the header table
    for row in hdr_tbl.rows:
        for cell in row.cells:
            _clear_cell_borders(cell)

    # Left cell — company name
    l_cell = hdr_tbl.cell(0, 0)
    l_para = l_cell.paragraphs[0]
    l_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    lr = l_para.add_run(DOC_COMPANY)
    lr.font.name      = 'Calibri'
    lr.font.size      = Pt(9)
    lr.font.bold      = True
    lr.font.color.rgb = CLR_NAVY

    # Right cell — document title
    r_cell = hdr_tbl.cell(0, 1)
    r_para = r_cell.paragraphs[0]
    r_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rr = r_para.add_run('LCD Controller IP — Micro-Architecture Document')
    rr.font.name      = 'Calibri'
    rr.font.size      = Pt(9)
    rr.font.color.rgb = CLR_DKGRAY

    # Bottom border on last header paragraph (separator line)
    sep_para = header.add_paragraph()
    _set_para_spacing(sep_para, before=0, after=0)
    _add_bottom_border_to_para(sep_para, "1F4E79", sz="12")

    # ---- FOOTER ----
    footer = section.footer
    footer.is_linked_to_previous = False

    for para in footer.paragraphs:
        for run in para.runs:
            run.text = ''

    ftr_tbl = footer.add_table(rows=1, cols=3, width=Cm(16.0))
    ftr_tbl.style = 'Table Grid'
    for row in ftr_tbl.rows:
        for cell in row.cells:
            _clear_cell_borders(cell)

    # Left — version / date
    fl = ftr_tbl.cell(0, 0).paragraphs[0]
    fl.alignment = WD_ALIGN_PARAGRAPH.LEFT
    flr = fl.add_run(f'{DOC_VERSION} │ {DOC_DATE}')
    flr.font.name      = 'Calibri'
    flr.font.size      = Pt(8)
    flr.font.color.rgb = CLR_DKGRAY

    # Centre — confidential
    fc = ftr_tbl.cell(0, 1).paragraphs[0]
    fc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fcr = fc.add_run(DOC_CONFID.upper())
    fcr.font.name      = 'Calibri'
    fcr.font.size      = Pt(8)
    fcr.font.bold      = True
    fcr.font.color.rgb = CLR_NAVY

    # Right — page X of Y
    fr = ftr_tbl.cell(0, 2).paragraphs[0]
    fr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fr.add_run('Page ').font.size = Pt(8)
    pg_run = fr.add_run()
    pg_run.font.size = Pt(8)
    _insert_field(pg_run, 'PAGE')
    fr.add_run(' of ').font.size = Pt(8)
    tot_run = fr.add_run()
    tot_run.font.size = Pt(8)
    _insert_field(tot_run, 'NUMPAGES')


def _clear_cell_borders(cell):
    """Remove all visible borders from a cell (used in header/footer tables)."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for existing in tcPr.findall(qn('w:tcBorders')):
        tcPr.remove(existing)
    tcBdr = OxmlElement('w:tcBorders')
    for side in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement(f'w:{side}')
        el.set(qn('w:val'),   'none')
        el.set(qn('w:sz'),    '0')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), 'auto')
        tcBdr.append(el)
    tcPr.append(tcBdr)


# ============================================================
# CONTENT HELPERS  (reused throughout all sections)
# ============================================================

def add_h1(doc, number, title):
    """Numbered Heading 1 with bottom border rule."""
    para = doc.add_heading(f'{number}. {title}', level=1)
    _add_bottom_border_to_para(para, "1F4E79", sz="8")
    _set_para_spacing(para, before=240, after=80)
    return para


def add_h2(doc, number, title):
    """Numbered Heading 2."""
    para = doc.add_heading(f'{number} {title}', level=2)
    _set_para_spacing(para, before=160, after=40)
    return para


def add_h3(doc, number, title):
    """Numbered Heading 3."""
    para = doc.add_heading(f'{number} {title}', level=3)
    _set_para_spacing(para, before=100, after=20)
    return para


def add_body(doc, text):
    """Standard body paragraph."""
    para = doc.add_paragraph(text)
    para.style = doc.styles['Normal']
    _set_para_spacing(para, before=0, after=60)
    return para


def add_bullet(doc, text, level=0):
    """Bullet list item."""
    para = doc.add_paragraph(style='List Bullet')
    run = para.add_run(text)
    run.font.name      = 'Calibri'
    run.font.size      = Pt(10)
    run.font.color.rgb = CLR_BODY
    _set_para_spacing(para, before=0, after=20)
    return para


def add_note(doc, text):
    """Yellow NOTE box."""
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
    cell = tbl.cell(0, 0)
    _set_cell_shading(cell, HEX_NOTEBG)
    _set_cell_borders(cell, color_hex="D4A000", sz="4")
    para = cell.paragraphs[0]
    para.style = doc.styles['Normal']
    bold_run = para.add_run("NOTE:  ")
    bold_run.bold            = True
    bold_run.font.name       = 'Calibri'
    bold_run.font.size       = Pt(10)
    body_run = para.add_run(text)
    body_run.font.name       = 'Calibri'
    body_run.font.size       = Pt(10)
    body_run.font.color.rgb  = CLR_BODY
    doc.add_paragraph()    # vertical space after box
    return tbl


def add_table(doc, headers, rows, col_widths=None, caption=None):
    """
    Professional table with black header row and alternating grey rows.
    headers  : list of column header strings
    rows     : list of tuples / lists (one per data row)
    col_widths : list of Cm() widths (optional)
    caption  : string shown below the table (optional)
    """
    ncols = len(headers)
    tbl   = doc.add_table(rows=1 + len(rows), cols=ncols)
    tbl.style = 'Table Grid'
    tbl.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Optional column widths
    if col_widths:
        for i, w in enumerate(col_widths):
            for row in tbl.rows:
                row.cells[i].width = w

    # Header row
    hdr_row = tbl.rows[0]
    for i, hdr in enumerate(headers):
        cell = hdr_row.cells[i]
        _set_cell_shading(cell, HEX_TBLHDR)
        _set_cell_borders(cell, color_hex="FFFFFF", sz="4")
        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run = para.add_run(hdr)
        run.font.name      = 'Calibri'
        run.font.size      = Pt(9)
        run.font.bold      = True
        run.font.color.rgb = CLR_WHITE

    # Data rows
    for r_idx, row_data in enumerate(rows):
        tbl_row = tbl.rows[r_idx + 1]
        fill    = HEX_ALTROW if r_idx % 2 == 0 else "FFFFFF"
        for c_idx, cell_text in enumerate(row_data):
            cell = tbl_row.cells[c_idx]
            _set_cell_shading(cell, fill)
            _set_cell_borders(cell, color_hex="AAAAAA", sz="4")
            para = cell.paragraphs[0]
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            run = para.add_run(str(cell_text))
            run.font.name      = 'Calibri'
            run.font.size      = Pt(9)
            run.font.color.rgb = CLR_BODY

    # Caption below table
    if caption:
        cap_para = doc.add_paragraph()
        cap_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        cap_run = cap_para.add_run(caption)
        cap_run.font.name      = 'Calibri'
        cap_run.font.size      = Pt(9)
        cap_run.font.italic    = True
        cap_run.font.color.rgb = CLR_CAPTION
        _set_para_spacing(cap_para, before=20, after=80)

    doc.add_paragraph()   # space after table
    return tbl


def add_image_slot(doc, filename, caption, width_cm=14.0):
    """
    Insert an image if the file exists in images/.
    Otherwise draw a light-grey placeholder box.
    Caption is placed below the image, centred and italic.
    """
    img_path = os.path.join(IMAGES_DIR, filename)

    if os.path.exists(img_path):
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run()
        run.add_picture(img_path, width=Cm(width_cm))
    else:
        # Placeholder box
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.cell(0, 0)
        _set_cell_shading(cell, HEX_LTGRAY)
        _set_cell_borders(cell, color_hex="AAAAAA", sz="6")
        cell.width = Cm(width_cm)
        # Force a fixed height via XML
        tr  = cell._tc.getparent()
        trPr = tr.get_or_add_trPr()
        trH  = OxmlElement('w:trHeight')
        trH.set(qn('w:val'),  '1800')   # ~3.2 cm
        trH.set(qn('w:hRule'), 'exact')
        trPr.append(trH)

        para = cell.paragraphs[0]
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run(f'\n[ {filename} ]\nSave PNG to images/ folder')
        run.font.name      = 'Calibri'
        run.font.size      = Pt(10)
        run.font.italic    = True
        run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)
        doc.add_paragraph()

    # Caption
    cap_para = doc.add_paragraph()
    cap_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap_run = cap_para.add_run(caption)
    cap_run.font.name      = 'Calibri'
    cap_run.font.size      = Pt(9)
    cap_run.font.italic    = True
    cap_run.font.color.rgb = CLR_CAPTION
    _set_para_spacing(cap_para, before=20, after=120)


def add_code_block(doc, text):
    """Monospaced code / register-field block."""
    para = doc.add_paragraph()
    para.style = doc.styles['Normal']
    run = para.add_run(text)
    run.font.name      = 'Courier New'
    run.font.size      = Pt(9)
    run.font.color.rgb = CLR_DKGRAY
    _set_para_spacing(para, before=20, after=40)
    return para


def add_spacer(doc, lines=1):
    """Empty paragraph for vertical breathing room."""
    for _ in range(lines):
        para = doc.add_paragraph()
        _set_para_spacing(para, before=0, after=0)


# ============================================================
# COVER PAGE
# ============================================================

def build_cover_page(doc):
    """
    Professional semiconductor IP cover page:
      - Top band in navy with IP title
      - Document type, version, date, classification
      - Company placeholder box top-right
      - Copyright footer line
    """
    # ---- Top decorative band (1-row table, navy background) ----
    band_tbl = doc.add_table(rows=1, cols=2)
    band_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT

    # Left: IP title
    l_cell = band_tbl.cell(0, 0)
    _set_cell_shading(l_cell, HEX_COVER_BG)
    _clear_cell_borders(l_cell)
    l_cell.width = Cm(12)
    # Row height
    tr   = l_cell._tc.getparent()
    trPr = tr.get_or_add_trPr()
    trH  = OxmlElement('w:trHeight')
    trH.set(qn('w:val'),  '1400')
    trH.set(qn('w:hRule'), 'exact')
    trPr.append(trH)

    lp = l_cell.paragraphs[0]
    lp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    lr = lp.add_run('  LCD Controller IP')
    lr.font.name      = 'Calibri'
    lr.font.size      = Pt(22)
    lr.font.bold      = True
    lr.font.color.rgb = CLR_WHITE

    # Right: company placeholder
    r_cell = band_tbl.cell(0, 1)
    _set_cell_shading(r_cell, HEX_COVER_BG)
    _clear_cell_borders(r_cell)
    r_cell.width = Cm(4)
    rp = r_cell.paragraphs[0]
    rp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rr = rp.add_run(f'{DOC_COMPANY}  ')
    rr.font.name      = 'Calibri'
    rr.font.size      = Pt(11)
    rr.font.bold      = True
    rr.font.color.rgb = CLR_WHITE

    add_spacer(doc, 2)

    # ---- Subtitle ----
    sub_para = doc.add_paragraph()
    sub_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    sub_run = sub_para.add_run(DOC_TITLE)
    sub_run.font.name      = 'Calibri'
    sub_run.font.size      = Pt(28)
    sub_run.font.bold      = True
    sub_run.font.color.rgb = CLR_NAVY
    _set_para_spacing(sub_para, before=0, after=80)

    # Accent line under subtitle
    acc_para = doc.add_paragraph()
    _add_bottom_border_to_para(acc_para, "1F4E79", sz="16")
    _set_para_spacing(acc_para, before=0, after=160)

    add_spacer(doc, 2)

    # ---- Metadata table ----
    meta = [
        ('Document Number',  'LCD-CTRL-MAD-001'),
        ('Version',          DOC_VERSION),
        ('Date',             DOC_DATE),
        ('Status',           DOC_STATUS),
        ('Classification',   DOC_CONFID),
        ('Target Device',    'GC9306X — QVGA 240×320 RGB565'),
        ('Technology',       'Technology Independent (parameterised)'),
        ('Prepared by',      DOC_COMPANY + ' RTL Engineering'),
    ]
    meta_tbl = doc.add_table(rows=len(meta), cols=2)
    meta_tbl.alignment = WD_TABLE_ALIGNMENT.LEFT

    for i, (label, value) in enumerate(meta):
        l_cell = meta_tbl.cell(i, 0)
        r_cell = meta_tbl.cell(i, 1)
        _set_cell_shading(l_cell, "D9D9D9")
        _set_cell_shading(r_cell, "FFFFFF")
        _set_cell_borders(l_cell)
        _set_cell_borders(r_cell)
        l_cell.width = Cm(4.5)
        r_cell.width = Cm(11.5)

        lp = l_cell.paragraphs[0]
        lr = lp.add_run(label)
        lr.font.name      = 'Calibri'
        lr.font.size      = Pt(10)
        lr.font.bold      = True
        lr.font.color.rgb = CLR_BODY

        rp = r_cell.paragraphs[0]
        rr = rp.add_run(value)
        rr.font.name      = 'Calibri'
        rr.font.size      = Pt(10)
        rr.font.color.rgb = CLR_BODY

    add_spacer(doc, 4)

    # ---- Copyright footer on cover ----
    copy_para = doc.add_paragraph()
    copy_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    _add_bottom_border_to_para(copy_para, "1F4E79", sz="8")
    _set_para_spacing(copy_para, before=0, after=40)

    copy_txt = doc.add_paragraph()
    copy_txt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cr = copy_txt.add_run(DOC_COPYRIGHT + '  |  ' + DOC_CONFID)
    cr.font.name      = 'Calibri'
    cr.font.size      = Pt(9)
    cr.font.italic    = True
    cr.font.color.rgb = CLR_DKGRAY

    doc.add_page_break()


# ============================================================
# TABLE OF CONTENTS
# ============================================================

def build_toc(doc):
    """
    Insert a TOC heading and a Word TOC field.
    User must right-click → 'Update Field' (or press F9) in Word/LibreOffice
    to populate page numbers.
    """
    toc_heading = doc.add_paragraph('Table of Contents')
    toc_heading.style = doc.styles['Heading 1']
    toc_heading.runs[0].font.color.rgb = CLR_NAVY
    _add_bottom_border_to_para(toc_heading, "1F4E79", sz="8")
    _set_para_spacing(toc_heading, before=0, after=120)

    # TOC field — picks up Heading 1–3 styles automatically
    para = doc.add_paragraph()
    _set_para_spacing(para, before=0, after=0)
    run = para.add_run()

    fld_begin = OxmlElement('w:fldChar')
    fld_begin.set(qn('w:fldCharType'), 'begin')
    run._r.append(fld_begin)

    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = r'TOC \o "1-3" \h \z \u'
    run._r.append(instr)

    fld_sep = OxmlElement('w:fldChar')
    fld_sep.set(qn('w:fldCharType'), 'separate')
    run._r.append(fld_sep)

    placeholder = doc.add_paragraph()
    ph_run = placeholder.add_run(
        'Right-click here → Update Field to generate page numbers.'
    )
    ph_run.font.name      = 'Calibri'
    ph_run.font.size      = Pt(10)
    ph_run.font.italic    = True
    ph_run.font.color.rgb = RGBColor(0x80, 0x80, 0x80)

    fld_end = OxmlElement('w:fldChar')
    fld_end.set(qn('w:fldCharType'), 'end')
    run._r.append(fld_end)

    doc.add_page_break()


# ============================================================
# SECTION 1 — INTRODUCTION
# ============================================================

def build_section_1(doc):
    add_h1(doc, 1, 'Introduction')

    # 1.1 Document Purpose
    add_h2(doc, '1.1', 'Document Purpose')
    add_body(doc,
        'This Micro-Architecture Document (MAD) provides the complete architectural '
        'specification for the LCD Controller IP. It is intended for digital design '
        'engineers integrating the IP into an SoC, verification engineers developing '
        'testbenches, and software engineers writing display drivers. The document '
        'covers sub-block architecture, register interface, clock domain crossing '
        'strategy, reset architecture, SPI timing requirements, initialization '
        'sequences, and integration constraints.'
    )

    # 1.2 IP Overview
    add_h2(doc, '1.2', 'IP Overview')
    add_body(doc,
        'The LCD Controller IP is a fully synthesizable hardware display pipeline that '
        'transfers pixel data from system memory to SPI-connected LCD panels. It is '
        'designed for integration into embedded System-on-Chip (SoC) platforms where '
        'efficient display refresh with minimal CPU involvement is required.'
    )
    add_body(doc,
        'In many embedded systems, graphical data to be displayed on an LCD panel is '
        'stored in system memory as a frame buffer. This frame buffer contains pixel '
        'values arranged in rows and columns that correspond to the resolution of the '
        'display. To update the screen, these pixel values must be transmitted to the '
        'display controller using a specific command sequence and data format defined '
        'by the LCD driver device. Performing these operations entirely in software '
        'can consume significant CPU cycles and memory bandwidth.'
    )
    add_body(doc,
        'The LCD Controller IP offloads this task by implementing a dedicated hardware '
        'pipeline that automatically moves pixel data from system memory to the display '
        'interface. After initial configuration by software, the controller autonomously '
        'retrieves pixel data from memory, prepares the display interface, and streams '
        'pixel data to the LCD panel.'
    )
    add_body(doc,
        'Pixel data is fetched from system memory through an AXI4 master interface '
        'using an integrated DMA engine. The DMA engine supports two-dimensional frame '
        'buffer layouts with a programmable line stride, enabling efficient access to '
        'frame buffers that include padding between rows.'
    )
    add_body(doc,
        'To sustain continuous pixel transmission to the display interface, the '
        'controller employs a ping-pong double-buffer architecture implemented with '
        'internal SRAM line buffers. While one buffer transmits pixel data to the '
        'display, the second buffer is simultaneously filled with the next line of '
        'pixel data from memory. Hardware-managed buffer ownership ensures that memory '
        'reads and display transmission occur concurrently without data hazards or '
        'CPU intervention.'
    )
    add_body(doc,
        'The controller communicates with the display panel through a Serial Peripheral '
        'Interface (SPI). Many LCD driver chips require configuration commands that '
        'define the column and row address window before pixel data can be written. '
        'The IP therefore includes a command FIFO that allows software to enqueue LCD '
        'command bytes, which are transmitted to the display before pixel data transfer '
        'begins.'
    )
    add_body(doc,
        'To prevent visible artifacts such as screen tearing during display refresh, '
        'the controller supports synchronization with the display panel\'s '
        'Tearing Effect (TE) signal. The TE signal indicates when the display '
        'controller is ready to accept new frame data. The TE input is treated as an '
        'asynchronous signal and is synchronized into the system clock domain using a '
        'two-flip-flop synchronizer followed by a glitch filter and a Bresenham '
        'FPS divider, which allows the controller to trigger frames at a target rate '
        'lower than the native TE rate.'
    )
    add_body(doc,
        'Software configures the controller through an APB3 slave register interface. '
        'Configuration registers allow software to define frame buffer addresses, '
        'partial update Y-regions, SPI configuration parameters, frame timing, and '
        'interrupt behaviour. Once initialization is complete, the controller can '
        'continuously refresh the display with minimal software interaction.'
    )
    add_body(doc,
        'The architecture is optimized for SPI-connected LCD driver devices such as '
        'the GC9306X (QVGA 240×320, RGB565), and is compatible with other '
        'controllers that follow the standard column-address, page-address, and '
        'memory-write command sequence, including devices such as the ST7789 and '
        'ILI9341, subject to validation of command parameters and timing requirements.'
    )
    add_body(doc,
        'The controller supports both full-frame refresh and partial Y-region updates. '
        'Pixel data may be supplied either through the internal DMA engine or directly '
        'through an AXI4 slave pixel-push interface driven by an external master, '
        'allowing the IP to support both traditional frame-buffer display pipelines '
        'and streaming graphics engines.'
    )

    add_note(doc,
        '4 KB AXI burst boundary alignment is a software responsibility. '
        'The DMA engine does not split bursts at 4 KB boundaries. '
        'The frame buffer base address must be aligned such that no row burst '
        'crosses a 4 KB page boundary. See Section 16 for integration constraints.'
    )

    # 1.3 References
    add_h2(doc, '1.3', 'References and Related Documents')
    add_table(doc,
        headers=['Document', 'Reference', 'Revision'],
        rows=[
            ('GC9306X TFT LCD Driver Datasheet', 'Display GC9306X_DS_V1.pdf', 'V1'),
            ('AMBA® AXI4 Protocol Specification', 'ARM IHI0022', 'Issue E'),
            ('AMBA® APB3 Protocol Specification', 'ARM IHI0024', 'Issue E'),
            ('LCD Controller IP — Register Map', 'lcd_register_map.xlsx', 'Rev 1.0'),
            ('LCD Controller IP — RTL Source', 'lcd_controller_rtl.git', 'Rev 2.0'),
        ],
        col_widths=[Cm(6.5), Cm(5.5), Cm(2.5)],
        caption='Table 1-1. Referenced Documents'
    )

    doc.add_page_break()


# ============================================================
# SECTION 2 — FEATURES
# ============================================================

def build_section_2(doc):
    add_h1(doc, 2, 'Features')

    add_body(doc,
        'The LCD Controller IP delivers a complete, autonomous display refresh pipeline '
        'for SPI-connected LCD panels in embedded SoC designs. Key product features are '
        'summarised below.'
    )

    add_h2(doc, '2.1', 'Display Interface')
    add_bullet(doc, 'Supports 4-wire SPI (SCK, MOSI, CS#, D/CX) and 3-wire 9-bit SPI (D/C bit embedded) — selectable at runtime via WIRE_SEL.')
    add_bullet(doc, 'Programmable SCK rate up to 40 MHz via external PLL clock input (spi_clk).')
    add_bullet(doc, 'Hardware-controlled CS#, D/CX, and RESX pad signals — no CPU involvement during frame transfer.')
    add_bullet(doc, 'Fully programmable SPI timing parameters (CS setup/hold, D/CX setup/hold, CS idle) in SCK cycle units to satisfy any LCD driver timing specification.')
    add_bullet(doc, 'Compatible with GC9306X, ST7789, ILI9341, and other standard column-address / page-address / RAMWR LCD drivers.')

    add_h2(doc, '2.2', 'Autonomous DMA Frame Fetch')
    add_bullet(doc, 'Integrated AXI4 read-master DMA engine fetches pixel data directly from system memory — zero CPU involvement after configuration.')
    add_bullet(doc, 'Supports two-dimensional frame buffer layouts with programmable row stride, accommodating padded and non-contiguous frame buffers.')
    add_bullet(doc, 'Dual frame buffer registers (LCD_FB0_ADDR / LCD_FB1_ADDR) with runtime buffer selection for flicker-free double-buffering at the system memory level.')
    add_bullet(doc, 'Partial-frame Y-region update support: DMA fetches only the programmed row range, reducing memory bandwidth for UI overlays and partial screen updates.')

    add_h2(doc, '2.3', 'Ping-Pong Line Buffer')
    add_bullet(doc, 'Dual SRAM line buffers (Bank A and Bank B) sustain continuous pixel transmission with no pipeline stalls between DMA fetch and SPI output.')
    add_bullet(doc, 'Hardware-managed automatic buffer swap eliminates software involvement in buffer handoff during normal operation.')
    add_bullet(doc, 'Software-controlled swap mode available for applications requiring explicit buffer ownership control.')
    add_bullet(doc, 'Default configuration targets QVGA (240×320) RGB565. Line buffer width is configurable at synthesis via the LINE_WORDS parameter to support other resolutions; see Section 3 for pre-calculated values.')

    add_h2(doc, '2.4', 'Tearing Effect Synchronization')
    add_bullet(doc, 'Hardware TE synchronizer accepts asynchronous TE input from the display panel and synchronizes it to the system clock domain using a two-flip-flop metastability synchronizer and glitch filter.')
    add_bullet(doc, 'Bresenham FPS divider allows the controller to trigger frames at any rational fraction of the display\'s native TE rate — enabling 24, 30, or custom FPS from a 60 Hz TE signal with no software overhead.')
    add_bullet(doc, 'TE timeout watchdog generates a synthetic frame trigger if the TE signal is lost, keeping the display active and notifying software via interrupt.')
    add_bullet(doc, 'Configurable TE edge polarity (rising or falling) for compatibility with different display panel implementations.')

    add_h2(doc, '2.5', 'Command FIFO and Priority Management')
    add_bullet(doc, '64-entry command FIFO allows software to pre-load LCD command sequences (CASET, PASET, RAMWR, and custom commands) for autonomous transmission before pixel data.')
    add_bullet(doc, 'Supports command payloads of up to 4 bytes per entry, accommodating multi-byte commands such as CASET and PASET column/row address setup.')
    add_bullet(doc, 'Hardware priority multiplexer ensures command bytes always preempt pixel data when required, with FORCE_CMD override for mid-frame command injection.')
    add_bullet(doc, 'Half-empty interrupt enables software to refill the FIFO during burst transfers without polling.')

    add_h2(doc, '2.6', 'AXI4 Slave Pixel Push')
    add_bullet(doc, 'AXI4 write-only slave interface enables an external AXI master (GPU, FPGA fabric, or DMA controller) to push pixel data directly into the line buffers.')
    add_bullet(doc, 'Supports INCR, FIXED, and WRAP AXI4 burst types.')
    add_bullet(doc, 'Provides an alternative to the internal DMA engine for streaming graphics engines and hardware-accelerated rendering pipelines.')

    add_h2(doc, '2.7', 'Interrupt Controller')
    add_bullet(doc, '15-source interrupt controller with individual software-programmable enable masks (LCD_IRQ_EN register).')
    add_bullet(doc, 'Sticky W1C (write-1-to-clear) status bits ensure no interrupt event is silently lost even under high-frequency IRQ conditions.')
    add_bullet(doc, 'Categorised interrupt sources: completion events, warning conditions, fatal errors, and configuration errors — enabling efficient ISR triage.')
    add_bullet(doc, 'Single registered lcd_irq_o output to the SoC interrupt controller — glitch-free, level-sensitive.')
    add_bullet(doc, 'LCD_RAW_STATUS debug register provides live, unlatched view of all interrupt sources for software bring-up without configuring IRQ enables.')

    add_h2(doc, '2.8', 'Hardware Reset Controller')
    add_bullet(doc, 'Dedicated RESX controller generates a hardware display reset pulse with programmable LOW pulse width and post-reset stabilization delay.')
    add_bullet(doc, 'Default pulse width of 5000 sys_clk cycles (12.5 µs at 400 MHz) exceeds the GC9306X minimum 10 µs requirement by 25%.')
    add_bullet(doc, 'Soft reset (SOFT_RST) is automatically gated during an active RESX sequence — the display reset always completes cleanly.')

    add_h2(doc, '2.9', 'Clocking and Reset Architecture')
    add_bullet(doc, 'Three independent clock domains: APB configuration clock (PCLK), system pipeline clock (sys_clk, 400 MHz), and SPI output clock (spi_clk, 40 MHz).')
    add_bullet(doc, 'All clock domain crossings implemented with dedicated CDC wrapper modules — no ad-hoc synchronizers in the datapath.')
    add_bullet(doc, 'CDC_EN synthesis parameter enables full two-flip-flop synchronization (CDC_EN=1) or single-cycle bypass for same-clock integrations (CDC_EN=0).')
    add_bullet(doc, 'Independent resets for each clock domain: PRESETn (APB), sys_rst_n (system), spi_rst_n (SPI).')

    add_h2(doc, '2.10', 'Register Interface')
    add_bullet(doc, '23 APB3 slave registers at contiguous byte offsets 0x00–0x5C.')
    add_bullet(doc, 'Full register access type support: RW, RO, W1C, SC (self-clearing), and WO.')
    add_bullet(doc, 'PREADY-extended read (2-cycle) for registered read data path — compatible with standard APB3 masters.')
    add_bullet(doc, 'PSLVERR asserted on write-only register reads and undefined address accesses.')

    add_h2(doc, '2.11', 'Synthesizability and Portability')
    add_bullet(doc, 'Fully synthesizable RTL — no black-box primitives in the datapath. Technology-dependent elements (ICG cell, SRAM macros, RESX pad cell) are clearly identified and substitutable.')
    add_bullet(doc, 'Synthesis-time parameterization: LINE_WORDS controls line buffer depth for any display resolution; CDC_EN controls synchronizer implementation.')
    add_bullet(doc, 'Timing Bypass mode (TIMING_BYPASS=1) disables all SPI timing counters for logic analyser probing and SPI bring-up without hardware modification.')

    doc.add_page_break()


# ============================================================
# SECTION 3 — CONFIGURATION PARAMETERS
# ============================================================

def build_section_3(doc):
    add_h1(doc, 3, 'Configuration Parameters')

    add_body(doc,
        'The LCD Controller IP is parameterised at synthesis time to adapt to different display '
        'resolutions and integration environments. Synthesis-time parameters are set in the '
        'top-level module instantiation and are fixed at synthesis. Runtime behaviour is '
        'controlled exclusively through the APB3 register interface. In addition, the IP '
        'exposes a set of fixed hardware constants through read-only registers, enabling '
        'software to discover the IP identity and display geometry at boot without requiring '
        'hard-coded driver values.'
    )

    # ------------------------------------------------------------------
    # 3.1  Synthesis-Time Parameters
    # ------------------------------------------------------------------
    add_h2(doc, '3.1', 'Synthesis-Time Parameters')

    add_body(doc,
        'The following parameters are passed to the top-level module at instantiation. '
        'They determine internal line buffer sizing and clock-domain-crossing behaviour. '
        'All other configuration is performed at runtime through the register interface.'
    )

    add_table(doc,
        headers=['Parameter', 'Type', 'Default', 'Valid Range', 'Description'],
        rows=[
            ('LINE_WORDS', 'int', '120', '1 – 65535',
             'Number of 32-bit words in each ping-pong line buffer bank. '
             'Determines the SRAM depth allocated per bank. '
             'Must equal (horizontal pixels × bytes-per-pixel) ÷ 4 for the target pixel format. '
             'QVGA RGB565 default: 240 × 2 ÷ 4 = 120 words.'),
            ('ADDR_W', 'int', '7 ($clog2(LINE_WORDS))', 'Derived',
             'Line buffer word-address width. Automatically derived from LINE_WORDS as '
             '$clog2(LINE_WORDS). This is a localparam — do not override at instantiation. '
             'Shown here for reference only.'),
            ('CDC_EN', 'bit', '1', '0 or 1',
             '1 = Two-flip-flop CDC synchronizers enabled between PCLK and sys_clk (default; required '
             'when PCLK ≠ sys_clk). '
             '0 = Synchronizer bypass — permitted only when PCLK and sys_clk are the same signal. '
             'Setting CDC_EN = 0 with asynchronous clocks causes metastability.'),
        ],
        col_widths=[Cm(2.8), Cm(1.6), Cm(2.8), Cm(2.0), Cm(7.3)],
        caption='Table 3-1. Synthesis-time parameters'
    )

    add_note(doc,
        'ADDR_W must not be overridden at instantiation — it is computed internally by the RTL. '
        'LINE_WORDS must be consistent with the LCD_STRIDE register programmed at runtime: '
        'LCD_STRIDE (bytes) = LINE_WORDS × 4 for a packed frame buffer (no inter-row padding). '
        'If SRAM macro depth must be a power of 2, LINE_WORDS must also be a power of 2.'
    )

    # ------------------------------------------------------------------
    # 3.2  IP Fixed Constants
    # ------------------------------------------------------------------
    add_h2(doc, '3.2', 'IP Fixed Constants')

    add_body(doc,
        'The following constants are hard-wired in the RTL and are exposed through read-only '
        'APB registers. Software drivers should read these registers at initialisation rather '
        'than using compiled-in values, to ensure forward compatibility across IP revisions.'
    )

    add_table(doc,
        headers=['Constant', 'Value', 'Source Register', 'Description'],
        rows=[
            ('MAX_COL',       '240',    'LCD_INFO[11:0]',       'Maximum display columns supported (horizontal resolution).'),
            ('MAX_ROW',       '320',    'LCD_INFO[23:12]',      'Maximum display rows supported (vertical resolution).'),
            ('LINE_BUF_SIZE', '480 B',  'Derived (LINE_WORDS)', 'Byte capacity of each ping-pong line buffer bank: LINE_WORDS × 4.'),
            ('APERTURE_SIZE', '1024 B', 'LCD_SLAVE_INFO[31:0]', 'AXI slave pixel-push aperture size in bytes per bank.'),
            ('IP_ID',         '0xAC1D', 'LCD_VERSION[31:16]',   'IP identifier. Software may use this to confirm IP presence.'),
            ('IP_VER_MAJOR',  '1',      'LCD_VERSION[15:8]',    'IP major version number.'),
            ('IP_VER_MINOR',  '0',      'LCD_VERSION[7:0]',     'IP minor version number.'),
        ],
        col_widths=[Cm(2.8), Cm(2.0), Cm(3.8), Cm(7.9)],
        caption='Table 3-2. IP fixed constants exposed through read-only registers'
    )

    # ------------------------------------------------------------------
    # 3.3  Parameter Dependencies and Constraints
    # ------------------------------------------------------------------
    add_h2(doc, '3.3', 'Parameter Dependencies and Constraints')

    add_body(doc,
        'The following table summarises integration constraints that must be satisfied for '
        'correct operation. Violations may not cause immediate failure at synthesis but will '
        'result in functional errors at runtime.'
    )

    add_table(doc,
        headers=['Parameter', 'Constraint', 'Impact if Violated'],
        rows=[
            ('LINE_WORDS',
             'Must equal (display width in pixels × bytes-per-pixel) ÷ 4. '
             'Must also be consistent with the LCD_STRIDE register (LCD_STRIDE in bytes = '
             'LINE_WORDS × 4 for a packed frame buffer). '
             'If the SRAM macro requires a power-of-2 depth, LINE_WORDS must be a power of 2.',
             'Mismatch between LINE_WORDS and the programmed LCD_STRIDE causes AXI burst '
             'length errors or partial row fetches. Incorrect buffer depth corrupts the displayed '
             'image on every row — either truncating or overflowing the line buffer.'),
            ('CDC_EN = 0',
             'Permitted only when PCLK and sys_clk are the same clock signal and are '
             'phase-aligned. Must not be used in systems where PCLK and sys_clk differ.',
             'Metastability on all PCLK→sys_clk signal crossings. Results in undefined '
             'register read-back values and potential data corruption during DMA or SPI operation.'),
            ('CDC_EN = 1',
             'PCLK and sys_clk may be fully asynchronous. Multi-bit configuration fields '
             '(LCD_SPI_CFG, LCD_STRIDE, LCD_RESX_CFG0, LCD_PU_Y) cross clock domains without '
             'additional synchronization — they must only be written while the associated '
             'hardware block is idle.',
             'Writing multi-bit fields while the target block is active (DMA transferring, '
             'SPI transmitting) may produce transient glitches on those fields in the '
             'target clock domain, causing incorrect timing or corrupted pixel data.'),
        ],
        col_widths=[Cm(2.8), Cm(7.5), Cm(6.2)],
        caption='Table 3-3. Parameter dependencies and integration constraints'
    )

    # ------------------------------------------------------------------
    # 3.4  Resolution Quick-Reference
    # ------------------------------------------------------------------
    add_h2(doc, '3.4', 'Resolution Quick-Reference')

    add_body(doc,
        'The following table provides pre-calculated LINE_WORDS values for common display '
        'resolutions using the RGB565 pixel format (2 bytes per pixel). LINE_BUF_SIZE is '
        'the byte capacity of each ping-pong line buffer bank.'
    )

    add_table(doc,
        headers=['Resolution', 'Pixels/Row', 'Bytes/Row (RGB565)', 'LINE_WORDS', 'ADDR_W', 'LINE_BUF_SIZE'],
        rows=[
            ('QQVGA',          '160', '320',  '80',  '7', '320 B'),
            ('QVGA (default)', '240', '480',  '120', '7', '480 B'),
            ('HVGA',           '320', '640',  '160', '8', '640 B'),
            ('VGA',            '640', '1280', '320', '9', '1280 B'),
        ],
        col_widths=[Cm(3.0), Cm(2.4), Cm(3.2), Cm(2.4), Cm(2.0), Cm(3.5)],
        caption='Table 3-4. LINE_WORDS and buffer sizing for common resolutions (RGB565)'
    )

    doc.add_page_break()


# ============================================================
# SECTION 4 — ARCHITECTURE OVERVIEW
# ============================================================

def build_section_4(doc):
    add_h1(doc, 4, 'Architecture Overview')

    add_body(doc,
        'The LCD Controller IP is structured as a pipeline of dedicated hardware sub-blocks '
        'spanning three clock domains. An APB3 slave register interface provides software '
        'control and status visibility. Pixel data flows from system memory (or an external '
        'AXI master) through a ping-pong line buffer and a priority multiplexer to the SPI '
        'engine, which drives the LCD panel. All clock domain crossings are implemented '
        'through dedicated CDC wrapper modules.'
    )

    # ------------------------------------------------------------------
    # 4.1  Block Diagram
    # ------------------------------------------------------------------
    add_h2(doc, '4.1', 'Top-Level Block Diagram')

    add_image_slot(doc, 'top_block.png',
        'Figure 4-1. LCD Controller IP top-level block diagram',
        width_cm=15.0)

    add_body(doc,
        'The block diagram illustrates the ten sub-blocks and their interconnections across '
        'the three clock domains. The APB slave and CMD FIFO write side reside in the PCLK '
        'domain. The DMA engine, ping-pong buffer controller, priority multiplexer, TE '
        'synchronizer, RESX controller, and IRQ controller operate in the sys_clk domain. '
        'The SPI engine and its TX FIFO read side operate in the spi_clk domain.'
    )

    # ------------------------------------------------------------------
    # 4.2  Clock Domains
    # ------------------------------------------------------------------
    add_h2(doc, '4.2', 'Clock Domains')

    add_body(doc,
        'The IP uses three independent clock domains. All crossings between domains are '
        'implemented through dedicated CDC wrapper modules — no ad-hoc synchronizers exist '
        'in the datapath.'
    )

    add_table(doc,
        headers=['Clock', 'Frequency', 'Domain', 'Sub-blocks'],
        rows=[
            ('PCLK',    'SoC-defined',  'APB configuration',
             'lcd_regs_apb, lcd_apb_slave_top, lcd_cmd_fifo (write side)'),
            ('sys_clk', '400 MHz',      'System pipeline',
             'lcd_dma_engine, lcd_pp_ctrl, lcd_async_fifo_ctrl, lcd_cmd_fifo (read side), '
             'lcd_te_sync, lcd_resx_ctrl, lcd_axi_slave, IRQ controller'),
            ('spi_clk', '40 MHz',       'SPI output',
             'lcd_spi_engine, lcd_async_fifo (read side)'),
        ],
        col_widths=[Cm(2.2), Cm(2.5), Cm(3.0), Cm(8.8)],
        caption='Table 4-1. Clock domains'
    )

    add_body(doc,
        'The following table lists all clock domain crossings and the CDC wrapper module '
        'used for each. Multi-bit configuration fields (SPI timing, row stride, RESX width) '
        'cross from PCLK to sys_clk without synchronization — software must write these '
        'fields only while the target sub-block is idle.'
    )

    add_table(doc,
        headers=['Source', 'Destination', 'Signal(s)', 'CDC Module', 'Method'],
        rows=[
            ('PCLK',    'sys_clk', 'Hardware control pulses (DMA_EN, SOFT_RST, etc.)',
             'lcd_cdc_pulse_a2s', 'Toggle sync + edge detect'),
            ('sys_clk', 'PCLK',    'IRQ status pulses',
             'lcd_cdc_pulse_s2a', 'Toggle sync + edge detect'),
            ('spi_clk', 'sys_clk', 'spi_busy',
             'lcd_cdc_c2s',       '2-FF level sync'),
            ('spi_clk', 'PCLK',   'spi_busy',
             'lcd_cdc_c2a',       '2-FF level sync'),
            ('PCLK',    'sys_clk', 'Configuration register levels (multi-bit fields)',
             'lcd_cdc_a2s',       '2-FF level sync'),
            ('sys_clk', 'PCLK',   'Status register levels',
             'lcd_cdc_s2a',       '2-FF level sync'),
        ],
        col_widths=[Cm(1.8), Cm(2.2), Cm(5.5), Cm(3.5), Cm(3.5)],
        caption='Table 4-2. Clock domain crossings'
    )

    # ------------------------------------------------------------------
    # 4.3  Data Path
    # ------------------------------------------------------------------
    add_h2(doc, '4.3', 'Pixel Data Path')

    add_body(doc,
        'The pixel data path delivers pixel bytes from system memory (or an external AXI '
        'master) to the SPI engine. Two source modes are supported, selected by the '
        'DMA_SRC bit in LCD_CTRL. The source selection multiplexer is combinational — '
        'the selected path is active immediately when the mode bit is written.'
    )

    add_h3(doc, '4.3.1', 'DMA Source Mode (DMA_SRC = 0, default)')
    add_body(doc,
        'The internal DMA engine issues AXI4 read bursts to system memory, fetching one '
        'complete display row per burst. Pixel data is written into the inactive bank of the '
        'ping-pong line buffer. When the bank is full, hardware swaps ownership: the '
        'newly filled bank is handed to the priority multiplexer for SPI transmission while '
        'the previously active bank is cleared for the next row fetch. The DMA engine and '
        'SPI engine operate concurrently — the ping-pong architecture ensures no pipeline '
        'stall between memory fetch and SPI output under normal conditions.'
    )
    add_body(doc,
        'Data flow: System memory → AXI4 master (lcd_dma_engine) → Ping-pong buffer '
        '(lcd_pp_ctrl) → Priority MUX (lcd_async_fifo_ctrl) → Async TX FIFO '
        '(lcd_async_fifo) → SPI engine (lcd_spi_engine) → SPI pads.'
    )

    add_h3(doc, '4.3.2', 'AXI Slave Source Mode (DMA_SRC = 1)')
    add_body(doc,
        'An external AXI4 master (GPU, graphics accelerator, or external DMA controller) '
        'writes pixel data directly into the ping-pong line buffer through the AXI4 slave '
        'interface. The internal DMA engine is inactive in this mode. Buffer fill and swap '
        'follow the same ping-pong ownership protocol as DMA source mode.'
    )
    add_body(doc,
        'Data flow: External AXI4 master → AXI4 slave (lcd_axi_slave) → Ping-pong buffer '
        '(lcd_pp_ctrl) → Priority MUX (lcd_async_fifo_ctrl) → Async TX FIFO '
        '(lcd_async_fifo) → SPI engine (lcd_spi_engine) → SPI pads.'
    )

    # ------------------------------------------------------------------
    # 4.4  Control Path
    # ------------------------------------------------------------------
    add_h2(doc, '4.4', 'Control Path')

    add_h3(doc, '4.4.1', 'APB Configuration Path')
    add_body(doc,
        'Software configures the IP by writing to the 23 APB3 registers in the lcd_regs_apb '
        'block. Single-bit control signals (DMA_EN, TE_EN, SOFT_RST, and similar) are '
        'transferred to the sys_clk domain as hardware-controlled pulses via '
        'lcd_cdc_pulse_a2s. Multi-bit configuration fields (SPI timing parameters, row '
        'stride, RESX pulse width, partial-update Y range) are routed directly to the target '
        'sub-block without synchronization; software must ensure these fields are written '
        'only while the relevant sub-block is idle.'
    )

    add_h3(doc, '4.4.2', 'LCD Command Path (APB to GC9306X)')
    add_body(doc,
        'LCD command sequences required by the GC9306X (such as CASET, PASET, and RAMWR) '
        'are delivered through a dedicated command path independent of the pixel data path. '
        'Software writes command entries to LCD_CMD_FIFO (offset 0x30) via two consecutive '
        '32-bit APB writes — the first word carries the command byte and payload length, '
        'the second carries up to four payload bytes. The CMD FIFO assembles these into a '
        '64-bit entry and stores it in a 64-entry asynchronous FIFO (apb_clk write side, '
        'sys_clk read side).'
    )
    add_body(doc,
        'On the sys_clk side, the CMD FIFO unpacker extracts the command byte and payload '
        'bytes and presents them as a 9-bit byte stream (dc_flag + data[7:0]) to the '
        'priority multiplexer. The priority multiplexer routes command bytes to the SPI '
        'engine ahead of pixel bytes whenever the CMD FIFO is non-empty or FORCE_CMD is '
        'asserted. The SPI engine transmits each byte to the GC9306X with the D/CX signal '
        'driven low for command bytes and high for payload bytes.'
    )
    add_body(doc,
        'Command path: APB write → LCD_CMD_FIFO (0x30) → lcd_cmd_fifo (64-entry async '
        'FIFO) → Priority MUX (lcd_async_fifo_ctrl) → Async TX FIFO → lcd_spi_engine → '
        'SPI pads → GC9306X.'
    )

    add_h3(doc, '4.4.3', 'Interrupt Path')
    add_body(doc,
        'Each sub-block asserts a dedicated interrupt request signal to the IRQ controller '
        'in the sys_clk domain. The IRQ controller latches each source into a sticky W1C '
        'bit in LCD_STATUS and ORs the masked (LCD_IRQ_EN qualified) sources to produce a '
        'single interrupt pulse. This pulse is transferred to the PCLK domain via '
        'lcd_cdc_pulse_s2a and registered to produce the level-sensitive lcd_irq_o output '
        'to the SoC interrupt controller.'
    )

    add_h3(doc, '4.4.4', 'TE Synchronization Path')
    add_body(doc,
        'The tearing-effect signal from the GC9306X (te_pin_i) is treated as an asynchronous '
        'input. lcd_te_sync passes it through a two-flip-flop metastability synchronizer, '
        'applies a glitch filter, and uses a Bresenham-algorithm FPS divider to generate '
        'a single-cycle frame trigger pulse in the sys_clk domain at the programmed frame '
        'rate. This pulse initiates each DMA frame fetch cycle.'
    )

    add_h3(doc, '4.4.5', 'RESX Control Path')
    add_body(doc,
        'The display hardware reset sequence is initiated by software asserting '
        'RESX_ASSERT (LCD_RESX_CFG1[0]) via APB. lcd_resx_ctrl drives resx_n_o LOW for '
        'the programmed RESX_WIDTH sys_clk cycles, then holds it HIGH for RESX_DELAY '
        'cycles before signalling completion. The SOFT_RST control bit is internally gated '
        'during an active RESX sequence to prevent interference with the reset pulse.'
    )

    doc.add_page_break()


# ============================================================
# SECTION 13 — REGISTER REFERENCE
# ============================================================

def _reg_table(doc, reg_name, offset, reset, access, description, fields, table_num):
    """
    Render one register:  header block + bit-field table.
    fields : list of (bits, name, type, reset, description)
    """
    # -- Register header block --
    hdr_rows = [
        ('Register',  reg_name),
        ('Offset',    offset),
        ('Reset',     reset),
        ('Access',    access),
        ('Description', description),
    ]
    hdr_tbl = doc.add_table(rows=len(hdr_rows), cols=2)
    hdr_tbl.style = 'Table Grid'
    col_w = [Cm(3.5), Cm(13.0)]
    for r_idx, (label, value) in enumerate(hdr_rows):
        lc = hdr_tbl.cell(r_idx, 0)
        rc = hdr_tbl.cell(r_idx, 1)
        _set_cell_shading(lc, "D9D9D9")
        _set_cell_shading(rc, "FFFFFF")
        _set_cell_borders(lc)
        _set_cell_borders(rc)
        lc.width = col_w[0]
        rc.width = col_w[1]
        lp = lc.paragraphs[0]
        lr = lp.add_run(label)
        lr.font.name = 'Calibri'; lr.font.size = Pt(9); lr.font.bold = True
        lr.font.color.rgb = CLR_BODY
        rp = rc.paragraphs[0]
        rr = rp.add_run(value)
        rr.font.name = 'Calibri'; rr.font.size = Pt(9)
        rr.font.color.rgb = CLR_BODY

    doc.add_paragraph()   # small gap

    # -- Bit-field table --
    add_table(doc,
        headers=['Bits', 'Field', 'Type', 'Reset', 'Description'],
        rows=fields,
        col_widths=[Cm(1.8), Cm(4.0), Cm(1.4), Cm(2.0), Cm(7.3)],
        caption=f'Table 13-{table_num}. {reg_name} bit-field description'
    )


def build_section_7(doc):
    add_h1(doc, 7, 'Sub-Block Descriptions')

    add_body(doc,
        'This section provides a detailed description of each sub-block within the LCD '
        'Controller IP. For each block, the interface, internal architecture, and '
        'key operating behaviour are described. The complete register bit-field reference '
        'is in Section 13.'
    )

    # ------------------------------------------------------------------
    # 7.1  lcd_regs_apb — APB Register Block
    # ------------------------------------------------------------------
    add_h2(doc, '7.1', 'lcd_regs_apb — APB Register Block')

    add_body(doc,
        'lcd_regs_apb is the APB3 slave register block. It implements all 23 configuration '
        'and status registers and provides the sole software interface to the IP. All '
        'register accesses are single-beat APB transfers; burst access is not supported. '
        'The block operates entirely in the PCLK domain.'
    )

    # Port list
    add_h3(doc, '7.1.1', 'Interface')

    add_table(doc,
        headers=['Port', 'Width', 'Direction', 'Description'],
        rows=[
            ('PCLK',    '1',  'in',  'APB clock. All register logic is synchronous to this clock.'),
            ('PRESETn', '1',  'in',  'APB reset, active-low asynchronous. Resets all writable register fields to their documented reset values.'),
            ('PSEL',    '1',  'in',  'APB select. Qualifies the start of a transfer.'),
            ('PENABLE', '1',  'in',  'APB enable. Asserted on the second and subsequent cycles of a transfer.'),
            ('PWRITE',  '1',  'in',  '1 = write transfer. 0 = read transfer.'),
            ('PADDR',   '32', 'in',  'APB byte address. Register offsets are 0x00–0x5C. Bits [31:7] are ignored.'),
            ('PWDATA',  '32', 'in',  'APB write data.'),
            ('PRDATA',  '32', 'out', 'APB read data. Valid one cycle after PENABLE (registered output).'),
            ('PREADY',  '1',  'out', 'APB ready. Held low for one additional cycle on read transfers (registered read path). Always asserted on write transfers with no wait states.'),
            ('PSLVERR', '1',  'out', 'APB slave error. Asserted for reads of write-only registers (LCD_CMD_FIFO) and accesses to undefined addresses.'),
            ('cfg_*_o', '—',  'out', 'Configuration register field outputs to all sub-blocks (one signal per register field). Driven combinationally from register flops.'),
            ('sts_*_i', '—',  'in',  'Status and interrupt inputs from sub-blocks. Fed into read-only and W1C register fields.'),
        ],
        col_widths=[Cm(2.8), Cm(1.4), Cm(2.0), Cm(10.3)],
        caption='Table 7-1. lcd_regs_apb interface'
    )

    # Behaviour
    add_h3(doc, '7.1.2', 'Operating Behaviour')

    add_body(doc,
        'Write transfers complete in a single PCLK cycle with PREADY asserted immediately '
        '(zero wait states). The written value is available on the corresponding cfg_*_o '
        'output on the following PCLK rising edge.'
    )

    add_body(doc,
        'Read transfers insert one additional wait state: PREADY is deasserted on the first '
        'ACCESS cycle and asserted on the second, delivering registered (pipeline-stable) '
        'read data on PRDATA. This eliminates combinational paths from status inputs through '
        'the APB read mux to PRDATA.'
    )

    add_body(doc,
        'Self-clearing (SC) fields (SOFT_RST, FORCE_CMD, RESX_ASSERT, BUF_FLUSH, '
        'FIFO_FLUSH) are cleared by hardware one sys_clk cycle after assertion. Software '
        'does not need to explicitly clear these bits.'
    )

    add_body(doc,
        'W1C fields (all bits in LCD_STATUS and LCD_IRQ_EN-qualified sources) are cleared '
        'by writing a 1 to the corresponding bit position. Writing 0 has no effect. '
        'LCD_RAW_STATUS is a read-only combinational view of live status — it does not '
        'latch and cannot be cleared.'
    )

    add_note(doc,
        'Multi-bit configuration fields that cross to the sys_clk domain '
        '(LCD_SPI_CFG, LCD_STRIDE, LCD_RESX_CFG0, LCD_PU_Y) are not re-synchronized '
        'after the PCLK→sys_clk boundary. Software must write these registers only when '
        'the target sub-block is idle to avoid metastable glitches.'
    )

    # Waveforms
    add_h3(doc, '7.1.3', 'Transfer Waveforms')

    add_image_slot(doc, 'apb_write_wave.png',
        'Figure 7-1. APB3 write transfer — zero wait states',
        width_cm=14.0)

    add_image_slot(doc, 'apb_read_wave.png',
        'Figure 7-2. APB3 read transfer — one wait state (registered output)',
        width_cm=14.0)

    add_spacer(doc, 1)

    # ------------------------------------------------------------------
    # 7.2  lcd_dma_engine — AXI4 Read-Master DMA Engine
    # ------------------------------------------------------------------
    add_h2(doc, '7.2', 'lcd_dma_engine — AXI4 Read-Master DMA Engine')

    add_body(doc,
        'lcd_dma_engine is an AXI4 read-only master that autonomously fetches pixel data '
        'from system memory and streams it row-by-row into the ping-pong line buffer. '
        'It operates entirely in the sys_clk domain and is active only when DMA_SRC = 0. '
        'One AXI4 INCR burst is issued per display row; the burst length is derived from '
        'the programmed row stride.'
    )

    add_h3(doc, '7.2.1', 'Interface')

    add_table(doc,
        headers=['Port', 'Width', 'Dir', 'Description'],
        rows=[
            # Clock / Reset
            ('sys_clk',            '1',     'in',  'System clock (400 MHz).'),
            ('sys_rst_n',          '1',     'in',  'Active-low asynchronous reset.'),
            ('soft_rst_i',         '1',     'in',  'Synchronous soft reset. Forces FSM to DMA_IDLE immediately.'),
            # Control
            ('frame_trigger_i',    '1',     'in',  '1-cycle pulse: initiates a new frame fetch. Accepted only when FSM is in DMA_IDLE; pulses arriving during an active frame are ignored.'),
            # Config
            ('fb0_addr_i',         '32',    'in',  'Frame buffer 0 base address (LCD_FB0_ADDR). Must be stable before frame trigger.'),
            ('fb1_addr_i',         '32',    'in',  'Frame buffer 1 base address (LCD_FB1_ADDR).'),
            ('fb_sel_i',           '1',     'in',  'Frame buffer select: 0 = FB0, 1 = FB1 (LCD_CTRL[FB_SEL]).'),
            ('stride_i',           '16',    'in',  'Row stride in bytes (LCD_STRIDE). Latched at frame start. Must be a multiple of 4.'),
            # AXI4 Read Master
            ('m_arid_o',           '4',     'out', 'AXI transaction ID. Fixed at 4\'h0 (single outstanding transaction).'),
            ('m_araddr_o',         '32',    'out', 'AXI read address. Points to start of current row.'),
            ('m_arlen_o',          '8',     'out', 'AXI burst length (beats − 1). Computed as stride[9:2] − 1. QVGA: 119.'),
            ('m_arsize_o',         '3',     'out', 'AXI beat size. Fixed at 3\'b010 (4 bytes per beat).'),
            ('m_arburst_o',        '2',     'out', 'AXI burst type. Fixed at 2\'b01 (INCR).'),
            ('m_arvalid_o',        '1',     'out', 'AXI AR channel valid.'),
            ('m_arready_i',        '1',     'in',  'AXI AR channel ready from interconnect.'),
            ('m_rdata_i',          '32',    'in',  'AXI read data (2 RGB565 pixels per beat).'),
            ('m_rresp_i',          '2',     'in',  'AXI read response. OKAY (2\'b00) expected; any other value triggers error abort.'),
            ('m_rlast_i',          '1',     'in',  'Last beat of AXI burst.'),
            ('m_rvalid_i',         '1',     'in',  'AXI R channel valid.'),
            ('m_rready_o',         '1',     'out', 'AXI R channel ready. Deasserted (backpressure) when ping-pong write buffer is full.'),
            # Ping-pong write
            ('pp_wr_en_o',         '1',     'out', 'Ping-pong buffer write enable.'),
            ('pp_wr_busy_i',       '1',     'in',  'Ping-pong write buffer full. DMA stalls the AXI R channel when asserted.'),
            ('pp_wr_addr_o',       'ADDR_W','out', 'Ping-pong write word address (0 to LINE_WORDS−1).'),
            ('pp_wr_data_o',       '32',    'out', 'Ping-pong write data (forwarded directly from m_rdata_i).'),
            # Status / IRQ
            ('active_pixel_burst_o','1',    'out', 'Asserted in all non-IDLE states. Controls priority MUX to prevent CMD bytes from interleaving mid-frame.'),
            ('frame_done_irq_o',   '1',     'out', '1-cycle pulse when the last row has been pushed to the ping-pong buffer.'),
            ('axi_err_irq_o',      '1',     'out', '1-cycle pulse on AXI RRESP error. Frame is aborted; DMA returns to IDLE.'),
            ('err_addr_o',         '32',    'out', 'AXI read address of the failing burst. Latched into LCD_ERR_ADDR by top level on axi_err_irq_o.'),
        ],
        col_widths=[Cm(3.8), Cm(1.6), Cm(1.2), Cm(9.9)],
        caption='Table 7-2. lcd_dma_engine interface'
    )

    add_h3(doc, '7.2.2', 'FSM Description')

    add_image_slot(doc, 'dma_fsm.png',
        'Figure 7-3. lcd_dma_engine FSM state diagram',
        width_cm=13.0)

    add_table(doc,
        headers=['State', 'Description', 'Exit Condition'],
        rows=[
            ('DMA_IDLE',
             'Quiescent state. Awaits a frame_trigger_i pulse. '
             'Frame buffer address and stride are latched on entry.',
             'frame_trigger_i = 1'),
            ('DMA_ADDR',
             '1-cycle setup state. Latches stride_i into stride_r; computes '
             'arlen_r = stride_r[9:2] − 1. For QVGA (stride=480): arlen=119.',
             'Unconditional after 1 cycle'),
            ('DMA_AR_PHASE',
             'Asserts m_arvalid_o and presents the current row address on '
             'm_araddr_o. Holds until the AXI interconnect asserts m_arready_i.',
             'm_arready_i = 1'),
            ('DMA_R_PHASE',
             'Accepts AXI R beats. Each accepted beat is written to the ping-pong '
             'buffer. m_rready_o is deasserted when pp_wr_busy_i is asserted, '
             'stalling the AXI R channel without violating protocol. Any beat with '
             'RRESP ≠ OKAY sets an internal error flag.',
             'm_rlast_i = 1 (error: → IDLE; no error: → NEXT_ROW)'),
            ('DMA_NEXT_ROW',
             '1-cycle state. Advances the row address by stride_r, resets the '
             'write address counter, and decrements the row counter. Fires '
             'frame_done_irq_o when the last row completes.',
             'row_cnt = 1 → IDLE; row_cnt > 1 → AR_PHASE'),
        ],
        col_widths=[Cm(3.0), Cm(8.5), Cm(5.0)],
        caption='Table 7-3. lcd_dma_engine FSM states'
    )

    add_h3(doc, '7.2.3', 'AXI Burst Parameters')

    add_table(doc,
        headers=['Signal', 'Value', 'Notes'],
        rows=[
            ('m_arid_o',    '4\'h0',          'Fixed. Single outstanding transaction — no out-of-order responses.'),
            ('m_arsize_o',  '3\'b010',         '4 bytes per beat.'),
            ('m_arburst_o', '2\'b01 (INCR)',   'Incrementing burst. FIXED and WRAP not used.'),
            ('m_arlen_o',   'stride[9:2] − 1', 'Latched in DMA_ADDR. QVGA default: 119 (120 beats × 4 B = 480 B/row).'),
            ('m_araddr_o',  'ar_addr_r',       'Updated per row in DMA_NEXT_ROW by adding stride_r.'),
        ],
        col_widths=[Cm(2.8), Cm(3.5), Cm(10.2)],
        caption='Table 7-4. AXI4 read master burst parameters'
    )

    add_h3(doc, '7.2.4', 'Address Computation')

    add_body(doc,
        'The DMA engine computes row addresses by accumulation — no multiplier is used. '
        'At frame start, ar_addr_r is initialised to the selected frame buffer base address '
        '(LCD_FB0_ADDR or LCD_FB1_ADDR). After each completed row, DMA_NEXT_ROW adds '
        'stride_r (zero-extended to 32 bits) to ar_addr_r. This produces the exact byte '
        'address of each row for a fixed-stride two-dimensional frame buffer.'
    )

    add_h3(doc, '7.2.5', 'Error Handling')

    add_body(doc,
        'If any R-channel beat carries a RRESP value other than OKAY (2\'b00), the DMA '
        'engine records the error internally and continues receiving the current burst to '
        'maintain AXI protocol compliance. On the last beat (m_rlast_i), it asserts '
        'axi_err_irq_o for one sys_clk cycle, records the failing address in err_addr_o, '
        'and transitions to DMA_IDLE, aborting the frame. The ping-pong buffer may contain '
        'partial row data; software must assert BUF_FLUSH before starting the next frame.'
    )

    add_note(doc,
        '4 KB boundary constraint: the DMA engine does not split AXI bursts at 4 KB '
        'address boundaries. Software must align the frame buffer so that no row burst '
        'crosses a 4 KB page boundary. For QVGA (480 bytes/row), a 512-byte-aligned '
        'row stride or a 4 KB-aligned frame buffer base address is sufficient.'
    )

    add_spacer(doc, 1)


def build_section_13(doc):
    add_h1(doc, 13, 'Register Reference')

    add_body(doc,
        'This section provides the complete register reference for the LCD Controller IP. '
        'All 23 registers are accessible through the APB3 slave interface. '
        'Register addresses are byte offsets from the APB base address. '
        'All registers are 32-bit wide; unimplemented bits read as 0 and ignore writes.'
    )

    # Access type legend
    add_note(doc,
        'Access types — RW: read/write. RO: read-only. W1C: write-1-to-clear (sticky IRQ bits). '
        'SC: self-clearing (write 1 to assert; hardware clears after 1 sys_clk cycle). '
        'WO: write-only (reads return 0 / PSLVERR). '
        'PREADY: write = 1 cycle. Read = 2 cycles (registered output).'
    )

    # ----------------------------------------------------------------
    # 13.1  Address Map
    # ----------------------------------------------------------------
    add_h2(doc, '13.1', 'Register Address Map')

    add_table(doc,
        headers=['#', 'Offset', 'Register', 'Access', 'Reset', 'Description'],
        rows=[
            ('1',  '0x00', 'LCD_CTRL',            'Mixed',   '0x00000000', 'Main control register'),
            ('2',  '0x04', 'LCD_STATUS',           'W1C / RO','0x00000000', 'Interrupt status and live status'),
            ('3',  '0x08', 'LCD_IRQ_EN',           'RW',      '0x00000000', 'Interrupt enable mask'),
            ('4',  '0x0C', 'LCD_FB0_ADDR',         'RW',      '0x00000000', 'Frame buffer 0 base address'),
            ('5',  '0x10', 'LCD_FB1_ADDR',         'RW',      '0x00000000', 'Frame buffer 1 base address'),
            ('6',  '0x14', 'LCD_STRIDE',           'RW',      '0x00000000', 'Row stride in bytes'),
            ('7',  '0x1C', 'LCD_PU_Y',             'RW',      '0x00000000', 'Partial update Y-region (start / end row)'),
            ('8',  '0x20', 'LCD_SPI_CFG',          'RW / SC', '0x00044908', 'SPI timing and configuration'),
            ('9',  '0x24', 'LCD_TE_CFG',           'RW',      '0x00003C0F', 'TE synchronizer configuration'),
            ('10', '0x28', 'LCD_RESX_CFG0',        'RW',      '0x00001388', 'RESX pulse width'),
            ('11', '0x2C', 'LCD_RESX_CFG1',        'RW / SC', '0x00000064', 'RESX delay and trigger'),
            ('12', '0x30', 'LCD_CMD_FIFO',         'WO',      '—',          'Command FIFO write port (2 writes per command)'),
            ('13', '0x34', 'LCD_CMD_STATUS',       'RO',      '0x00000180', 'Command FIFO status'),
            ('14', '0x38', 'LCD_ERR_ADDR',         'RO',      '0x00000000', 'AXI error address latch'),
            ('15', '0x3C', 'LCD_VERSION',          'RO',      '0xAC1D0100', 'IP identifier and version'),
            ('16', '0x40', 'LCD_INFO',             'RO',      '0x001400F0', 'Display geometry (max columns / rows)'),
            ('17', '0x44', 'LCD_FRAME_CTRL',       'Mixed',   '0x00000000', 'Frame trigger and frame counter'),
            ('18', '0x48', 'LCD_LINEBUF_STATUS',   'RO',      '0x0000000C', 'Ping-pong line buffer state'),
            ('19', '0x4C', 'LCD_SLAVE_BUFA_ADDR',  'RO',      '0x00000000', 'AXI slave Bank A base address'),
            ('20', '0x50', 'LCD_SLAVE_BUFB_ADDR',  'RO',      '0x00000000', 'AXI slave Bank B base address'),
            ('21', '0x54', 'LCD_SLAVE_INFO',       'RO',      '0x00000400', 'AXI slave aperture size'),
            ('22', '0x58', 'LCD_TE_TIMEOUT',       'RW',      '0x00000000', 'TE timeout threshold'),
            ('23', '0x5C', 'LCD_RAW_STATUS',       'RO',      '0x00000000', 'Live unlatched status (debug)'),
        ],
        col_widths=[Cm(0.7), Cm(1.4), Cm(3.8), Cm(2.0), Cm(2.5), Cm(6.1)],
        caption='Table 13-1. Register address map'
    )

    doc.add_page_break()

    # ----------------------------------------------------------------
    # 13.2  LCD_CTRL
    # ----------------------------------------------------------------
    add_h2(doc, '13.2', 'LCD_CTRL — Main Control Register (0x00)')
    _reg_table(doc, 'LCD_CTRL', '0x00', '0x00000000', 'Mixed',
        'Main control register. Programs DMA enable, TE synchronization, pixel source, '
        'buffer management mode, and initiates soft reset.',
        [
            ('[31:14]', 'Reserved',      'RO',  '0x0', 'Reserved. Reads as 0. Writes ignored.'),
            ('[13]',    'BUF_FLUSH',     'SC',  '0',   'Write 1 to flush ping-pong buffer pointers and state to EMPTY. HW self-clears after 1 sys_clk cycle.'),
            ('[12]',    'SW_BUF_WR_SEL', 'RW',  '0',   'SW buffer select (valid when AUTO_BUF_SEL=0). 0=Write to Bank A. 1=Write to Bank B.'),
            ('[11]',    'AUTO_BUF_SEL',  'RW',  '0',   '0=SW controls buffer swap (SW_BUF_WR_SEL). 1=HW automatic ping-pong swap.'),
            ('[10]',    'DMA_SRC',       'RW',  '0',   '0=Internal DMA engine fills line buffers. 1=AXI slave pixel-push fills line buffers.'),
            ('[9]',     'FORCE_CMD',     'SC',  '0',   'Write 1 to assert FORCE_CMD. Gives CMD FIFO immediate priority over active pixel stream. HW self-clears.'),
            ('[8]',     'SOFT_RST',      'SC',  '0',   'Write 1 to reset all sys_clk-domain state. Does not abort an in-progress RESX sequence. HW self-clears.'),
            ('[7]',     'FB_SEL',        'RW',  '0',   'Frame buffer select. 0=LCD_FB0_ADDR. 1=LCD_FB1_ADDR.'),
            ('[6]',     'BYTE_SWAP',     'RW',  '0',   'Pixel byte order. 0=LSByte-first (GC9306X native, RGB565 default). 1=MSByte-first.'),
            ('[5]',     'PARTIAL_EN',    'RW',  '0',   '0=Full frame (all rows). 1=Partial Y-region update — DMA fetches only rows defined by LCD_PU_Y.'),
            ('[4:3]',   'Reserved',      'RO',  '0x0', 'Reserved.'),
            ('[2]',     'TE_EN',         'RW',  '0',   '0=SW-triggered frames (FRAME_READY pulse). 1=TE-synchronized frames from GC9306X te_pin_i.'),
            ('[1]',     'DMA_EN',        'RW',  '0',   '0=DMA engine disabled. 1=DMA engine enabled; will accept frame_trigger.'),
            ('[0]',     'Reserved',      'RO',  '0',   'Reserved.'),
        ], table_num=2)

    # ----------------------------------------------------------------
    # 13.3  LCD_STATUS
    # ----------------------------------------------------------------
    add_h2(doc, '13.3', 'LCD_STATUS — Interrupt Status Register (0x04)')
    add_body(doc,
        'W1C bits [15:0] are sticky: set by hardware, cleared by writing 1. '
        'Set wins over clear in the same cycle — no IRQ is silently lost. '
        'SOFT_RST does NOT clear sticky bits. Only sys_rst_n clears all bits. '
        'Bits [20:16] are live read-only status — not sticky, not W1C.'
    )
    _reg_table(doc, 'LCD_STATUS', '0x04', '0x00000000', 'W1C / RO',
        'Interrupt status and live block status. W1C bits [15:0] are sticky IRQ sources. '
        'RO bits [20:16] are live pass-through signals.',
        [
            ('[31:21]', 'Reserved',        'RO',  '0x0', 'Reserved.'),
            ('[20]',    'RESX_ACTIVE',     'RO',  '0',   'Live: 1 while RESX pulse+delay sequence is in progress.'),
            ('[19]',    'Reserved',        'RO',  '0',   'Reserved.'),
            ('[18]',    'FRAME_ACTIVE',    'RO',  '0',   'Live: 1 while a frame transfer is in progress.'),
            ('[17]',    'DMA_BUSY',        'RO',  '0',   'Live: 1 while DMA engine is in any non-IDLE state.'),
            ('[16]',    'SPI_BUSY',        'RO',  '0',   'Live: 1 while SPI engine is actively clocking (2-FF synchronized from spi_clk domain).'),
            ('[15]',    'RESX_CFG_WARN',  'W1C', '0',   'Config warning: RESX_WIDTH=0 when RESX_ASSERT triggered. RESX pulse will be 1 cycle (2.5 ns) — GC9306X minimum not met.'),
            ('[14]',    'WR_TIMEOUT',     'W1C', '0',   'AXI slave write timeout: no write beat received for 1024 sys_clk cycles while buffer is FILLING. TBD: not yet implemented in RTL.'),
            ('[13]',    'TE_CFG_ERR',     'W1C', '0',   'Config error: TE_FPS_NUM=0 or TE_FPS_DEN=0 detected on TE_EN rising edge.'),
            ('[12]',    'MODE_SWITCH_ERR','W1C', '0',   'LCD_SPI_CFG register was written while SPI_BUSY=1. Timing fields may be corrupt mid-transaction.'),
            ('[11]',    'FIFO_UNDERRUN',  'W1C', '0',   'TX FIFO underrun: SPI engine demanded a byte but the async FIFO was empty mid-row. Frame corrupted.'),
            ('[10]',    'STRIDE_ERR',     'W1C', '0',   'DMA stride error: LCD_STRIDE is not a multiple of 4, or is zero. DMA aborted.'),
            ('[9]',     'ADDR_OOB',       'W1C', '0',   'DMA address out-of-bounds: computed AXI address is outside the validated memory region.'),
            ('[8]',     'AXI_ERR',        'W1C', '0',   'AXI read error: RRESP ≠ OKAY on any beat. Frame aborted. Failing address latched in LCD_ERR_ADDR.'),
            ('[7]',     'PIXEL_ABORT',    'W1C', '0',   'Pixel burst aborted by FORCE_CMD. SW must write BUF_FLUSH=1 and restart frame.'),
            ('[6]',     'TE_TIMEOUT',     'W1C', '0',   'TE timeout: no TE edge received within TE_TIMEOUT_THRESH sys_clk cycles. Synthetic TE injected.'),
            ('[5]',     'FRAME_LATE',     'W1C', '0',   'New TE edge arrived before current frame transfer completed. Display may show partial update.'),
            ('[4]',     'CMD_HALF_EMPTY', 'W1C', '0',   'CMD FIFO occupancy fell to ≤ 32 entries. SW should refill during burst transfer.'),
            ('[3]',     'BUF_EMPTY',      'W1C', '0',   'Ping-pong buffer DRAINING→EMPTY transition. Used in SW-swap mode to know when to change SW_BUF_WR_SEL.'),
            ('[2]',     'RESX_DONE',      'W1C', '0',   'RESX sequence complete (pulse + delay). SW may now begin GC9306X SLPOUT initialization.'),
            ('[1]',     'Reserved',       'RO',  '0',   'Reserved.'),
            ('[0]',     'FRAME_DONE',     'W1C', '0',   'Full frame sent to display. All pipeline stages drained (DMA, line buffer, async FIFO, SPI shift register).'),
        ], table_num=3)

    doc.add_page_break()

    # ----------------------------------------------------------------
    # 13.4  LCD_IRQ_EN
    # ----------------------------------------------------------------
    add_h2(doc, '13.4', 'LCD_IRQ_EN — Interrupt Enable Register (0x08)')
    add_body(doc,
        'One enable bit per W1C source in LCD_STATUS[15:0]. Bit positions mirror LCD_STATUS exactly. '
        'All interrupts are masked at reset (0x00000000). SW enables interrupts selectively during initialization. '
        'lcd_irq_o = OR of (LCD_STATUS[15:0] AND LCD_IRQ_EN[15:0]), registered.'
    )
    _reg_table(doc, 'LCD_IRQ_EN', '0x08', '0x00000000', 'RW',
        'Interrupt enable mask. Mirrors LCD_STATUS[15:0] bit positions. '
        '1 = interrupt enabled. 0 = masked (sticky bit still sets in LCD_STATUS).',
        [
            ('[31:16]', 'Reserved',              'RO', '0x0',  'Reserved.'),
            ('[15]',    'RESX_CFG_WARN_EN',      'RW', '0',    'Enable RESX_CFG_WARN interrupt.'),
            ('[14]',    'WR_TIMEOUT_EN',          'RW', '0',    'Enable WR_TIMEOUT interrupt.'),
            ('[13]',    'TE_CFG_ERR_EN',          'RW', '0',    'Enable TE_CFG_ERR interrupt.'),
            ('[12]',    'MODE_SWITCH_ERR_EN',     'RW', '0',    'Enable MODE_SWITCH_ERR interrupt.'),
            ('[11]',    'FIFO_UNDERRUN_EN',       'RW', '0',    'Enable FIFO_UNDERRUN interrupt.'),
            ('[10]',    'STRIDE_ERR_EN',          'RW', '0',    'Enable STRIDE_ERR interrupt.'),
            ('[9]',     'ADDR_OOB_EN',            'RW', '0',    'Enable ADDR_OOB interrupt.'),
            ('[8]',     'AXI_ERR_EN',             'RW', '0',    'Enable AXI_ERR interrupt.'),
            ('[7]',     'PIXEL_ABORT_EN',         'RW', '0',    'Enable PIXEL_ABORT interrupt.'),
            ('[6]',     'TE_TIMEOUT_EN',          'RW', '0',    'Enable TE_TIMEOUT interrupt.'),
            ('[5]',     'FRAME_LATE_EN',          'RW', '0',    'Enable FRAME_LATE interrupt.'),
            ('[4]',     'CMD_HALF_EMPTY_EN',      'RW', '0',    'Enable CMD_HALF_EMPTY interrupt.'),
            ('[3]',     'BUF_EMPTY_EN',           'RW', '0',    'Enable BUF_EMPTY interrupt.'),
            ('[2]',     'RESX_DONE_EN',           'RW', '0',    'Enable RESX_DONE interrupt.'),
            ('[1]',     'Reserved',               'RO', '0',    'Reserved.'),
            ('[0]',     'FRAME_DONE_EN',          'RW', '0',    'Enable FRAME_DONE interrupt.'),
        ], table_num=4)

    # ----------------------------------------------------------------
    # 13.5  LCD_FB0_ADDR
    # ----------------------------------------------------------------
    add_h2(doc, '13.5', 'LCD_FB0_ADDR — Frame Buffer 0 Base Address (0x0C)')
    _reg_table(doc, 'LCD_FB0_ADDR', '0x0C', '0x00000000', 'RW',
        'Base address of frame buffer 0 in system memory. Used by DMA engine when FB_SEL=0. '
        'Must be 4-byte aligned. Program before enabling DMA.',
        [
            ('[31:0]', 'FB0_ADDR', 'RW', '0x00000000',
             'Frame buffer 0 base address. Must be 32-bit (4-byte) aligned. '
             'For QVGA RGB565: total frame size = 240 × 320 × 2 = 153,600 bytes.'),
        ], table_num=5)

    # ----------------------------------------------------------------
    # 13.6  LCD_FB1_ADDR
    # ----------------------------------------------------------------
    add_h2(doc, '13.6', 'LCD_FB1_ADDR — Frame Buffer 1 Base Address (0x10)')
    _reg_table(doc, 'LCD_FB1_ADDR', '0x10', '0x00000000', 'RW',
        'Base address of frame buffer 1 in system memory. Used by DMA engine when FB_SEL=1. '
        'Enables ping-pong double-buffering at the system memory level.',
        [
            ('[31:0]', 'FB1_ADDR', 'RW', '0x00000000',
             'Frame buffer 1 base address. Must be 32-bit (4-byte) aligned.'),
        ], table_num=6)

    # ----------------------------------------------------------------
    # 13.7  LCD_STRIDE
    # ----------------------------------------------------------------
    add_h2(doc, '13.7', 'LCD_STRIDE — Row Stride (0x14)')
    _reg_table(doc, 'LCD_STRIDE', '0x14', '0x00000000', 'RW',
        'Row stride: number of bytes from the start of one row to the start of the next in the frame buffer. '
        'Must be programmed before enabling DMA. Reset value is 0 — DMA will not start correctly without programming this register.',
        [
            ('[31:16]', 'Reserved', 'RO',  '0x0',    'Reserved.'),
            ('[15:0]',  'STRIDE',   'RW',  '0x0000',
             'Row stride in bytes. Must be a non-zero multiple of 4 (one AXI word). '
             'For QVGA RGB565 packed: 240 × 2 = 480 (0x01E0). '
             'For padded rows: set to actual memory stride including padding.'),
        ], table_num=7)

    add_note(doc,
        'LCD_STRIDE reset value is 0x0000. Software must program this register before '
        'enabling DMA. A stride of 0 or a value not divisible by 4 will cause a '
        'STRIDE_ERR interrupt and abort the DMA transfer.'
    )

    # ----------------------------------------------------------------
    # 13.8  LCD_PU_Y
    # ----------------------------------------------------------------
    add_h2(doc, '13.8', 'LCD_PU_Y — Partial Update Y-Region (0x1C)')
    add_body(doc,
        'Defines the Y-axis row range for partial frame updates when PARTIAL_EN=1. '
        'Partial update is Y-axis only — the DMA fetches full rows (all columns) '
        'within the specified row range. There is no X-axis partial update register.'
    )
    _reg_table(doc, 'LCD_PU_Y', '0x1C', '0x00000000', 'RW',
        'Partial update Y-region. Active only when PARTIAL_EN=1 in LCD_CTRL.',
        [
            ('[31:28]', 'Reserved',   'RO',  '0x0',   'Reserved.'),
            ('[27:16]', 'PU_Y_END',   'RW',  '0x000',
             'Last row of the partial update region (0-based index). '
             'For full frame QVGA: 319 (0x13F). Must be ≥ PU_Y_START.'),
            ('[15:12]', 'Reserved',   'RO',  '0x0',   'Reserved.'),
            ('[11:0]',  'PU_Y_START', 'RW',  '0x000',
             'First row of the partial update region (0-based index). '
             'Row 0 is the top row of the display.'),
        ], table_num=8)

    doc.add_page_break()

    # ----------------------------------------------------------------
    # 13.9  LCD_SPI_CFG
    # ----------------------------------------------------------------
    add_h2(doc, '13.9', 'LCD_SPI_CFG — SPI Configuration Register (0x20)')
    add_body(doc,
        'Configures SPI timing parameters and operating mode. All timing fields are in units of '
        'SCK clock cycles (1 SCK cycle = 25 ns at spi_clk = 40 MHz). '
        'Do not write this register while SPI_BUSY=1 — doing so sets MODE_SWITCH_ERR.'
    )
    _reg_table(doc, 'LCD_SPI_CFG', '0x20', '0x00044908', 'RW / SC',
        'SPI timing and mode configuration. Timing fields are in SCK cycles. '
        'Reset values satisfy GC9306X AC timing requirements at 40 MHz SCK.',
        [
            ('[31:25]', 'Reserved',      'RO',  '0x0',   'Reserved.'),
            ('[24]',    'FIFO_FLUSH',    'SC',  '0',
             'Write 1 to flush the TX async FIFO. Clears all bytes in flight between sys_clk and spi_clk domains. '
             'Use for error recovery without full SOFT_RST. HW self-clears.'),
            ('[23]',    'Reserved',      'RO',  '0',     'Reserved.'),
            ('[22]',    'TIMING_BYPASS', 'RW',  '0',
             '0=Normal operation. 1=Bypass all timing counters (CS_SETUP, CS_HOLD, CS_IDLE, DCX_SETUP, DCX_HOLD). '
             'For SPI bring-up and logic analyser probing only. Not for production use.'),
            ('[21:18]', 'DCX_HOLD',     'RW',  '0x1(1)',
             'D/CX hold time: number of SCK cycles D/CX is held stable after the last SCK falling edge of a byte. '
             'GC9306X tah ≥ 10 ns. Default: 1 × 25 ns = 25 ns ✓'),
            ('[17:14]', 'DCX_SETUP',    'RW',  '0x1(1)',
             'D/CX setup time: number of SCK cycles D/CX is stable before the first SCK rising edge of a byte. '
             'GC9306X tas ≥ 10 ns. Default: 1 × 25 ns = 25 ns ✓'),
            ('[13:10]', 'CS_IDLE',      'RW',  '0x2(2)',
             'CS# idle time: minimum SCK cycles CS# is deasserted (HIGH) between consecutive SPI transactions.'),
            ('[9:6]',   'CS_HOLD',      'RW',  '0x4(4)',
             'CS# hold time: SCK cycles CS# is held LOW after the last SCK falling edge of the final byte. '
             'GC9306X tcsh ≥ 40 ns. Default: 4 × 25 ns = 100 ns ✓'),
            ('[5:2]',   'CS_SETUP',     'RW',  '0x2(2)',
             'CS# setup time: SCK cycles CS# is asserted LOW before the first SCK rising edge. '
             'GC9306X tcss ≥ 20 ns. Default: 2 × 25 ns = 50 ns ✓'),
            ('[1]',     'WIRE_SEL',     'RW',  '0',
             '0=4-wire SPI (SCK + MOSI + CS# + D/CX). '
             '1=3-wire 9-bit SPI (SCK + MOSI + CS#; D/C bit is the 9th bit of each byte).'),
            ('[0]',     'CPOL',         'RW',  '0',
             'SPI clock polarity. 0=SCK idle LOW (Mode 0, default). 1=SCK idle HIGH (Mode 2). '
             'GC9306X supports Mode 0 and Mode 3.'),
        ], table_num=9)

    # ----------------------------------------------------------------
    # 13.10  LCD_TE_CFG
    # ----------------------------------------------------------------
    add_h2(doc, '13.10', 'LCD_TE_CFG — TE Synchronizer Configuration (0x24)')
    _reg_table(doc, 'LCD_TE_CFG', '0x24', '0x00003C0F', 'RW',
        'Configures the Tearing Effect (TE) synchronizer and Bresenham FPS divider. '
        'Active only when TE_EN=1 in LCD_CTRL.',
        [
            ('[31:25]', 'Reserved',    'RO',  '0x0',      'Reserved.'),
            ('[24]',    'TE_POL',      'RW',  '0',
             'TE edge polarity. 0=Rising edge triggers frame (GC9306X TE Mode 1 default). '
             '1=Falling edge triggers frame. Change only when TE_EN=0.'),
            ('[23:16]', 'Reserved',    'RO',  '0x00',     'Reserved.'),
            ('[15:8]',  'TE_FPS_DEN', 'RW',  '0x3C (60)',
             'Bresenham denominator — display TE signal rate in Hz. '
             'Typically set to the display\'s native refresh rate (e.g. 60).'),
            ('[7:0]',   'TE_FPS_NUM', 'RW',  '0x0F (15)',
             'Bresenham numerator — target frame trigger rate in Hz. '
             'Must be ≤ TE_FPS_DEN. Set equal to TE_FPS_DEN to pass every TE edge. '
             'Example: 24 FPS from 60 Hz TE → NUM=24, DEN=60.'),
        ], table_num=10)

    add_note(doc,
        'If TE_FPS_NUM=0 or TE_FPS_DEN=0 is written when TE_EN transitions 0→1, '
        'a TE_CFG_ERR interrupt fires and the hardware applies safe defaults '
        '(NUM=0 treated as pass-every-TE; DEN=0 treated as 1).'
    )

    # ----------------------------------------------------------------
    # 13.11  LCD_RESX_CFG0
    # ----------------------------------------------------------------
    add_h2(doc, '13.11', 'LCD_RESX_CFG0 — RESX Pulse Width (0x28)')
    _reg_table(doc, 'LCD_RESX_CFG0', '0x28', '0x00001388', 'RW',
        'Programs the hardware RESX LOW pulse width. Units: sys_clk cycles (1 cycle = 2.5 ns at 400 MHz).',
        [
            ('[31:16]', 'Reserved',    'RO',  '0x0',
             'Reserved.'),
            ('[15:0]',  'RESX_WIDTH',  'RW',  '0x1388 (5000)',
             'RESX LOW pulse width in sys_clk cycles. '
             'Reset default: 5000 cycles = 12.5 µs at 400 MHz — satisfies GC9306X minimum of 10 µs. '
             'If RESX_WIDTH=0 is written and RESX_ASSERT is triggered, hardware clamps to 1 cycle '
             'and fires RESX_CFG_WARN interrupt.'),
        ], table_num=11)

    # ----------------------------------------------------------------
    # 13.12  LCD_RESX_CFG1
    # ----------------------------------------------------------------
    add_h2(doc, '13.12', 'LCD_RESX_CFG1 — RESX Delay and Trigger (0x2C)')
    _reg_table(doc, 'LCD_RESX_CFG1', '0x2C', '0x00000064', 'RW / SC',
        'Programs post-reset stabilization delay and triggers the RESX sequence.',
        [
            ('[31:17]', 'Reserved',     'RO',  '0x0',
             'Reserved.'),
            ('[16]',    'RESX_ASSERT',  'SC',  '0',
             'Write 1 to start the RESX sequence (PULSE then DELAY). '
             'Ignored if RESX_ACTIVE=1. HW self-clears after 1 sys_clk cycle. '
             'After sequence completes, RESX_DONE IRQ fires.'),
            ('[15:0]',  'RESX_DELAY',   'RW',  '0x0064 (100)',
             'Post-reset stabilization delay in sys_clk cycles after RESX goes HIGH. '
             '0=Skip DELAY state (PULSE→IDLE directly, resx_done_irq fires immediately). '
             'Default: 100 cycles = 250 ns. The GC9306X 120 ms SLPOUT wait is handled by SW after the RESX_DONE IRQ.'),
        ], table_num=12)

    doc.add_page_break()

    # ----------------------------------------------------------------
    # 13.13  LCD_CMD_FIFO
    # ----------------------------------------------------------------
    add_h2(doc, '13.13', 'LCD_CMD_FIFO — Command FIFO Write Port (0x30)')
    add_body(doc,
        'Write-only APB port. Two consecutive 32-bit APB writes constitute one command entry. '
        'Word 0 must be written first, then Word 1. The entry is pushed into the 64-deep async FIFO '
        'after Word 1 is received.'
    )
    _reg_table(doc, 'LCD_CMD_FIFO', '0x30', '—', 'WO',
        'Command FIFO write port. Two 32-bit APB writes per command. '
        'If FIFO is full, PREADY is held LOW until space is available.',
        [
            ('[31:19]', 'Reserved (Word 0)',  'WO', '—',
             'Reserved. Write 0.'),
            ('[18:16]', 'PAYLOAD_LEN (W0)',   'WO', '—',
             'Number of payload data bytes to follow CMD_BYTE (0–4). '
             'Values > 4 are saturated to 4. Needed for CASET/PASET (4 payload bytes).'),
            ('[15:8]',  'Reserved (Word 0)',  'WO', '—',
             'Reserved. Write 0.'),
            ('[7:0]',   'CMD_BYTE (Word 0)',  'WO', '—',
             'GC9306X command byte. Transmitted with D/CX=0 (command phase). '
             'Examples: 0x2A=CASET, 0x2B=PASET, 0x2C=RAMWR.'),
            ('[31:24]', 'Byte4 (Word 1)',     'WO', '—',
             'Payload byte 4 (transmitted last if PAYLOAD_LEN=4).'),
            ('[23:16]', 'Byte3 (Word 1)',     'WO', '—',
             'Payload byte 3.'),
            ('[15:8]',  'Byte2 (Word 1)',     'WO', '—',
             'Payload byte 2.'),
            ('[7:0]',   'Byte1 (Word 1)',     'WO', '—',
             'Payload byte 1 (transmitted first after CMD_BYTE if PAYLOAD_LEN≥1). '
             'Transmitted with D/CX=1 (data phase).'),
        ], table_num=13)

    add_note(doc,
        'Reads to LCD_CMD_FIFO (0x30) return PSLVERR. '
        'The FIFO holds 64 entries (64-bit each). '
        'Monitor CMD_FIFO_FULL in LCD_CMD_STATUS before writing. '
        'CMD_HALF_EMPTY IRQ fires when occupancy drops to ≤ 32 to allow SW burst refill.'
    )

    # ----------------------------------------------------------------
    # 13.14  LCD_CMD_STATUS
    # ----------------------------------------------------------------
    add_h2(doc, '13.14', 'LCD_CMD_STATUS — Command FIFO Status (0x34)')
    _reg_table(doc, 'LCD_CMD_STATUS', '0x34', '0x00000180', 'RO',
        'Read-only command FIFO status. Reset value 0x180 reflects an empty FIFO at power-on '
        '(CMD_FIFO_EMPTY=1, CMD_FIFO_HALF_EMPTY=1).',
        [
            ('[31:9]', 'Reserved',            'RO', '0x0',   'Reserved.'),
            ('[8]',    'CMD_FIFO_HALF_EMPTY', 'RO', '1',
             '1 when FIFO occupancy ≤ 32 entries. Triggers CMD_HALF_EMPTY IRQ if enabled.'),
            ('[7]',    'CMD_FIFO_EMPTY',      'RO', '1',
             '1 when FIFO contains no entries. Priority MUX routes to pixel path when empty.'),
            ('[6]',    'CMD_FIFO_FULL',       'RO', '0',
             '1 when FIFO contains 64 entries. APB write to LCD_CMD_FIFO will stall (PREADY=0).'),
            ('[5:0]',  'CMD_FIFO_LEVEL',      'RO', '0',
             'Current FIFO occupancy: 0–63 entries. Sampled in sys_clk domain.'),
        ], table_num=14)

    # ----------------------------------------------------------------
    # 13.15  LCD_ERR_ADDR
    # ----------------------------------------------------------------
    add_h2(doc, '13.15', 'LCD_ERR_ADDR — AXI Error Address (0x38)')
    _reg_table(doc, 'LCD_ERR_ADDR', '0x38', '0x00000000', 'RO',
        'Latches the AXI master read address at the time an AXI_ERR interrupt is generated. '
        'Useful for diagnosing frame buffer address misconfigurations.',
        [
            ('[31:0]', 'ERR_ADDR', 'RO', '0x00000000',
             'AXI AR address that triggered RRESP ≠ OKAY. '
             'Latched in the top-level on the AXI_ERR IRQ pulse. '
             'Holds the previous error address until overwritten by a new AXI error.'),
        ], table_num=15)

    doc.add_page_break()

    # ----------------------------------------------------------------
    # 13.16  LCD_VERSION
    # ----------------------------------------------------------------
    add_h2(doc, '13.16', 'LCD_VERSION — IP Version Register (0x3C)')
    _reg_table(doc, 'LCD_VERSION', '0x3C', '0xAC1D0100', 'RO',
        'Read-only IP identifier and version. Use to confirm correct IP instantiation during bring-up.',
        [
            ('[31:16]', 'IP_ID',         'RO', '0xAC1D (44061)',
             'IP identifier. Fixed value 0xAC1D identifies this LCD Controller IP.'),
            ('[15:8]',  'IP_VER_MAJOR',  'RO', '0x01 (1)',
             'Major version number. Incremented on architecturally incompatible changes.'),
            ('[7:0]',   'IP_VER_MINOR',  'RO', '0x00 (0)',
             'Minor version number. Incremented on backward-compatible additions.'),
        ], table_num=16)

    # ----------------------------------------------------------------
    # 13.17  LCD_INFO
    # ----------------------------------------------------------------
    add_h2(doc, '13.17', 'LCD_INFO — Display Geometry (0x40)')
    _reg_table(doc, 'LCD_INFO', '0x40', '0x001400F0', 'RO',
        'Read-only display geometry. Encodes the maximum supported display dimensions '
        'as set at synthesis time (LINE_WORDS parameter).',
        [
            ('[31:24]', 'Reserved', 'RO', '0x00',        'Reserved.'),
            ('[23:12]', 'MAX_ROW',  'RO', '0x140 (320)', 'Maximum row count. QVGA default: 320 rows.'),
            ('[11:0]',  'MAX_COL',  'RO', '0x0F0 (240)', 'Maximum column count. QVGA default: 240 columns.'),
        ], table_num=17)

    # ----------------------------------------------------------------
    # 13.18  LCD_FRAME_CTRL
    # ----------------------------------------------------------------
    add_h2(doc, '13.18', 'LCD_FRAME_CTRL — Frame Control (0x44)')
    _reg_table(doc, 'LCD_FRAME_CTRL', '0x44', '0x00000000', 'Mixed',
        'Frame trigger (SC) and frame completion counter (RO). '
        'FRAME_READY is used for SW-triggered frames when TE_EN=0.',
        [
            ('[31:16]', 'Reserved',    'RO',  '0x0',    'Reserved.'),
            ('[15:8]',  'FRAME_COUNT', 'RO',  '0x00',
             'Rolling count of frames completed (FRAME_DONE IRQ pulse). '
             'Increments on each FRAME_DONE. Wraps from 255 to 0. '
             'Useful for software to confirm frame delivery without using the IRQ.'),
            ('[7:1]',   'Reserved',    'RO',  '0x0',    'Reserved.'),
            ('[0]',     'FRAME_READY', 'SC',  '0',
             'Write 1 to trigger one frame transfer when TE_EN=0 (SW-controlled frame rate). '
             'Ignored while a frame is already in progress. HW self-clears after 1 sys_clk cycle.'),
        ], table_num=18)

    # ----------------------------------------------------------------
    # 13.19  LCD_LINEBUF_STATUS
    # ----------------------------------------------------------------
    add_h2(doc, '13.19', 'LCD_LINEBUF_STATUS — Line Buffer Status (0x48)')
    _reg_table(doc, 'LCD_LINEBUF_STATUS', '0x48', '0x0000000C', 'RO',
        'Real-time ping-pong line buffer state. Reset value 0x0C = both banks EMPTY at power-on. '
        'Useful during debug to observe buffer utilization.',
        [
            ('[31:6]', 'Reserved',       'RO', '0x0', 'Reserved.'),
            ('[5]',    'ACTIVE_RD_BUF',  'RO', '0',   'Current read buffer selection. 0=Bank A. 1=Bank B.'),
            ('[4]',    'ACTIVE_WR_BUF',  'RO', '0',   'Current write buffer selection. 0=Bank A. 1=Bank B.'),
            ('[3]',    'BUF_B_EMPTY',    'RO', '1',   '1 when Bank B is in EMPTY state (ready to be written).'),
            ('[2]',    'BUF_A_EMPTY',    'RO', '1',   '1 when Bank A is in EMPTY state (ready to be written).'),
            ('[1]',    'BUF_B_FULL',     'RO', '0',   '1 when Bank B is in FULL state (ready to be read by SPI engine).'),
            ('[0]',    'BUF_A_FULL',     'RO', '0',   '1 when Bank A is in FULL state (ready to be read by SPI engine).'),
        ], table_num=19)

    doc.add_page_break()

    # ----------------------------------------------------------------
    # 13.20  LCD_SLAVE_BUFA_ADDR
    # ----------------------------------------------------------------
    add_h2(doc, '13.20', 'LCD_SLAVE_BUFA_ADDR — AXI Slave Bank A Address (0x4C)')
    _reg_table(doc, 'LCD_SLAVE_BUFA_ADDR', '0x4C', '0x00000000', 'RO',
        'Start address of line buffer Bank A within the AXI slave address aperture. '
        'Read by software or a DMA controller to determine where to write pixel data when DMA_SRC=1.',
        [
            ('[31:0]', 'BUFA_ADDR', 'RO', '0x00000000',
             'AXI slave aperture offset of line buffer Bank A. '
             'External AXI master writes pixel data to this address when Bank A is the active write buffer.'),
        ], table_num=20)

    # ----------------------------------------------------------------
    # 13.21  LCD_SLAVE_BUFB_ADDR
    # ----------------------------------------------------------------
    add_h2(doc, '13.21', 'LCD_SLAVE_BUFB_ADDR — AXI Slave Bank B Address (0x50)')
    _reg_table(doc, 'LCD_SLAVE_BUFB_ADDR', '0x50', '0x00000000', 'RO',
        'Start address of line buffer Bank B within the AXI slave address aperture.',
        [
            ('[31:0]', 'BUFB_ADDR', 'RO', '0x00000000',
             'AXI slave aperture offset of line buffer Bank B. '
             'External AXI master writes pixel data to this address when Bank B is the active write buffer.'),
        ], table_num=21)

    # ----------------------------------------------------------------
    # 13.22  LCD_SLAVE_INFO
    # ----------------------------------------------------------------
    add_h2(doc, '13.22', 'LCD_SLAVE_INFO — AXI Slave Aperture Size (0x54)')
    _reg_table(doc, 'LCD_SLAVE_INFO', '0x54', '0x00000400', 'RO',
        'Total AXI slave address aperture size. An external AXI master performing pixel push '
        'must not address beyond this range.',
        [
            ('[31:0]', 'APERTURE_SIZE', 'RO', '0x00000400 (1024)',
             'Total AXI slave write aperture in bytes. '
             'QVGA default: 2 banks × 120 words × 4 bytes = 960 bytes, rounded to 1024. '
             'External master must confine writes within [0, APERTURE_SIZE).'),
        ], table_num=22)

    # ----------------------------------------------------------------
    # 13.23  LCD_TE_TIMEOUT
    # ----------------------------------------------------------------
    add_h2(doc, '13.23', 'LCD_TE_TIMEOUT — TE Timeout Threshold (0x58)')
    _reg_table(doc, 'LCD_TE_TIMEOUT', '0x58', '0x00000000', 'RW',
        'Configures the TE timeout watchdog. If no TE edge is received within this many sys_clk cycles, '
        'a TE_TIMEOUT IRQ is generated and a synthetic TE edge is injected to keep the display running. '
        'Active only when TE_EN=1.',
        [
            ('[31:0]', 'TE_TIMEOUT_THRESH', 'RW', '0x00000000',
             'Timeout threshold in sys_clk cycles. '
             '0 = timeout disabled (counter runs but never fires). '
             'Typical setting for a 60 Hz display with 1.5× margin: '
             '10,000,000 cycles = 0x0098_9680 (25 ms at 400 MHz).'),
        ], table_num=23)

    # ----------------------------------------------------------------
    # 13.24  LCD_RAW_STATUS
    # ----------------------------------------------------------------
    add_h2(doc, '13.24', 'LCD_RAW_STATUS — Live Unlatched Status (0x5C)')
    add_body(doc,
        'Read-only debug register showing the live, unlatched state of all IRQ sources and '
        'status signals. Unlike LCD_STATUS, bits are not sticky and are not gated by LCD_IRQ_EN. '
        'This register is entirely combinational — its value changes cycle-by-cycle with the source signals.'
    )
    _reg_table(doc, 'LCD_RAW_STATUS', '0x5C', '0x00000000', 'RO',
        'Live combinational view of all IRQ source signals and status bits. '
        'Mirrors LCD_STATUS layout but is non-sticky and ungated.',
        [
            ('[31:21]', 'Reserved',    'RO', '0x0',
             'Reserved.'),
            ('[20:16]', 'LIVE[4:0]',   'RO', '0x0',
             'Live status signals. Same sources as LCD_STATUS[20:16]: '
             '[20]=RESX_ACTIVE, [18]=FRAME_ACTIVE, [17]=DMA_BUSY, [16]=SPI_BUSY.'),
            ('[15:0]',  'RAW[15:0]',   'RO', '0x0',
             'Live unlatched state of each IRQ source. Same bit mapping as LCD_STATUS[15:0]. '
             'Use for bring-up polling without needing to configure IRQ enable bits.'),
        ], table_num=24)

    add_note(doc,
        'LCD_RAW_STATUS is purely combinational. Do not use it as a substitute for '
        'LCD_STATUS in production ISR code — it has no sticky latching and may miss '
        'short pulses. Use LCD_STATUS for interrupt handling and LCD_RAW_STATUS for '
        'debug polling only.'
    )

    doc.add_page_break()


# ============================================================
# SECTION STUBS  (filled in subsequent steps)
# ============================================================

def build_section_stub(doc, number, title):
    """Temporary placeholder used until a section is fully implemented."""
    add_h1(doc, number, title)
    note_para = doc.add_paragraph()
    note_para.style = doc.styles['Normal']
    run = note_para.add_run(f'[Section {number} — content to be added in a subsequent step.]')
    run.font.italic    = True
    run.font.color.rgb = RGBColor(0xAA, 0xAA, 0xAA)
    doc.add_page_break()


# ============================================================
# MAIN
# ============================================================

def main():
    doc = Document()

    # 1. Global page layout
    _set_page_layout(doc)

    # 2. Styles
    _setup_styles(doc)

    # 3. Headers / footers
    _setup_headers_footers(doc)

    # 4. Cover page
    build_cover_page(doc)

    # 5. Table of Contents
    build_toc(doc)

    # 6–27. Section stubs (replaced step-by-step)
    build_section_1(doc)

    build_section_2(doc)
    build_section_3(doc)

    build_section_4(doc)

    build_section_7(doc)

    SECTIONS = [

        (5,  'Functional Modes of Operation'),
        (6,  'Pin Interface Description'),
        (8,  'CDC Architecture'),
        (9,  'Reset Architecture'),
        (10, 'Initialization Sequence'),
        (11, 'Transaction Flows'),
        (12, 'SPI Timing Specification'),
        (14, 'Pixel Format Reference'),
        (15, 'Memory Bandwidth and Performance'),
        (16, 'Design and Integration Constraints'),
        (17, 'Technology-Dependent Elements'),
        (18, 'Debug and Diagnostics'),
        (19, 'Interrupt Service Routine (ISR) Guide'),
        (20, 'Known Limitations and TBD Items'),
        (21, 'Glossary and Acronyms'),
        (22, 'Revision History'),
    ]

    for num, title in SECTIONS:
        if num == 14:
            build_section_13(doc)
        build_section_stub(doc, num, title)

    # Save
    doc.save(OUTPUT_FILE)
    print(f'Generated: {OUTPUT_FILE}')
    print('Open in Word/LibreOffice, then right-click the TOC and select "Update Field".')


if __name__ == '__main__':
    main()
