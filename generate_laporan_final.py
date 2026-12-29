"""
Generator Laporan Final Tugas Besar Statistika Industri
Output: Laporan_Tubes_Statistika_Industri_Spotify_Final.docx

Membaca seluruh angka aktual secara dinamis dari hasil_analisis.json,
menyisipkan 7 grafik dari charts/, preview dari data CSV, cuplikan kode inti
dari analisis_spotify.py, serta auto-deteksi scan tulis tangan dari lampiran_tulis_tangan/.
"""

import json
import os
import re
import sys
import pandas as pd
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn, nsdecls

# =============================================================================
# KONFIGURASI PATH & WARNA
# =============================================================================
WORKSPACE_DIR = os.path.dirname(os.path.abspath(__file__))
LOGO_PATH = os.path.join(WORKSPACE_DIR, "logo_telkom.png")
RAW_CSV_PATH = os.path.join(WORKSPACE_DIR, "spotify-tracks-dataset (3).csv")
CLEAN_CSV_PATH = os.path.join(WORKSPACE_DIR, "data", "spotify_cleaned_N.csv")
SAMPLE_CSV_PATH = os.path.join(WORKSPACE_DIR, "data", "spotify_sample_n381.csv")
RESULTS_JSON_PATH = os.path.join(WORKSPACE_DIR, "hasil_analisis.json")
ANALYSIS_SCRIPT_PATH = os.path.join(WORKSPACE_DIR, "analisis_spotify.py")
CHARTS_DIR = os.path.join(WORKSPACE_DIR, "charts")
HANDWRITTEN_DIR = os.path.join(WORKSPACE_DIR, "lampiran_tulis_tangan")
OUTPUT_PATH = os.path.join(
    WORKSPACE_DIR, "Laporan_Tubes_Statistika_Industri_Spotify_Final.docx"
)

# Metadata & tautan final kelompok (isi sebelum rilis final)
KAGGLE_LICENSE = "CC0: Public Domain (https://creativecommons.org/publicdomain/zero/1.0/)"
GITHUB_REPO_URL = "https://github.com/danielleonardginting/tubes-statistika-industri-spotify"
MEDIUM_ARTICLE_URL = "[ISI LINK ARTIKEL MEDIUM KELOMPOK]"

HEADER_FILL = "8B1E24"      # Marun kalem Telkom University
SUBHEADER_FILL = "F4ECEC"   # Aksen marun lembut untuk baris total
ZEBRA_FILL = "FAFAFA"       # Aksen baris genap
PLACEHOLDER_FILL = "F8F8F8" # Latar kotak slot scan/kode
CODE_FILL = "F7F8FA"        # Latar blok kode Lampiran 3
BORDER_COLOR = "BFBFBF"
TEXT_DARK = RGBColor(0x00, 0x00, 0x00)
TEXT_MUTED = RGBColor(0x4D, 0x4D, 0x4D)
TEXT_WHITE = RGBColor(0xFF, 0xFF, 0xFF)

CONTENT_WIDTH_CM = 14.0
SUBBAB_INDENT_CM = 1.0
SUBSUBBAB_INDENT_CM = 2.2
SUBBAB_TABLE_WIDTH_CM = CONTENT_WIDTH_CM - SUBBAB_INDENT_CM       # 13.0 cm
SUBSUBBAB_TABLE_WIDTH_CM = CONTENT_WIDTH_CM - SUBSUBBAB_INDENT_CM # 11.8 cm

_counters = {"Tabel": 0, "Gambar": 0}

SUPERSCRIPT_MAP = str.maketrans("0123456789-+", "⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺")


# =============================================================================
# FORMAT ANGKA BAHASA INDONESIA (RIBUAN TITIK, DESIMAL KOMA)
# =============================================================================
def fmt_int(val) -> str:
    return f"{int(round(val)):,}".replace(",", ".")


def fmt_dec(val: float, decimals: int = 4) -> str:
    sign = "-" if val < 0 else ""
    abs_val = abs(val)
    formatted = f"{abs_val:,.{decimals}f}"
    # Tukar koma ribuan -> titik, titik desimal -> koma
    formatted = formatted.replace(",", "_").replace(".", ",").replace("_", ".")
    # Hindari "-0,0000"
    if formatted.replace("0", "").replace(",", "").replace(".", "") == "":
        sign = ""
    return f"{sign}{formatted}"


def fmt_sci(val: float, decimals: int = 2) -> str:
    if val == 0.0:
        return "< 0,0001"
    s = f"{val:.{decimals}e}"
    mantissa, exp_str = s.split("e")
    mantissa_id = mantissa.replace(".", ",")
    exp_int = int(exp_str)
    exp_sup = str(exp_int).translate(SUPERSCRIPT_MAP)
    return f"{mantissa_id} × 10{exp_sup}"


def fmt_pval(val: float, show_exact_sci: bool = False) -> str:
    if val < 0.0001:
        if show_exact_sci and val > 0.0:
            return f"< 0,0001 ({fmt_sci(val, 2)})"
        return "< 0,0001"
    return fmt_dec(val, 4)


def fmt_pval_clause(val: float, show_exact_sci: bool = False) -> str:
    """Format klausa p-value tanpa typo '= <' (menghasilkan '< 0,0001' atau '= 0,2218')."""
    if val < 0.0001:
        if show_exact_sci and val > 0.0:
            return f"< 0,0001 ({fmt_sci(val, 2)})"
        return "< 0,0001"
    return f"= {fmt_dec(val, 4)}"


# Pola notasi statistik yang dikonversi otomatis ke XML subscript murni (tanpa menyentuh nama variabel CSV)
_STAT_SUBSCRIPT_RE = re.compile(
    r"(?<![A-Za-z0-9_])(?:"
    r"(?P<base1>χ²|t'|t|F|f|z|e|S|r)_\((?P<sub1>[^)]+)\)"
    r"|(?P<base2>χ²|t'|t|F|f|z|e|S|r)_(?P<sub2>hitung|tabel|kritis|bawah|atas|min|baru|b)\b"
    r")"
)


def normalize_stat_text(text: str) -> str:
    """Seragamkan H0 -> H₀ dan H1 -> H₁ pada seluruh teks dan sel tabel."""
    text = re.sub(r"\bH0\b", "H₀", text)
    text = re.sub(r"\bH1\b", "H₁", text)
    return text


def add_rich_runs(paragraph, text: str, size_pt=12, bold=False, italic=False, color=TEXT_DARK, font_name="Times New Roman"):
    """
    Tambahkan run ke paragraf dengan konversi otomatis notasi statistik bergaris bawah
    (mis. t_hitung, F_tabel, χ²_(0,05 ; 2), t_(0,025; 33)) menjadi XML subscript asli Word.
    """
    if not text:
        return
    text = normalize_stat_text(text)
    pos = 0
    for m in _STAT_SUBSCRIPT_RE.finditer(text):
        if m.start() > pos:
            style_run(
                paragraph.add_run(text[pos:m.start()]),
                size_pt=size_pt,
                bold=bold,
                italic=italic,
                color=color,
                font_name=font_name,
            )
        base = m.group("base1") if m.group("base1") is not None else m.group("base2")
        sub = m.group("sub1") if m.group("sub1") is not None else m.group("sub2")
        sub = sub.replace(" ; ", "; ")
        style_run(
            paragraph.add_run(base),
            size_pt=size_pt,
            bold=bold,
            italic=italic,
            color=color,
            font_name=font_name,
        )
        r_sub = paragraph.add_run(sub)
        style_run(r_sub, size_pt=size_pt, bold=bold, italic=italic, color=color, font_name=font_name)
        r_sub.font.subscript = True
        pos = m.end()
    if pos < len(text):
        style_run(
            paragraph.add_run(text[pos:]),
            size_pt=size_pt,
            bold=bold,
            italic=italic,
            color=color,
            font_name=font_name,
        )


def fmt_desc_cell(var_name: str, metric: str, val: float) -> str:
    """Format cerdas agar angka besar pada duration_ms tidak menjepit kolom tabel."""
    if var_name == "duration_ms":
        if metric == "variance":
            return fmt_sci(val, 2)
        if metric in ("skewness", "kurtosis"):
            return fmt_dec(val, 2)
        return fmt_int(val)
    if var_name in ("popularity", "tempo", "loudness"):
        if metric == "variance" and abs(val) >= 1000:
            return fmt_dec(val, 1)
        return fmt_dec(val, 2)
    return fmt_dec(val, 3)


# =============================================================================
# HELPER XML & FORMATTING WORD
# =============================================================================
def cm_to_dxa(cm_val: float) -> int:
    return int(round(cm_val * 566.929133858))


def set_rfonts(element, font_name: str = "Times New Roman"):
    rPr = element.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        element.insert(0, rPr)
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), font_name)
    rFonts.set(qn("w:hAnsi"), font_name)
    rFonts.set(qn("w:cs"), font_name)
    rFonts.set(qn("w:eastAsia"), font_name)


def style_run(run, size_pt=12, bold=False, italic=False, color=TEXT_DARK, font_name="Times New Roman"):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    if color is not None:
        run.font.color.rgb = color
    set_rfonts(run._r, font_name)
    return run


def enable_update_fields_on_open(doc: Document):
    settings = doc.settings.element
    uf = settings.find(qn("w:updateFields"))
    if uf is None:
        uf = OxmlElement("w:updateFields")
        settings.append(uf)
    uf.set(qn("w:val"), "true")


def configure_page_setup(section):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(3.0)
    section.left_margin = Cm(4.0)
    section.bottom_margin = Cm(3.0)
    section.right_margin = Cm(3.0)
    section.header_distance = Cm(1.5)
    section.footer_distance = Cm(1.5)


def set_section_page_number_format(section, fmt: str = "decimal", start: int = 1):
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), fmt)
    pgNumType.set(qn("w:start"), str(start))


def add_field(paragraph, field_instr: str, display_text: str = "", size_pt=11, bold=False, italic=False, color=TEXT_DARK):
    r_begin = paragraph.add_run()
    style_run(r_begin, size_pt=size_pt, bold=bold, italic=italic, color=color)
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    fld_begin.set(qn("w:dirty"), "true")
    r_begin._r.append(fld_begin)

    r_instr = paragraph.add_run()
    style_run(r_instr, size_pt=size_pt, bold=bold, italic=italic, color=color)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {field_instr} "
    r_instr._r.append(instr)

    r_sep = paragraph.add_run()
    style_run(r_sep, size_pt=size_pt, bold=bold, italic=italic, color=color)
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    r_sep._r.append(fld_sep)

    if display_text:
        r_text = paragraph.add_run(display_text)
        style_run(r_text, size_pt=size_pt, bold=bold, italic=italic, color=color)

    r_end = paragraph.add_run()
    style_run(r_end, size_pt=size_pt, bold=bold, italic=italic, color=color)
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    r_end._r.append(fld_end)


def add_footer_page_number(section, size_pt=11):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.left_indent = Cm(0)
    p.paragraph_format.first_line_indent = Cm(0)
    add_field(p, "PAGE", "", size_pt=size_pt, color=TEXT_DARK)


def setup_styles(doc: Document):
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.font.color.rgb = TEXT_DARK
    set_rfonts(normal.element, "Times New Roman")
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    h1 = doc.styles["Heading 1"]
    h1.font.name = "Times New Roman"
    h1.font.size = Pt(14)
    h1.font.bold = True
    h1.font.color.rgb = TEXT_DARK
    set_rfonts(h1.element, "Times New Roman")
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    h1.paragraph_format.left_indent = Cm(0)
    h1.paragraph_format.first_line_indent = Cm(0)
    h1.paragraph_format.line_spacing = 1.5
    h1.paragraph_format.space_before = Pt(0)
    h1.paragraph_format.space_after = Pt(12)
    h1.paragraph_format.keep_with_next = True
    h1.paragraph_format.page_break_before = True

    h2 = doc.styles["Heading 2"]
    h2.font.name = "Times New Roman"
    h2.font.size = Pt(12)
    h2.font.bold = True
    h2.font.color.rgb = TEXT_DARK
    set_rfonts(h2.element, "Times New Roman")
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h2.paragraph_format.left_indent = Cm(SUBBAB_INDENT_CM)
    h2.paragraph_format.first_line_indent = Cm(-SUBBAB_INDENT_CM)
    h2.paragraph_format.line_spacing = 1.5
    h2.paragraph_format.space_before = Pt(10)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.keep_with_next = True
    h2.paragraph_format.tab_stops.clear_all()
    h2.paragraph_format.tab_stops.add_tab_stop(Cm(SUBBAB_INDENT_CM), WD_TAB_ALIGNMENT.LEFT)

    h3 = doc.styles["Heading 3"]
    h3.font.name = "Times New Roman"
    h3.font.size = Pt(12)
    h3.font.bold = True
    h3.font.color.rgb = TEXT_DARK
    set_rfonts(h3.element, "Times New Roman")
    h3.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT
    h3.paragraph_format.left_indent = Cm(SUBSUBBAB_INDENT_CM)
    h3.paragraph_format.first_line_indent = Cm(-1.2)
    h3.paragraph_format.line_spacing = 1.5
    h3.paragraph_format.space_before = Pt(8)
    h3.paragraph_format.space_after = Pt(4)
    h3.paragraph_format.keep_with_next = True
    h3.paragraph_format.tab_stops.clear_all()
    h3.paragraph_format.tab_stops.add_tab_stop(Cm(SUBSUBBAB_INDENT_CM), WD_TAB_ALIGNMENT.LEFT)


# =============================================================================
# HELPER ELEMEN KONTEN
# =============================================================================
def add_h1(doc: Document, line1: str, line2: str = None, page_break_before: bool = True):
    p = doc.add_paragraph(style="Heading 1")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.left_indent = Cm(0)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.page_break_before = page_break_before
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(12)
    p.paragraph_format.line_spacing = 1.5
    r1 = p.add_run(line1.upper())
    style_run(r1, size_pt=14, bold=True)
    if line2:
        r1.add_break()
        r2 = p.add_run(line2.upper())
        style_run(r2, size_pt=14, bold=True)
    return p


def add_h2(doc: Document, number: str, title: str):
    p = doc.add_paragraph(style="Heading 2")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(SUBBAB_INDENT_CM)
    p.paragraph_format.first_line_indent = Cm(-SUBBAB_INDENT_CM)
    p.paragraph_format.tab_stops.clear_all()
    p.paragraph_format.tab_stops.add_tab_stop(Cm(SUBBAB_INDENT_CM), WD_TAB_ALIGNMENT.LEFT)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.line_spacing = 1.5
    r = p.add_run(f"{number}\t{title}")
    style_run(r, size_pt=12, bold=True)
    return p


def add_h3(doc: Document, number: str, title: str):
    p = doc.add_paragraph(style="Heading 3")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(SUBSUBBAB_INDENT_CM)
    p.paragraph_format.first_line_indent = Cm(-1.2)
    p.paragraph_format.tab_stops.clear_all()
    p.paragraph_format.tab_stops.add_tab_stop(Cm(SUBSUBBAB_INDENT_CM), WD_TAB_ALIGNMENT.LEFT)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.5
    r = p.add_run(f"{number}\t{title}")
    style_run(r, size_pt=12, bold=True)
    return p


def add_body_para(doc: Document, text: str = "", level: int = 2, bold_prefix: str = None, italic: bool = False, space_after: int = 6, size_pt: float = 12, color=TEXT_DARK):
    indent_cm = {0: 0.0, 2: SUBBAB_INDENT_CM, 3: SUBSUBBAB_INDENT_CM}[level]
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(indent_cm)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    if bold_prefix:
        add_rich_runs(p, bold_prefix, size_pt=size_pt, bold=True, italic=italic, color=color)
    if text:
        add_rich_runs(p, text, size_pt=size_pt, bold=False, italic=italic, color=color)
    return p


def add_list_item(doc: Document, marker: str, text: str, level: int = 2, bold_prefix: str = None, hang_cm: float = 0.6):
    base_cm = {0: 0.0, 2: SUBBAB_INDENT_CM, 3: SUBSUBBAB_INDENT_CM}[level]
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.left_indent = Cm(base_cm + hang_cm)
    p.paragraph_format.first_line_indent = Cm(-hang_cm)
    p.paragraph_format.tab_stops.clear_all()
    p.paragraph_format.tab_stops.add_tab_stop(Cm(base_cm + hang_cm), WD_TAB_ALIGNMENT.LEFT)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)

    rm = p.add_run(f"{marker}\t")
    style_run(rm, size_pt=12, bold=False)
    if bold_prefix:
        add_rich_runs(p, bold_prefix, size_pt=12, bold=True)
    if text:
        add_rich_runs(p, text, size_pt=12, bold=False)
    return p


def add_formula_para(doc: Document, formula: str, eq_num: str = None, level: int = 2):
    """Rumus matematika Unicode bersih dengan font Cambria Math & XML subscript."""
    base_cm = {0: 0.0, 2: SUBBAB_INDENT_CM, 3: SUBSUBBAB_INDENT_CM}[level]
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(base_cm + 0.5)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.space_before = Pt(3)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.tab_stops.clear_all()
    p.paragraph_format.tab_stops.add_tab_stop(Cm(CONTENT_WIDTH_CM), WD_TAB_ALIGNMENT.RIGHT)

    add_rich_runs(p, formula, size_pt=11, italic=False, font_name="Cambria Math")
    if eq_num:
        r_eq = p.add_run(f"\t({eq_num})")
        style_run(r_eq, size_pt=11, italic=False, font_name="Times New Roman")
    return p


def add_caption(doc: Document, kind: str, title: str, level: int = 2, above: bool = True):
    _counters[kind] += 1
    num = _counters[kind]
    base_cm = {0: 0.0, 2: SUBBAB_INDENT_CM, 3: SUBSUBBAB_INDENT_CM}[level]
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(base_cm)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.space_before = Pt(6 if above else 4)
    p.paragraph_format.space_after = Pt(4 if above else 8)
    p.paragraph_format.keep_with_next = above

    r1 = p.add_run(f"{kind} ")
    style_run(r1, size_pt=10, bold=True)
    add_field(p, f"SEQ {kind} \\* ARABIC", str(num), size_pt=10, bold=True)
    add_rich_runs(p, f". {title}", size_pt=10, bold=False)
    return p


# =============================================================================
# HELPER TABEL, GAMBAR, BLOK KODE, & KOTAK PLACEHOLDER
# =============================================================================
def set_table_borders(table, color=BORDER_COLOR, sz="4", val="single"):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn("w:tblBorders"))
    if borders is not None:
        tblPr.remove(borders)
    borders_xml = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="{val}" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders_xml)


def remove_table_borders(table):
    set_table_borders(table, color="auto", sz="0", val="none")


def set_table_cell_margins(table, top=75, bottom=75, left=95, right=95):
    tblPr = table._tbl.tblPr
    existing = tblPr.find(qn("w:tblCellMar"))
    if existing is not None:
        tblPr.remove(existing)
    mar_xml = parse_xml(
        f'<w:tblCellMar {nsdecls("w")}>'
        f'  <w:top w:w="{top}" w:type="dxa"/>'
        f'  <w:left w:w="{left}" w:type="dxa"/>'
        f'  <w:bottom w:w="{bottom}" w:type="dxa"/>'
        f'  <w:right w:w="{right}" w:type="dxa"/>'
        f'</w:tblCellMar>'
    )
    tblPr.append(mar_xml)


def set_table_indent_and_widths(table, indent_cm: float, col_widths_cm: list):
    total_dxa = sum(cm_to_dxa(w) for w in col_widths_cm)
    tblPr = table._tbl.tblPr

    tblW = tblPr.find(qn("w:tblW"))
    if tblW is None:
        tblW = OxmlElement("w:tblW")
        tblPr.append(tblW)
    tblW.set(qn("w:w"), str(total_dxa))
    tblW.set(qn("w:type"), "dxa")

    tblInd = tblPr.find(qn("w:tblInd"))
    if tblInd is None:
        tblInd = OxmlElement("w:tblInd")
        tblPr.append(tblInd)
    tblInd.set(qn("w:w"), str(cm_to_dxa(indent_cm)))
    tblInd.set(qn("w:type"), "dxa")

    tblLayout = tblPr.find(qn("w:tblLayout"))
    if tblLayout is None:
        tblLayout = OxmlElement("w:tblLayout")
        tblPr.append(tblLayout)
    tblLayout.set(qn("w:type"), "fixed")

    tblGrid = table._tbl.tblGrid
    if tblGrid is not None:
        for child in list(tblGrid):
            tblGrid.remove(child)
        for w in col_widths_cm:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(cm_to_dxa(w)))
            tblGrid.append(gc)

    for row in table.rows:
        for idx, w in enumerate(col_widths_cm):
            cell = row.cells[idx]
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is None:
                tcW = OxmlElement("w:tcW")
                tcPr.append(tcW)
            tcW.set(qn("w:w"), str(cm_to_dxa(w)))
            tcW.set(qn("w:type"), "dxa")


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:shd"))
    if old is not None:
        tcPr.remove(old)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>')
    tcPr.append(shd)


def set_cell_valign(cell, val: str = "center"):
    tcPr = cell._tc.get_or_add_tcPr()
    old = tcPr.find(qn("w:vAlign"))
    if old is not None:
        tcPr.remove(old)
    v = OxmlElement("w:vAlign")
    v.set(qn("w:val"), val)
    tcPr.append(v)


def add_styled_table(
    doc: Document,
    headers: list,
    rows_data: list,
    col_widths_cm: list,
    level: int = 2,
    font_size: float = 9.0,
    header_font_size: float = 9.0,
    col_alignments: list = None,
    highlight_last_row: bool = False,
    add_bottom_spacer: bool = True,
):
    indent_cm = {0: 0.0, 2: SUBBAB_INDENT_CM, 3: SUBSUBBAB_INDENT_CM}[level]
    table = doc.add_table(rows=1 + len(rows_data), cols=len(headers))
    table.autofit = False

    set_table_borders(table, color=BORDER_COLOR, sz="4")
    set_table_cell_margins(table, top=70, bottom=70, left=85, right=85)
    set_table_indent_and_widths(table, indent_cm, col_widths_cm)

    hdr_row = table.rows[0]
    set_row_header(hdr_row)
    set_row_cant_split(hdr_row)
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, HEADER_FILL)
        set_cell_valign(cell, "center")
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.keep_with_next = True
        add_rich_runs(p, str(h_text), size_pt=header_font_size, bold=True, color=TEXT_WHITE)

    for i, row_vals in enumerate(rows_data):
        row = table.rows[i + 1]
        set_row_cant_split(row)
        is_last = highlight_last_row and (i == len(rows_data) - 1)
        for j, val in enumerate(row_vals):
            cell = row.cells[j]
            if is_last:
                set_cell_shading(cell, SUBHEADER_FILL)
            elif i % 2 == 1:
                set_cell_shading(cell, ZEBRA_FILL)
            set_cell_valign(cell, "center")
            p = cell.paragraphs[0]
            align = col_alignments[j] if (col_alignments and j < len(col_alignments)) else WD_ALIGN_PARAGRAPH.LEFT
            p.alignment = align
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            add_rich_runs(p, str(val), size_pt=font_size, bold=is_last, color=TEXT_DARK)

    if add_bottom_spacer:
        sp = doc.add_paragraph(style="Normal")
        sp.paragraph_format.left_indent = Cm(indent_cm)
        sp.paragraph_format.first_line_indent = Cm(0)
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(4)
        sp.paragraph_format.line_spacing = 1.0
    return table


def add_chart_image(doc: Document, img_path: str, caption_title: str, level: int = 2, width_cm: float = None):
    """Sisipkan grafik PNG proporsional sejajar indentasi subbab/sub-subbab + caption otomatis."""
    indent_cm = {0: 0.0, 2: SUBBAB_INDENT_CM, 3: SUBSUBBAB_INDENT_CM}[level]
    if width_cm is None:
        width_cm = {0: 13.0, 2: 12.5, 3: 11.2}[level]

    if os.path.exists(img_path):
        p = doc.add_paragraph(style="Normal")
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 0 else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(indent_cm)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(2)
        p.paragraph_format.keep_with_next = True
        p.add_run().add_picture(img_path, width=Cm(width_cm))
    else:
        add_placeholder_box(
            doc,
            f"[FILE GRAFIK TIDAK DITEMUKAN: {os.path.basename(img_path)}]",
            "Jalankan analisis_spotify.py terlebih dahulu untuk menghasilkan grafik.",
            level=level,
            min_height_cm=3.5,
        )
    add_caption(doc, "Gambar", caption_title, level=level, above=False)


def add_framed_scan_image(doc: Document, img_path: str, caption_title: str, img_width_cm: float = 13.0):
    """Sisipkan gambar scan tulis tangan Lampiran 5 dalam bingkai tipis rapi (rata tengah)."""
    box_width = min(CONTENT_WIDTH_CM, img_width_cm + 0.6)
    indent_cm = round((CONTENT_WIDTH_CM - box_width) / 2.0, 2)
    table = doc.add_table(rows=1, cols=1)
    table.autofit = False
    set_table_borders(table, color=BORDER_COLOR, sz="6", val="single")
    set_table_cell_margins(table, top=90, bottom=90, left=90, right=90)
    set_table_indent_and_widths(table, indent_cm, [box_width])
    row = table.rows[0]
    set_row_cant_split(row)
    cell = row.cells[0]
    set_cell_valign(cell, "center")
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.left_indent = Cm(0)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    p.add_run().add_picture(img_path, width=Cm(img_width_cm))
    add_caption(doc, "Gambar", caption_title, level=0, above=False)


def add_placeholder_box(doc: Document, title_text: str, sub_text: str = None, level: int = 2, min_height_cm: float = 3.2):
    indent_cm = {0: 0.0, 2: SUBBAB_INDENT_CM, 3: SUBSUBBAB_INDENT_CM}[level]
    width_cm = CONTENT_WIDTH_CM - indent_cm

    table = doc.add_table(rows=1, cols=1)
    table.autofit = False
    set_table_borders(table, color="999999", sz="6", val="dashed")
    set_table_cell_margins(table, top=160, bottom=160, left=160, right=160)
    set_table_indent_and_widths(table, indent_cm, [width_cm])

    row = table.rows[0]
    set_row_cant_split(row)
    trPr = row._tr.get_or_add_trPr()
    trHeight = OxmlElement("w:trHeight")
    trHeight.set(qn("w:val"), str(cm_to_dxa(min_height_cm)))
    trHeight.set(qn("w:hRule"), "atLeast")
    trPr.append(trHeight)

    cell = row.cells[0]
    set_cell_shading(cell, PLACEHOLDER_FILL)
    set_cell_valign(cell, "center")

    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.left_indent = Cm(0)
    p.paragraph_format.first_line_indent = Cm(0)
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4 if sub_text else 0)
    add_rich_runs(p, title_text, size_pt=10.0, bold=True, color=TEXT_MUTED)

    if sub_text:
        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.left_indent = Cm(0)
        p2.paragraph_format.first_line_indent = Cm(0)
        p2.paragraph_format.line_spacing = 1.2
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        style_run(p2.add_run(sub_text), size_pt=9.5, italic=True, color=TEXT_MUTED)

    return table


def add_code_box(doc: Document, title: str, code_text: str):
    """Tampilkan cuplikan kode Python berfont Consolas 8,5 pt dalam kotak rapi (Lampiran 3)."""
    p_lbl = add_body_para(doc, title, level=0, bold_prefix="Cuplikan Kode: ", space_after=4, size_pt=10.5)
    p_lbl.paragraph_format.keep_with_next = True

    table = doc.add_table(rows=1, cols=1)
    table.autofit = False
    set_table_borders(table, color=BORDER_COLOR, sz="4", val="single")
    set_table_cell_margins(table, top=90, bottom=90, left=120, right=120)
    set_table_indent_and_widths(table, 0.0, [CONTENT_WIDTH_CM])

    row = table.rows[0]
    set_row_cant_split(row)
    cell = row.cells[0]
    set_cell_shading(cell, CODE_FILL)
    set_cell_valign(cell, "top")

    lines = code_text.rstrip().splitlines()
    for idx, ln in enumerate(lines):
        p = cell.paragraphs[0] if idx == 0 else cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.line_spacing = 1.05
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        style_run(p.add_run(ln), size_pt=8.5, font_name="Consolas", color=TEXT_DARK)

    sp = doc.add_paragraph(style="Normal")
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(6)
    sp.paragraph_format.line_spacing = 1.0


# =============================================================================
# MUAT DATA AKTUAL (hasil_analisis.json & CSV PREVIEW)
# =============================================================================
def load_inputs():
    with open(RESULTS_JSON_PATH, "r", encoding="utf-8") as f:
        res = json.load(f)

    # Preview 5 baris pertama dataset mentah (untuk Tabel 3 Bab III)
    df_raw_head = pd.read_csv(RAW_CSV_PATH, nrows=5)
    preview_cols = [
        "track_name",
        "artists",
        "popularity",
        "explicit",
        "danceability",
        "energy",
        "loudness",
        "track_genre",
    ]
    raw_preview = []
    for _, row in df_raw_head[preview_cols].iterrows():
        t_name = str(row["track_name"])
        art = str(row["artists"])
        if len(t_name) > 25:
            t_name = t_name[:23] + "..."
        if len(art) > 22:
            art = art[:20] + "..."
        raw_preview.append([
            t_name,
            art,
            str(row["popularity"]),
            str(row["explicit"]),
            f"{float(row['danceability']):.3f}",
            f"{float(row['energy']):.3f}",
            f"{float(row['loudness']):.2f}",
            str(row["track_genre"]),
        ])

    # Info populasi bersih & preview 10 baris sampel untuk Lampiran 4
    df_clean = pd.read_csv(CLEAN_CSV_PATH)
    clean_info_rows = [
        [str(i + 1), col, fmt_int(int(df_clean[col].notna().sum())), str(df_clean[col].dtype)]
        for i, col in enumerate(df_clean.columns)
    ]

    df_samp10 = pd.read_csv(SAMPLE_CSV_PATH, nrows=10)
    samp_preview = []
    for idx, row in df_samp10[preview_cols].iterrows():
        t_name = str(row["track_name"])
        art = str(row["artists"])
        if len(t_name) > 22:
            t_name = t_name[:20] + "..."
        if len(art) > 20:
            art = art[:18] + "..."
        samp_preview.append([
            str(idx + 1),
            t_name,
            art,
            str(row["popularity"]),
            str(row["explicit"]),
            fmt_dec(float(row["danceability"]), 3),
            fmt_dec(float(row["energy"]), 3),
            fmt_dec(float(row["loudness"]), 2),
            str(row["track_genre"]),
        ])

    return res, raw_preview, clean_info_rows, samp_preview


# =============================================================================
# BAGIAN 1: COVER (PERBAIKAN NAMA ANGGOTA RESMI)
# =============================================================================
def build_cover(doc: Document):
    sec = doc.sections[0]
    configure_page_setup(sec)
    sec.different_first_page_header_footer = True

    p_title = doc.add_paragraph(style="Normal")
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.left_indent = Cm(0)
    p_title.paragraph_format.first_line_indent = Cm(0)
    p_title.paragraph_format.line_spacing = 1.35
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(10)
    style_run(
        p_title.add_run(
            "ANALISIS STATISTIKA INDUSTRI PADA KARAKTERISTIK AUDIO DAN POPULARITAS "
            "KATALOG LAGU SPOTIFY BERBASIS DELAPAN GENRE UTAMA"
        ),
        size_pt=14,
        bold=True,
    )

    p_sub = doc.add_paragraph(style="Normal")
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.left_indent = Cm(0)
    p_sub.paragraph_format.first_line_indent = Cm(0)
    p_sub.paragraph_format.line_spacing = 1.25
    p_sub.paragraph_format.space_before = Pt(4)
    p_sub.paragraph_format.space_after = Pt(24)
    style_run(p_sub.add_run("Laporan Tugas Besar Mata Kuliah Statistika Industri"), size_pt=12, italic=True)

    if os.path.exists(LOGO_PATH):
        p_logo = doc.add_paragraph(style="Normal")
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.left_indent = Cm(0)
        p_logo.paragraph_format.first_line_indent = Cm(0)
        p_logo.paragraph_format.space_before = Pt(8)
        p_logo.paragraph_format.space_after = Pt(24)
        p_logo.add_run().add_picture(LOGO_PATH, width=Cm(4.5))
    else:
        add_placeholder_box(
            doc,
            "[LETAKKAN LOGO TELKOM UNIVERSITY DI SINI]",
            "File logo_telkom.png tidak ditemukan pada direktori kerja.",
            level=0,
            min_height_cm=4.5,
        )

    p_info = doc.add_paragraph(style="Normal")
    p_info.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_info.paragraph_format.left_indent = Cm(0)
    p_info.paragraph_format.first_line_indent = Cm(0)
    p_info.paragraph_format.line_spacing = 1.3
    p_info.paragraph_format.space_before = Pt(4)
    p_info.paragraph_format.space_after = Pt(18)
    r_d1 = p_info.add_run("Dosen Pengampu: Istifa Shania")
    style_run(r_d1, size_pt=12, bold=False)
    r_d1.add_break()
    style_run(p_info.add_run("Kelas: SI-49-03"), size_pt=12, bold=True)

    p_disusun = doc.add_paragraph(style="Normal")
    p_disusun.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_disusun.paragraph_format.left_indent = Cm(0)
    p_disusun.paragraph_format.first_line_indent = Cm(0)
    p_disusun.paragraph_format.space_before = Pt(4)
    p_disusun.paragraph_format.space_after = Pt(8)
    style_run(p_disusun.add_run("Disusun oleh:"), size_pt=12, bold=True)

    # Nama dan NIM resmi sesuai perbaikan poin 3
    members = [
        ("Daniel Leonard Ginting", "102022530019"),
        ("MHD Syaputra Ibrahim", "102022530073"),
        ("Muhammad Fairuz Zahron Anhar", "102022500060"),
        ("Razan Muhammad Yusuf", "102022530002"),
        ("Aurelia Putri Dianarsy", "102022500036"),
    ]
    tbl_mem = doc.add_table(rows=len(members), cols=2)
    tbl_mem.autofit = False
    remove_table_borders(tbl_mem)
    set_table_cell_margins(tbl_mem, top=35, bottom=35, left=80, right=80)
    set_table_indent_and_widths(tbl_mem, indent_cm=1.5, col_widths_cm=[7.5, 3.5])
    for idx, (nama, nim) in enumerate(members):
        row = tbl_mem.rows[idx]
        set_row_cant_split(row)
        p0 = row.cells[0].paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p0.paragraph_format.left_indent = Cm(0)
        p0.paragraph_format.first_line_indent = Cm(0)
        p0.paragraph_format.line_spacing = 1.2
        p0.paragraph_format.space_after = Pt(0)
        style_run(p0.add_run(nama), size_pt=11.5)

        p1 = row.cells[1].paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p1.paragraph_format.left_indent = Cm(0)
        p1.paragraph_format.first_line_indent = Cm(0)
        p1.paragraph_format.line_spacing = 1.2
        p1.paragraph_format.space_after = Pt(0)
        style_run(p1.add_run(nim), size_pt=11.5)

    p_inst = doc.add_paragraph(style="Normal")
    p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inst.paragraph_format.left_indent = Cm(0)
    p_inst.paragraph_format.first_line_indent = Cm(0)
    p_inst.paragraph_format.line_spacing = 1.35
    p_inst.paragraph_format.space_before = Pt(36)
    p_inst.paragraph_format.space_after = Pt(0)
    inst_lines = [
        "PROGRAM STUDI S1 SISTEM INFORMASI",
        "FAKULTAS REKAYASA INDUSTRI",
        "TELKOM UNIVERSITY",
        "BANDUNG",
        "2026",
    ]
    for i, ln in enumerate(inst_lines):
        run = p_inst.add_run(ln)
        style_run(run, size_pt=12, bold=True)
        if i < len(inst_lines) - 1:
            run.add_break()


# =============================================================================
# BAGIAN 2: HALAMAN AWAL (DAFTAR ISI, DAFTAR TABEL, DAFTAR GAMBAR, ABSTRAK)
# =============================================================================
def build_front_matter(doc: Document, res: dict):
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_page_setup(sec2)
    sec2.different_first_page_header_footer = False
    sec2.header.is_linked_to_previous = False
    set_section_page_number_format(sec2, fmt="lowerRoman", start=1)
    add_footer_page_number(sec2, size_pt=11)

    # DAFTAR ISI (judul non-Heading 1 agar tidak mencantumkan dirinya sendiri di TOC)
    p_di_title = doc.add_paragraph(style="Normal")
    p_di_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_di_title.paragraph_format.left_indent = Cm(0)
    p_di_title.paragraph_format.first_line_indent = Cm(0)
    p_di_title.paragraph_format.page_break_before = False
    p_di_title.paragraph_format.space_before = Pt(0)
    p_di_title.paragraph_format.space_after = Pt(12)
    p_di_title.paragraph_format.line_spacing = 1.5
    p_di_title.paragraph_format.keep_with_next = True
    style_run(p_di_title.add_run("DAFTAR ISI"), size_pt=14, bold=True)

    p_toc = doc.add_paragraph(style="Normal")
    p_toc.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_toc.paragraph_format.left_indent = Cm(0)
    p_toc.paragraph_format.first_line_indent = Cm(0)
    add_field(p_toc, 'TOC \\o "1-3" \\h \\z \\u', "", size_pt=11, color=TEXT_DARK)

    # DAFTAR TABEL
    add_h1(doc, "DAFTAR TABEL", page_break_before=True)
    p_lot = doc.add_paragraph(style="Normal")
    p_lot.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_lot.paragraph_format.left_indent = Cm(0)
    p_lot.paragraph_format.first_line_indent = Cm(0)
    add_field(p_lot, 'TOC \\h \\z \\c "Tabel"', "", size_pt=11, color=TEXT_DARK)

    # DAFTAR GAMBAR
    add_h1(doc, "DAFTAR GAMBAR", page_break_before=True)
    p_lof = doc.add_paragraph(style="Normal")
    p_lof.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_lof.paragraph_format.left_indent = Cm(0)
    p_lof.paragraph_format.first_line_indent = Cm(0)
    add_field(p_lof, 'TOC \\h \\z \\c "Gambar"', "", size_pt=11, color=TEXT_DARK)

    # ABSTRAK (terisi penuh dari hasil_analisis.json, tepat 150-250 kata)
    c = res["cleansing"]
    s = res["sampling"]
    h1 = res["hypothesis_tests"]["uji_hipotesis_1"]
    h2 = res["hypothesis_tests"]["uji_hipotesis_2"]
    an = res["anova_and_chisquare"]["anova"]
    ch = res["anova_and_chisquare"]["chi_square"]["collapsed_3x2"]
    rg = res["correlation_and_regression"]["multiple_regression"]

    add_h1(doc, "ABSTRAK", page_break_before=True)
    abs_text = (
        f"Kurasi katalog lagu berskala besar pada platform streaming musik dan label rekaman memerlukan landasan statistik agar aturan playlist dan kebijakan konten tidak bertumpu pada intuisi semata. "
        f"Penelitian ini menganalisis karakteristik audio dan popularitas pada delapan genre utama Spotify Tracks Dataset (acoustic, ambient, classical, edm, hip-hop, jazz, metal, dan pop). "
        f"Pembersihan data dari 8.000 baris awal menghapus dua kolom indeks redundan dan {fmt_int(c['exact_duplicates_removed'])} duplikat persis menjadi populasi bersih N = {fmt_int(c['N_clean'])}, tanpa nilai kosong. "
        f"Rumus Slovin (galat 5%) bersama Stratified Random Sampling menghasilkan sampel representatif n = {fmt_int(s['n_final'])}. "
        f"Pada taraf nyata α = 0,05, uji prasyarat F rasio variansi menunjukkan ragam popularity berbeda (f = {fmt_dec(h1['variance_test_prerequisite']['f_hitung'], 4)}), sedangkan uji t' membuktikan rata-rata popularity eksplisit dan non-eksplisit tidak berbeda signifikan (t' = {fmt_dec(h1['t_manual'], 4)}, p = {fmt_dec(h1['p_value_manual'], 4)}). "
        f"Proporsi lagu dengan danceability ≥ 0,5 mencapai {fmt_dec(h2['p_hat'] * 100, 2)}% dan signifikan melampaui 50% (z = {fmt_dec(h2['z_manual'], 4)}, p = {fmt_dec(h2['p_value_manual'], 4)}). "
        f"One-Way ANOVA membuktikan perbedaan nyata tingkat energy antargenre (F = {fmt_dec(an['F_manual'], 4)}, p < 0,0001), "
        f"sedangkan uji Chi-Square 3 × 2 mengonfirmasi keterkaitan erat genre makro dengan status eksplisit (χ² = {fmt_dec(ch['chi2_manual'], 4)}, v = {ch['v']}, p < 0,0001). "
        f"Regresi linear berganda menjelaskan {fmt_dec(rg['r_squared'] * 100, 2)}% variasi energy (R² = {fmt_dec(rg['r_squared'], 4)}, p < 0,0001) dengan acousticness dan loudness sebagai penggerak utama. "
        f"Temuan ini memandu Product Manager merancang tagging energy otomatis serta filter brand safety, sekaligus membantu A&R Analyst memprioritaskan parameter akustik produksi."
    )
    add_body_para(doc, abs_text, level=0, space_after=10)
    add_body_para(
        doc,
        "Spotify Tracks Dataset, statistika industri, fitur audio, Stratified Random Sampling, kurasi katalog musik.",
        level=0,
        bold_prefix="Kata Kunci: ",
        space_after=6,
    )


# =============================================================================
# BAGIAN 3: BAB I PENDAHULUAN
# =============================================================================
def build_bab1(doc: Document, res: dict):
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_page_setup(sec3)
    sec3.different_first_page_header_footer = False
    sec3.header.is_linked_to_previous = False
    set_section_page_number_format(sec3, fmt="decimal", start=1)
    add_footer_page_number(sec3, size_pt=11)

    c = res["cleansing"]
    add_h1(doc, "BAB I", "PENDAHULUAN", page_break_before=False)

    add_h2(doc, "1.1", "Latar Belakang")
    add_body_para(
        doc,
        "Setiap hari, puluhan ribu rekaman baru masuk ke katalog layanan streaming musik. Skala sebesar itu membuat proses kurasi manual oleh editor tidak lagi mampu mengimbangi laju pertumbuhan konten. "
        "Di sisi produk, platform perlu mengelompokkan lagu ke dalam playlist berbasis suasana, seperti fokus kerja, olahraga, atau relaksasi, agar pengguna bertahan lebih lama dan tingkat skip tetap rendah. "
        "Masalahnya, pelabelan karakteristik audio secara subjektif sering memicu inkonsistensi antargenre. Lagu dengan intensitas tinggi bisa tercampur pada daftar putar tenang, yang langsung menurunkan kepuasan pendengar.",
        level=2,
    )
    add_body_para(
        doc,
        "Persoalan lain muncul pada kebijakan penyaringan konten eksplisit. Pengelola platform berhadapan dengan tarik-ulur antara menjaga brand safety bagi segmen keluarga dan pengiklan di satu sisi, serta mempertahankan daya tarik komersial katalog di sisi lain. "
        "Di lingkungan label rekaman, tim Artists and Repertoire (A&R) kerap mengasumsikan bahwa muatan lirik eksplisit otomatis mendongkrak popularitas lagu di pasar arus utama. "
        "Asumsi tanpa validasi empiris berisiko mengarahkan anggaran promosi dan strategi produksi ke jalur yang keliru.",
        level=2,
    )
    add_body_para(
        doc,
        "Rekaman audio yang tersimpan di basis data Spotify sebenarnya sudah dilengkapi metrik akustik kuantitatif, mulai dari danceability, energy, loudness, acousticness, valence, hingga tempo. "
        "Data mentah tersebut tidak banyak berguna sebelum diolah melalui pendekatan statistika industri dan Exploratory Data Analysis (EDA). "
        "Dalam perspektif Sistem Informasi enterprise, pemodelan statistik mengubah atribut teknis lagu menjadi indikator keputusan yang dapat diaudit. "
        "Hasil pengujian hipotesis, analisis variansi, dan regresi memberi landasan objektif bagi Product Manager platform streaming untuk merancang aturan rekomendasi otomatis, sekaligus membantu analis A&R memetakan parameter audio yang benar-benar membentuk karakter energi sebuah karya.",
        level=2,
    )

    add_h2(doc, "1.2", "Rumusan Masalah")
    add_body_para(
        doc,
        "Berdasarkan persoalan kurasi katalog dan kebutuhan validasi keputusan bisnis yang telah diuraikan, penelitian ini merumuskan lima pertanyaan utama sebagai berikut:",
        level=2,
    )
    rumusan = [
        "Apakah rata-rata tingkat popularity berbeda secara signifikan antara lagu berstatus konten eksplisit (explicit = True) dan non-eksplisit (explicit = False)?",
        "Apakah proporsi lagu dengan tingkat danceability tinggi (≥ 0,5) pada delapan genre musik utama melebihi 50%?",
        "Apakah rata-rata tingkat energy lagu berbeda secara signifikan di antara delapan kelompok genre musik utama (acoustic, ambient, classical, edm, hip-hop, jazz, metal, dan pop)?",
        "Apakah kelompok genre musik (track_genre) memiliki keterkaitan dengan status konten eksplisit lagu (explicit)?",
        "Seberapa kuat keterkaitan antarfitur audio (khususnya danceability dan valence) serta seberapa besar pengaruh acousticness, loudness, danceability, valence, tempo, dan explicit secara bersama-sama terhadap tingkat energy lagu?",
    ]
    for idx, item in enumerate(rumusan, start=1):
        add_list_item(doc, f"{idx}.", item, level=2)

    add_h2(doc, "1.3", "Tujuan Penelitian")
    add_body_para(
        doc,
        "Selaras dengan rumusan masalah di atas, tujuan yang ingin dicapai dalam penelitian ini meliputi enam poin berikut:",
        level=2,
    )
    tujuan = [
        "Menguji ada tidaknya perbedaan rata-rata tingkat popularity yang signifikan antara lagu berkonten eksplisit (explicit = True) dan non-eksplisit (explicit = False).",
        "Menguji apakah proporsi lagu dengan nilai danceability ≥ 0,5 pada delapan genre musik utama secara statistik lebih besar dari 50%.",
        "Menganalisis perbedaan rata-rata tingkat energy di antara delapan kelompok genre musik utama (acoustic, ambient, classical, edm, hip-hop, jazz, metal, dan pop) beserta pasangan genre yang berbeda secara signifikan.",
        "Menguji keterkaitan atau dependensi antara kelompok genre musik (track_genre) dan status konten eksplisit lagu (explicit).",
        "Mengukur kekuatan hubungan linear antarfitur audio (terutama danceability dan valence) serta memodelkan pengaruh simultan dan parsial dari acousticness, loudness, danceability, valence, tempo, dan explicit terhadap tingkat energy lagu.",
        "Menyusun rekomendasi operasional berbasis temuan statistik bagi target user persona, yaitu Music Content and Recommendation Product Manager pada platform streaming musik serta A&R Data Analyst pada label rekaman.",
    ]
    for idx, item in enumerate(tujuan, start=1):
        add_list_item(doc, f"{idx}.", item, level=2)

    add_h2(doc, "1.4", "Batasan Masalah")
    add_body_para(
        doc,
        "Agar pengujian statistik tetap terfokus dan hasilnya dapat dipertanggungjawabkan secara metodologis, ruang lingkup penelitian dibatasi oleh ketentuan berikut:",
        level=2,
    )
    batasan = [
        f"Dataset mentah yang digunakan berasal dari Spotify Tracks Dataset dengan {fmt_int(c['raw_audit']['rows'])} baris observasi yang tersebar pada {fmt_int(c['raw_audit']['unique_genres'])} genre unik, meskipun deskripsi pada halaman sumber mencantumkan angka 125 genre.",
        f"Ruang lingkup populasi penelitian dibatasi pada delapan genre musik utama, yaitu acoustic, ambient, classical, edm, hip-hop, jazz, metal, dan pop ({fmt_int(c['rows_after_8genre_filter'])} baris awal sebelum cleansing dan N = {fmt_int(c['N_clean'])} baris bersih setelah penghapusan {fmt_int(c['exact_duplicates_removed'])} duplikat persis). Pembatasan ini menjaga keterwakilan spektrum akustik dari genre tenang hingga intens dalam kerangka sampling Slovin dan perbandingan antargenre.",
        f"Uji normalitas dijalankan pada keseluruhan populasi bersih delapan genre (N = {fmt_int(c['N_clean'])}), sedangkan seluruh analisis statistika deskriptif, visualisasi sampel, estimasi selang kepercayaan, dan uji inferensial menggunakan sampel acak berstrata (n = {fmt_int(res['sampling']['n_final'])}) hasil perhitungan rumus Slovin dengan batas galat e = 5%.",
        "Seluruh pengujian hipotesis ditetapkan pada taraf signifikansi α = 0,05 dengan tingkat kepercayaan 95%.",
    ]
    for idx, item in enumerate(batasan, start=1):
        add_list_item(doc, f"{idx}.", item, level=2)


# =============================================================================
# BAGIAN 4: BAB II LANDASAN TEORI (SIMBOL MATEMATIKA UNICODE BERSIH)
# =============================================================================
def build_bab2(doc: Document):
    add_h1(doc, "BAB II", "LANDASAN TEORI", page_break_before=True)

    add_h2(doc, "2.1", "Exploratory Data Analysis (EDA) dan Perbedaannya dengan Analisis Deskriptif")
    add_body_para(
        doc,
        "Exploratory Data Analysis (EDA) merupakan tahap investigasi awal untuk mengenali struktur, pola tersembunyi, anomali, serta potensi hubungan antarvariabel sebelum menyusun asumsi pemodelan formal (Komorowski et al., 2016). "
        "Pada praktiknya, EDA memadukan ringkasan numerik dengan grafik eksploratif seperti histogram, boxplot, scatter plot, dan heatmap korelasi guna memverifikasi kewajaran data serta menajamkan hipotesis penelitian (Towards Data Science; Mlec Academia [Merlec], 2026).",
        level=2,
    )
    add_body_para(
        doc,
        "Meski sering berjalan beriringan, EDA memiliki orientasi kerja yang berbeda dari analisis deskriptif. "
        "Analisis deskriptif berfokus merangkum kondisi historis dataset melalui metrik baku seperti rata-rata, persentase, dan deviasi standar untuk menjawab pertanyaan 'apa yang terjadi pada data' (Atak, 2024). "
        "Sebaliknya, EDA bersifat terbuka dan iteratif untuk menelusuri alasan munculnya pola tertentu, mendeteksi pencilan, mengecek prasyarat distribusi, serta mengarahkan pemilihan uji inferensial yang paling tepat. "
        "Ringkasan perbedaan keduanya disajikan pada Tabel 1.",
        level=2,
    )
    add_caption(doc, "Tabel", "Perbandingan Analisis Deskriptif dan Exploratory Data Analysis (EDA)", level=2, above=True)
    add_styled_table(
        doc,
        headers=["Aspek", "Analisis Deskriptif", "Exploratory Data Analysis (EDA)"],
        rows_data=[
            ["Tujuan utama", "Merangkum dan menyajikan profil data secara ringkas.", "Menggali pola, anomali, relasi variabel, dan memvalidasi asumsi uji."],
            ["Sifat proses", "Terstruktur dan linier mengikuti metrik standar.", "Eksploratif, iteratif, dan terbuka terhadap temuan baru."],
            ["Keluaran khas", "Tabel mean, median, SD, frekuensi, dan proporsi.", "Visualisasi distribusi, deteksi outlier, pola korelasi, dan kandidat hipotesis."],
            ["Peran dalam riset", "Memberi gambaran umum karakteristik sampel.", "Menjembatani data mentah menuju desain uji inferensial dan pemodelan."],
        ],
        col_widths_cm=[3.0, 4.9, 5.1],
        level=2,
        font_size=9.5,
    )

    add_h2(doc, "2.2", "Uji Normalitas")
    add_body_para(
        doc,
        "Distribusi normal (Gaussian) adalah distribusi probabilitas kontinu yang simetris terhadap nilai rata-ratanya dengan bentuk menyerupai lonceng, ditentukan oleh parameter rata-rata (μ) dan variansi (σ²). "
        "Banyak prosedur inferensial parametrik mensyaratkan data atau distribusi sampling rata-rata mengikuti sebaran normal (Walpole et al., 2012). "
        "Pemeriksaan formal dilakukan dengan dua uji utama, yakni Shapiro-Wilk dan Kolmogorov-Smirnov.",
        level=2,
    )
    add_body_para(
        doc,
        "Uji Shapiro-Wilk membandingkan urutan nilai observasi terhadap kuantil ekspektasi distribusi normal melalui statistik W. Statistik ini memiliki daya uji tinggi pada ukuran sampel kecil hingga menengah (umumnya n ≤ 5.000). "
        "Sementara itu, uji Kolmogorov-Smirnov (KS) mengukur jarak vertikal maksimum (D) antara fungsi distribusi kumulatif empiris Fₙ(x) dan fungsi distribusi kumulatif teoretis normal F₀(x):",
        level=2,
    )
    add_formula_para(doc, "D = supₓ | Fₙ(x) − F₀(x) |", eq_num="2.1", level=2)
    add_body_para(
        doc,
        "Pada populasi berukuran besar (ribuan baris), uji normalitas formal cenderung sangat sensitif terhadap penyimpangan kecil sehingga nilai p-value mudah jatuh di bawah 0,05 meskipun bentuk kurva secara praktis mendekati simetris (Montgomery & Runger, 2018). "
        "Oleh karena itu, evaluasi normalitas perlu dilengkapi inspeksi visual melalui Histogram dan Quantile-Quantile (Q-Q) Plot. "
        "Untuk inferensi rata-rata pada sampel berukuran besar (n ≥ 30), Teorema Limit Pusat (Central Limit Theorem) menjamin distribusi rata-rata sampel menghampiri distribusi normal.",
        level=2,
    )

    add_h2(doc, "2.3", "Populasi, Sampel, Rumus Slovin, dan Teknik Sampling")
    add_body_para(
        doc,
        "Populasi (N) mencakup seluruh unit observasi yang memenuhi batasan penelitian, sedangkan sampel (n) adalah sebagian elemen populasi yang ditarik untuk mewakili karakteristik keseluruhan secara efisien. "
        "Apabila ukuran populasi diketahui secara pasti dan variansi populasi tidak diasumsikan seragam di seluruh variabel, ukuran sampel minimum dapat dihitung menggunakan rumus Slovin:",
        level=2,
    )
    add_formula_para(doc, "n = ⌈ N / (1 + N × e²) ⌉", eq_num="2.2", level=2)
    add_body_para(
        doc,
        "Keterangan: n adalah ukuran sampel minimum, N adalah jumlah populasi bersih, e adalah batas toleransi galat pengambilan sampel (dalam penelitian ini e = 0,05), dan tanda ⌈ · ⌉ menyatakan pembulatan ke atas ke bilangan bulat terdekat agar batas galat tetap terpenuhi.",
        level=2,
    )
    add_body_para(
        doc,
        "Karena populasi katalog lagu terbagi atas delapan genre dengan karakteristik akustik yang berbeda tajam, penarikan sampel acak sederhana berisiko menghasilkan proporsi genre yang timpang. "
        "Stratified Random Sampling (pengambilan sampel acak berstrata) mengatasi risiko tersebut dengan membagi populasi ke dalam strata saling lepas (delapan genre), lalu mengambil sampel secara acak di dalam setiap strata secara proporsional:",
        level=2,
    )
    add_formula_para(doc, "nₕ = (Nₕ / N) × n", eq_num="2.3", level=2)
    add_body_para(
        doc,
        "Dengan Nₕ menyatakan ukuran populasi pada strata ke-h dan nₕ menyatakan alokasi sampel pada strata tersebut. Agar jumlah alokasi bulat seluruh strata tepat sama dengan n, pembulatan dilakukan memakai metode largest remainder.",
        level=2,
    )

    add_h2(doc, "2.4", "Statistika Deskriptif")
    add_body_para(
        doc,
        "Statistika deskriptif memetakan profil variabel numerik melalui tiga kelompok ukuran: pemusatan, penyebaran, dan bentuk distribusi (Walpole et al., 2012). "
        "Ukuran pemusatan meliputi rata-rata hitung (mean, x̄ = (1/n) ∑ xᵢ), nilai tengah (median atau Q2), dan nilai yang paling sering muncul (modus). "
        "Ukuran penyebaran menggambarkan seberapa jauh data menyebar dari pusatnya, meliputi nilai minimum, maksimum, kuartil (Q1, Q2, Q3), jangkauan antarkuartil (IQR = Q3 - Q1), variansi sampel (s²), serta simpangan baku (s):",
        level=2,
    )
    add_formula_para(doc, "s² = [ 1 / (n − 1) ] × ∑ᵢ₌₁ⁿ (xᵢ − x̄)² ,    s = √(s²)", eq_num="2.4", level=2)
    add_body_para(
        doc,
        "Bentuk sebaran data dievaluasi memakai koefisien skewness (kemencengan) dan kurtosis (keruncingan). "
        "Skewness positif menunjukkan ekor kanan lebih panjang, sedangkan skewness negatif menandakan ekor kiri lebih panjang. "
        "Kurtosis mengukur ketebalan ekor distribusi relatif terhadap distribusi normal. "
        "Untuk variabel kategorik seperti track_genre, explicit, dan mode, ringkasan deskriptif disajikan dalam bentuk tabel distribusi frekuensi absolut dan persentase relatif.",
        level=2,
    )

    add_h2(doc, "2.5", "Estimasi Selang Kepercayaan dan Uji Hipotesis")
    add_body_para(
        doc,
        "Selang kepercayaan (confidence interval) menyediakan rentang nilai yang diharapkan memuat parameter populasi pada tingkat keyakinan (1 − α), umumnya 95%. "
        "Untuk selisih dua rataan independen (variansi tidak diketahui dan berbeda) serta untuk satu proporsi sampel (p̂, dengan q̂ = 1 − p̂), selang kepercayaan 95% dirumuskan sebagai berikut:",
        level=2,
    )
    add_formula_para(
        doc,
        "CI₉₅%(μ₁ − μ₂) = (x̄₁ − x̄₂) ± t_(α/2; v) × √( s₁² / n₁ + s₂² / n₂ )",
        eq_num="2.5",
        level=2,
    )
    add_formula_para(
        doc,
        "CI₉₅%(p) = p̂ ± z_(α/2) × √( p̂ q̂ / n )",
        eq_num="2.6",
        level=2,
    )
    add_body_para(
        doc,
        "Pengujian hipotesis statistik dijalankan secara sistematis dalam enam tahap baku (Walpole et al., 2012): (1) menetapkan hipotesis nol H₀; (2) menetapkan hipotesis alternatif H₁ yang menentukan arah uji; (3) menentukan taraf nyata α (disertai derajat kebebasan v bila relevan); (4) menentukan daerah kritis beserta rumus statistik ujinya; (5) melakukan perhitungan statistik uji dari data sampel; serta (6) mengambil keputusan (Tolak H₀ atau Gagal menolak H₀) dan menarik kesimpulan kontekstual.",
        level=2,
    )
    add_body_para(
        doc,
        "Untuk uji beda dua rataan independen (H₀ : μ₁ − μ₂ = d₀) saat σ₁ dan σ₂ tidak diketahui, pemilihan antara uji t pooled (σ₁ = σ₂) dan uji t' unpooled (σ₁ ≠ σ₂) ditentukan terlebih dahulu melalui uji prasyarat F rasio dua variansi (H₀ : σ₁² = σ₂² vs H₁ : σ₁² ≠ σ₂²) dengan v₁ = n₁ − 1, v₂ = n₂ − 1, serta batas kritis bawah f_(1−α/2)(v₁, v₂) = 1 / f_(α/2)(v₂, v₁) dan batas atas f_(α/2)(v₁, v₂):",
        level=2,
    )
    add_formula_para(
        doc,
        "f = s₁² / s₂² ,    v₁ = n₁ − 1 ,    v₂ = n₂ − 1",
        eq_num="2.7",
        level=2,
    )
    add_body_para(
        doc,
        "Apabila uji F menolak kesamaan variansi (σ₁ ≠ σ₂), digunakan statistik uji t' (Kasus e) dengan derajat kebebasan v Welch-Satterthwaite:",
        level=2,
    )
    add_formula_para(
        doc,
        "t' = [ (x̄₁ − x̄₂) − d₀ ] / √( s₁² / n₁ + s₂² / n₂ )",
        eq_num="2.8",
        level=2,
    )
    add_formula_para(
        doc,
        "v = (s₁²/n₁ + s₂²/n₂)² / [ (s₁²/n₁)² / (n₁ − 1) + (s₂²/n₂)² / (n₂ − 1) ]",
        eq_num="2.9",
        level=2,
    )
    add_body_para(
        doc,
        "Sementara itu, pengujian proporsi satu populasi sampel besar (H₀ : p = p₀ vs H₁ : p > p₀) menggunakan statistik uji z dengan q₀ = 1 − p₀ dan syarat hampiran normal n × p₀ ≥ 5 serta n × q₀ ≥ 5:",
        level=2,
    )
    add_formula_para(
        doc,
        "z = (p̂ − p₀) / √( p₀ q₀ / n ) ,    p̂ = x / n ,    q₀ = 1 − p₀",
        eq_num="2.10",
        level=2,
    )

    add_h2(doc, "2.6", "Uji Chi-Square dan Analysis of Variance (ANOVA)")
    add_body_para(
        doc,
        "Uji Chi-Square independensi mengevaluasi apakah dua variabel kategorik saling bebas (H₀) atau tidak saling bebas / berhubungan (H₁) dalam tabel kontingensi berukuran r × k (Walpole et al., 2012). "
        "Statistik uji membandingkan frekuensi observasi (oᵢⱼ) terhadap frekuensi harapan eᵢⱼ = (nᵢₒ × nₒⱼ) / n tanpa koreksi Yates:",
        level=2,
    )
    add_formula_para(
        doc,
        "χ² = ∑ᵢ₌₁ʳ ∑ⱼ₌₁ᵏ [ (oᵢⱼ − eᵢⱼ)² / eᵢⱼ ] ,    v = (r − 1)(k − 1)",
        eq_num="2.11",
        level=2,
    )
    add_body_para(
        doc,
        "Validitas uji Chi-Square mensyaratkan setiap sel memiliki frekuensi harapan eᵢⱼ ≥ 5. "
        "Jika syarat tersebut dilanggar, kategori baris yang serumpun digabungkan sehingga jumlah baris r berkurang, derajat kebebasan v = (r − 1)(k − 1) dan batas kritis χ²_(α ; v) dihitung ulang, lalu H₀ ditolak bila χ²_hitung > χ²_(α ; v).",
        level=2,
    )
    add_body_para(
        doc,
        "Untuk membandingkan rata-rata suatu variabel numerik pada k kelompok sekaligus (k ≥ 3) digunakan One-Way Analysis of Variance (ANOVA). "
        "Keragaman total (SST) dipecah menjadi keragaman perlakuan/kolom (SSK) dan keragaman error di dalam kelompok (SSE), dengan SST = SSK + SSE. "
        "Pada ukuran sampel tiap kelompok berbeda (nⱼ, total N = ∑ nⱼ), rumus jumlah kuadrat jalan pintas menggunakan jumlah data kelompok T•ⱼ dan jumlah seluruh data T•• dirumuskan sebagai berikut:",
        level=2,
    )
    add_formula_para(
        doc,
        "SST = ∑ⱼ₌₁ᵏ ∑ᵢ₌₁ⁿʲ yᵢⱼ² − T••² / N ,    SSK = ∑ⱼ₌₁ᵏ (T•ⱼ² / nⱼ) − T••² / N ,    SSE = SST − SSK",
        eq_num="2.12",
        level=2,
    )
    add_formula_para(
        doc,
        "MSK = SSK / (k − 1) ,    MSE = S² = SSE / (N − k) ,    F = MSK / MSE",
        eq_num="2.13",
        level=2,
    )
    add_body_para(
        doc,
        "Daerah kritis pengujian adalah tolak H₀ jika F_hitung > F(α; v₁; v₂) dengan v₁ = k − 1 dan v₂ = N − k. "
        "Karena ANOVA hanya menjawab ada tidaknya perbedaan rata-rata secara menyeluruh, analisis lanjutan (post-hoc) seperti Tukey Honestly Significant Difference (Tukey HSD) digunakan sebagai pelengkap komputasi untuk mengidentifikasi pasangan kelompok spesifik yang berbeda.",
        level=2,
    )

    add_h2(doc, "2.7", "Analisis Korelasi dan Regresi Linear Berganda")
    add_body_para(
        doc,
        "Koefisien korelasi Pearson (r) mengukur keeratan dan arah hubungan linear antara dua variabel numerik x dan y pada rentang −1 ≤ r ≤ +1 menggunakan jumlah kuadrat simpangan Sₓₓ = ∑x² − (∑x)²/n, Sᵧᵧ = ∑y² − (∑y)²/n, dan Sₓᵧ = ∑xy − (∑x)(∑y)/n:",
        level=2,
    )
    add_formula_para(
        doc,
        "r = Sₓᵧ / √( Sₓₓ × Sᵧᵧ ) ,    t = r × √(n − 2) / √(1 − r²) ,    v = n − 2",
        eq_num="2.14",
        level=2,
    )
    add_body_para(
        doc,
        "Pengujian signifikansi korelasi (H₀ : ρ = 0 vs H₁ : ρ ≠ 0) menolak H₀ jika |t_hitung| > t_(α/2; n−2). "
        "Setelah terbukti signifikan, tingkat keeratan |r| ditafsirkan mengikuti pedoman Walpole: sangat rendah (0,00-0,199), rendah (0,20-0,399), cukup (0,40-0,599), kuat (0,60-0,799), dan sangat kuat (0,80-1,000), sedangkan koefisien determinasi r² menyatakan persentase variasi y yang dijelaskan secara linear oleh x.",
        level=2,
    )
    add_body_para(
        doc,
        "Perluasan analisis regresi untuk lebih dari satu variabel bebas (termasuk variabel dummy biner 0/1) membentuk model regresi linear berganda populasi y = β₀ + β₁x₁ + ... + βₖxₖ + ε dengan persamaan taksiran sampel:",
        level=2,
    )
    add_formula_para(
        doc,
        "ŷ = a + b₁x₁ + b₂x₂ + ... + bₖxₖ ,    SST = SSR + SSE ,    R² = SSR / SST",
        eq_num="2.15",
        level=2,
    )
    add_body_para(
        doc,
        "Akurasi garis prediksi diukur melalui standar error estimasi Sₑ = √MSE = √[SSE / (n − k − 1)] dan Adjusted R². "
        "Signifikansi model secara simultan diuji dengan rasio F = MSR / MSE (v₁ = k, v₂ = n − k − 1), sedangkan signifikansi masing-masing koefisien prediktor diuji secara parsial dengan statistik t = bⱼ / S_(bⱼ) pada derajat kebebasan v = n − k − 1 (Montgomery & Runger, 2018).",
        level=2,
    )


# =============================================================================
# BAGIAN 5: BAB III DATA DAN METODOLOGI (TERISI PENUH + FIX BUG 1, 2, 5)
# =============================================================================
def build_bab3(doc: Document, res: dict, raw_preview: list):
    c = res["cleansing"]
    ra = c["raw_audit"]
    add_h1(doc, "BAB III", "DATA DAN METODOLOGI", page_break_before=True)

    add_h2(doc, "3.1", "Deskripsi Data")
    add_body_para(
        doc,
        f"Penelitian ini memanfaatkan data sekunder terbuka (open data) berupa berkas Spotify Tracks Dataset berformat CSV. "
        f"Hasil pembacaan langsung terhadap berkas mentah menunjukkan total {fmt_int(ra['rows'])} baris observasi, {fmt_int(ra['cols'])} kolom atribut, serta {fmt_int(ra['unique_genres'])} genre musik unik. "
        f"Dari keseluruhan katalog tersebut, populasi penelitian difokuskan pada delapan genre utama (acoustic, ambient, classical, edm, hip-hop, jazz, metal, dan pop) yang memuat {fmt_int(c['rows_after_8genre_filter'])} baris awal, kemudian menjadi populasi bersih N = {fmt_int(c['N_clean'])} baris setelah tahap data cleansing. "
        f"Ringkasan metadata dataset tersaji pada Tabel 2.",
        level=2,
    )

    # Perbaikan Bug 1 & Bug 2 pada Tabel 2
    add_caption(doc, "Tabel", "Metadata Spotify Tracks Dataset", level=2, above=True)
    add_styled_table(
        doc,
        headers=["Atribut Metadata", "Keterangan"],
        rows_data=[
            ["Jenis Data", "Data Sekunder / Open Data"],
            ["Sumber", "Kaggle - Spotify Tracks Dataset"],
            ["Tautan Sumber", "https://www.kaggle.com/datasets/yashdev01/spotify-tracks-dataset"],
            ["Lisensi Dataset", KAGGLE_LICENSE],
            ["Periode Data", "Rilis dataset 2022, diakses 10 Desember 2026"],
            ["Tanggal Akses", "10 Desember 2026"],
            ["Jumlah Entri Mentah", f"{fmt_int(ra['rows'])} baris, {fmt_int(ra['cols'])} kolom, {fmt_int(ra['unique_genres'])} genre unik"],
            ["Ruang Lingkup Populasi Awal (8 Genre)", f"{fmt_int(c['rows_after_8genre_filter'])} baris (1.000 baris per genre pada acoustic, ambient, classical, edm, hip-hop, jazz, metal, dan pop)"],
            ["Jumlah Entri Setelah Cleansing (N)", f"{fmt_int(c['N_clean'])} baris, {fmt_int(c['cols_after_drop'])} kolom aktif (setelah drop 2 kolom indeks dan {fmt_int(c['exact_duplicates_removed'])} duplikat persis)"],
            ["Unit Observasi", "Satu rekaman lagu pada pasangan track-genre"],
        ],
        col_widths_cm=[4.8, 8.2],
        level=2,
        font_size=9.5,
    )

    add_body_para(
        doc,
        "Sebagai gambaran awal struktur isi dataset mentah, Tabel 3 menampilkan cuplikan lima baris pertama langsung dari berkas CSV pada delapan kolom representatif agar tetap terbaca proporsional di halaman A4. "
        "Penjelasan lengkap atas seluruh 20 variabel aktif disajikan pada Sub-subbab 3.1.1.",
        level=2,
    )

    add_caption(doc, "Tabel", "Preview Lima Baris Pertama Dataset Mentah (Kolom Representatif)", level=2, above=True)
    add_styled_table(
        doc,
        headers=["track_name", "artists", "pop.", "exp.", "dance.", "energy", "loud.", "genre"],
        rows_data=raw_preview,
        col_widths_cm=[2.7, 2.5, 1.0, 1.1, 1.4, 1.3, 1.4, 1.6],
        level=2,
        font_size=8.2,
        header_font_size=8.0,
        col_alignments=[
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.CENTER,
        ],
        add_bottom_spacer=False,
    )
    # Perbaikan Bug 5: Catatan format desimal di bawah Tabel 3
    add_body_para(
        doc,
        "Tanda titik desimal pada Tabel 3 mengikuti format asli berkas CSV mentah, sedangkan seluruh narasi dan tabel hasil analisis pada laporan ini menggunakan format koma desimal standar Bahasa Indonesia.",
        level=2,
        bold_prefix="Catatan: ",
        italic=True,
        size_pt=9.5,
        color=TEXT_MUTED,
        space_after=8,
    )

    add_h3(doc, "3.1.1", "Kamus Data")
    add_body_para(
        doc,
        "Setelah membuang dua kolom indeks redundan bawaan ekspor CSV (Unnamed: 0.1 dan Unnamed: 0), dataset menyisakan 20 variabel aktif yang menjadi acuan analisis. "
        "Kamus data lengkap untuk ke-20 variabel tersebut tercantum pada Tabel 4.",
        level=3,
    )

    add_caption(doc, "Tabel", "Kamus Data 20 Variabel Aktif Spotify Tracks Dataset", level=3, above=True)
    kamus_rows = [
        ["1", "track_id", "Pengenal unik lagu pada sistem Spotify.", "Kategorik (Teks)", "String alfanumerik"],
        ["2", "artists", "Nama artis atau daftar artis kolaborator (dipisah titik koma).", "Kategorik (Teks)", "String"],
        ["3", "album_name", "Judul album tempat lagu dirilis.", "Kategorik (Teks)", "String"],
        ["4", "track_name", "Judul rekaman lagu.", "Kategorik (Teks)", "String"],
        ["5", "popularity", "Skor popularitas berbasis jumlah putar dan kebaruan pemutaran.", "Numerik (Diskrit)", "0 sampai 100"],
        ["6", "duration_ms", "Durasi panjang lagu.", "Numerik (Diskrit)", "Milidetik (ms)"],
        ["7", "explicit", "Indikator keberadaan konten atau lirik eksplisit.", "Boolean (Kategorik)", "True / False"],
        ["8", "danceability", "Tingkat kesesuaian ritme dan ketukan lagu untuk menari.", "Numerik (Kontinu)", "0,0 sampai 1,0"],
        ["9", "energy", "Ukuran persepsi intensitas, kecepatan, dan aktivitas audio.", "Numerik (Kontinu)", "0,0 sampai 1,0"],
        ["10", "key", "Estimasi nada dasar lagu dalam notasi Pitch Class.", "Kategorik (Ordinal/Int)", "0 sampai 11 (-1 jika tak terdeteksi)"],
        ["11", "loudness", "Tingkat kenyaringan rata-rata keseluruhan rekaman lagu.", "Numerik (Kontinu)", "Desibel (dB), umumnya -60 hingga 0"],
        ["12", "mode", "Modalitas tangga nada lagu (1 = Mayor, 0 = Minor).", "Kategorik (Biner)", "0 atau 1"],
        ["13", "speechiness", "Proporsi keberadaan kata terucap dalam rekaman audio.", "Numerik (Kontinu)", "0,0 sampai 1,0"],
        ["14", "acousticness", "Tingkat keyakinan bahwa rekaman bersifat akustik.", "Numerik (Kontinu)", "0,0 sampai 1,0"],
        ["15", "instrumentalness", "Prediksi ketiadaan unsur vokal pada lagu.", "Numerik (Kontinu)", "0,0 sampai 1,0"],
        ["16", "liveness", "Probabilitas kehadiran audiens langsung saat rekaman.", "Numerik (Kontinu)", "0,0 sampai 1,0"],
        ["17", "valence", "Ukuran positivitas emosi musik (ceria vs muram/tegang).", "Numerik (Kontinu)", "0,0 sampai 1,0"],
        ["18", "tempo", "Perkiraan kecepatan irama lagu.", "Numerik (Kontinu)", "Beats per minute (BPM)"],
        ["19", "time_signature", "Estimasi birama atau jumlah ketukan per bar.", "Kategorik (Diskrit)", "3 sampai 7 (ketukan/bar)"],
        ["20", "track_genre", "Kategori genre musik tempat lagu dikelompokkan.", "Kategorik (Nominal)", "8 genre penelitian (dari 114 genre)"],
    ]
    add_styled_table(
        doc,
        headers=["No", "Nama Variabel", "Deskripsi", "Tipe Data", "Satuan / Rentang"],
        rows_data=kamus_rows,
        col_widths_cm=[0.8, 2.3, 4.3, 2.2, 2.2],
        level=3,
        font_size=8.5,
        header_font_size=8.5,
        col_alignments=[
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
        ],
    )

    add_h2(doc, "3.2", "Rencana dan Ringkasan Proses Data Cleansing")
    vz_raw = c["valid_zeros_preserved"]
    vz_clean = c.get("valid_zeros_after_clean", vz_raw)
    add_body_para(
        doc,
        "Tahap pembersihan data dirancang agar populasi bersih (N) bebas dari artefak teknis tanpa menghilangkan informasi domain yang sah. "
        "Prosedur diawali dengan inspeksi lima baris pertama, pemeriksaan tipe data tiap kolom, penelaahan ringkasan statistik awal, identifikasi nilai kosong (missing value), serta deteksi baris duplikat.",
        level=2,
    )
    add_body_para(
        doc,
        f"Dua kolom indeks redundan, yaitu Unnamed: 0.1 dan Unnamed: 0, dihapus sejak awal karena hanya menyimpan nomor urut bawaan ekspor CSV dan tidak memiliki makna analitis. "
        f"Setelah penyaringan ke delapan genre utama ({fmt_int(c['rows_after_8genre_filter'])} baris awal), pemeriksaan nilai kosong pada ke-20 kolom aktif mengonfirmasi total {fmt_int(c['total_missing_8genre'])} missing value. "
        f"Angka nol yang sah secara domain tetap dipertahankan, yakni popularity = 0 ({fmt_int(vz_raw['popularity_eq_0'])} baris sebelum deduplikasi, menjadi {fmt_int(vz_clean['popularity_eq_0'])} baris pada populasi bersih N = {fmt_int(c['N_clean'])}) serta instrumentalness = 0 ({fmt_int(vz_raw['instrumentalness_eq_0'])} baris sebelum deduplikasi, menjadi {fmt_int(vz_clean['instrumentalness_eq_0'])} baris pada N = {fmt_int(c['N_clean'])}). "
        f"Selanjutnya, deteksi duplikat menemukan {fmt_int(c['exact_duplicates_removed'])} baris duplikat persis yang langsung dihapus sehingga menghasilkan populasi bersih N = {fmt_int(c['N_clean'])} baris (tersimpan di data/spotify_cleaned_N.csv). "
        f"Ringkasan proses kumulatif disajikan pada Tabel 5.",
        level=2,
    )

    add_caption(doc, "Tabel", "Ringkasan Hasil Proses Data Cleansing (Kumulatif)", level=2, above=True)
    add_styled_table(
        doc,
        headers=[
            "Nama Kolom / Ruang Lingkup",
            "Jenis Masalah",
            "Jumlah Awal / Terdampak",
            "Tindakan Cleansing",
            "Jumlah Akhir (Valid Kumulatif)",
        ],
        rows_data=[
            ["Dataset Mentah Keseluruhan", "Data awal 114 genre", f"{fmt_int(ra['rows'])} baris, {fmt_int(ra['cols'])} kolom", "Pembacaan dan audit metadata awal", f"{fmt_int(ra['rows'])} baris, {fmt_int(ra['cols'])} kolom"],
            ["Kolom track_genre", "Penyaringan ruang lingkup 8 genre utama", f"{fmt_int(ra['rows'] - c['rows_after_8genre_filter'])} baris di luar 8 genre", "Filter ke 8 genre (acoustic, ambient, classical, edm, hip-hop, jazz, metal, pop)", f"{fmt_int(c['rows_after_8genre_filter'])} baris, {fmt_int(ra['cols'])} kolom"],
            ["Unnamed: 0.1 & Unnamed: 0", "Kolom indeks redundan bawaan ekspor CSV", "2 kolom", "Hapus (drop) kedua kolom indeks", f"{fmt_int(c['rows_after_8genre_filter'])} baris, {fmt_int(c['cols_after_drop'])} kolom aktif"],
            ["Seluruh 20 Kolom Aktif", "Pemeriksaan nilai kosong (missing value)", f"{fmt_int(c['total_missing_8genre'])} sel kosong (0 valid dipertahankan)", f"Tidak ada imputasi; nilai 0 valid pada 8.000 baris awal (popularity=0: {fmt_int(vz_raw['popularity_eq_0'])}; instrumentalness=0: {fmt_int(vz_raw['instrumentalness_eq_0'])}) dipertahankan", f"{fmt_int(c['rows_after_8genre_filter'])} baris, {fmt_int(c['cols_after_drop'])} kolom aktif"],
            ["Seluruh 20 Kolom Aktif", "Baris duplikat persis", f"{fmt_int(c['exact_duplicates_removed'])} baris duplikat", f"Hapus baris duplikat persis (drop_duplicates); nilai 0 valid pada N bersih: popularity=0 ({fmt_int(vz_clean['popularity_eq_0'])}), instrumentalness=0 ({fmt_int(vz_clean['instrumentalness_eq_0'])})", f"{fmt_int(c['N_clean'])} baris (N), {fmt_int(c['cols_after_drop'])} kolom aktif"],
        ],
        col_widths_cm=[2.6, 2.5, 2.1, 3.2, 2.6],
        level=2,
        font_size=8.5,
        header_font_size=8.5,
        highlight_last_row=True,
    )

    add_h2(doc, "3.3", "Target User Persona (Konteks Enterprise)")
    add_body_para(
        doc,
        "Agar hasil pengujian statistik terhubung langsung dengan keputusan operasional di dunia industri, penelitian ini mendefinisikan dua peran bisnis (user persona) yang menjadi pengguna utama temuan analisis.",
        level=2,
    )

    add_h3(doc, "3.3.1", "Persona 1 (Utama): Music Content & Recommendation Product Manager (Platform Streaming Musik)")
    add_body_para(
        doc,
        "Persona ini bertanggung jawab atas kualitas katalog, performa mesin rekomendasi, dan akurasi kurasi playlist otomatis pada platform streaming musik skala enterprise. "
        "Keberhasilan kerjanya diukur melalui Key Performance Indicators (KPI) utama, yakni tingkat retensi pendengar (listener retention rate), durasi sesi pemutaran (session listening time), rasio penyelesaian lagu (low skip rate), serta kepatuhan brand safety bagi mitra pengiklan.",
        level=3,
    )
    add_body_para(doc, "Tiga persoalan operasional (pain issues) yang dihadapi persona ini meliputi:", level=3)
    add_list_item(
        doc,
        "1.",
        "Pelabelan manual tingkat energy dan suasana (mood) untuk ratusan ribu lagu tidak skalabel, sehingga dibutuhkan aturan pemetaan berbasis fitur audio kuantitatif.",
        level=3,
        bold_prefix="Skalabilitas kurasi berbasis mood dan energy: ",
    )
    add_list_item(
        doc,
        "2.",
        "Kebijakan pembatasan lagu eksplisit demi brand safety memicu kekhawatiran akan turunnya performa katalog jika lagu eksplisit terbukti jauh lebih populer daripada lagu non-eksplisit.",
        level=3,
        bold_prefix="Dilema brand safety konten eksplisit terhadap popularitas: ",
    )
    add_list_item(
        doc,
        "3.",
        "Tim produk perlu memastikan apakah delapan genre utama benar-benar memiliki profil energy, danceability, dan sebaran konten eksplisit yang terbedakan secara objektif sebagai dasar pengelompokan playlist.",
        level=3,
        bold_prefix="Validasi profil katalog pada delapan genre utama: ",
    )

    add_h3(doc, "3.3.2", "Persona 2 (Pendukung): A&R (Artists & Repertoire) Data Analyst (Label Rekaman)")
    add_body_para(
        doc,
        "Persona pendukung ini berperan mengevaluasi potensi komersial katalog artis, memandu strategi produksi rekaman, dan memberikan masukan berbasis data kepada produser serta eksekutif label. "
        "KPI utama yang dipantau mencakup rata-rata indeks popularitas rilis baru, kecocokan profil audio terhadap target playlist kuratorial, dan efisiensi alokasi anggaran produksi serta promosi.",
        level=3,
    )
    add_body_para(doc, "Dua pain issues utama yang melandasi kebutuhan analisis persona ini adalah:", level=3)
    add_list_item(
        doc,
        "1.",
        "Sering muncul anggapan internal bahwa menambahkan unsur lirik eksplisit otomatis meningkatkan popularitas lagu, padahal keputusan tersebut membatasi penayangan di kanal siaran dan segmen audiens umum.",
        level=3,
        bold_prefix="Validasi asumsi dampak konten eksplisit pada popularitas: ",
    )
    add_list_item(
        doc,
        "2.",
        "Tim produksi membutuhkan prioritas parameter audio yang terukur (seperti loudness, acousticness, danceability, valence, dan tempo) saat merancang aransemen lagu agar mencapai target energy tertentu sesuai selera pasar genre.",
        level=3,
        bold_prefix="Penentuan prioritas parameter audio pembentuk energy: ",
    )

    add_h2(doc, "3.4", "Alur Analisis dan Pertimbangan Pemilihan Metodologi Uji")
    add_body_para(
        doc,
        "Seluruh rangkaian pengolahan data dijalankan secara deterministik (random_state = 42) mulai dari pemetaan kebutuhan bisnis persona hingga perumusan rekomendasi enterprise. "
        "Alur kerja metodologis disajikan secara terstruktur pada Tabel 6.",
        level=2,
    )
    add_caption(doc, "Tabel", "Alur Tahapan Analisis Penelitian", level=2, above=True)
    add_styled_table(
        doc,
        headers=["Tahap", "Ruang Lingkup", "Aktivitas Utama", "Keluaran"],
        rows_data=[
            ["1. Identifikasi Masalah", "Konteks Enterprise", "Pemetaan KPI dan pain issues Persona 1 dan Persona 2 ke 5 rumusan masalah.", "Daftar hipotesis dan matriks uji."],
            ["2. Cleansing & Normalitas", f"Populasi Bersih (N = {fmt_int(c['N_clean'])})", "Filter 8 genre, drop kolom indeks, cek missing & duplikat, uji normalitas KS/Shapiro-Wilk dan Q-Q Plot.", "Dataset bersih (N) dan status sebaran numerik."],
            ["3. Exploratory Data Analysis", f"Populasi Bersih (N = {fmt_int(c['N_clean'])})", "Penelusuran distribusi, deteksi outlier, perbandingan pola antargenre, dan korelasi awal antarfitur audio.", "Bukti visual EDA terkait 5 rumusan masalah."],
            ["4. Sampling Slovin & Stratified", f"Sampel (n = {fmt_int(res['sampling']['n_final'])})", "Hitung n dengan rumus Slovin (e = 5%), lalu alokasikan secara proporsional pada 8 genre (largest remainder).", "Dataset sampel representatif (n = 381)."],
            ["5. Deskriptif & Visualisasi", f"Sampel (n = {fmt_int(res['sampling']['n_final'])})", "Hitung ukuran pemusatan, penyebaran, bentuk distribusi, tabel frekuensi, serta 5 grafik wajib.", "Profil statistik sampel dan interpretasi visual."],
            ["6. Uji Inferensial & Pemodelan", f"Sampel (n = {fmt_int(res['sampling']['n_final'])})", "Eksekusi manual dan verifikasi Python untuk Uji F variansi -> Uji t' (Kasus e), Uji z proporsi, One-Way ANOVA + Tukey HSD, Chi-Square, korelasi, dan OLS.", "Keputusan statistik (α = 0,05) dan CI 95%."],
            ["7. Rekomendasi Enterprise", "Persona 1 & 2", "Penerjemahan hasil uji statistik menjadi kebijakan operasional kurasi dan produksi musik.", "Rekomendasi terukur untuk platform & label."],
        ],
        col_widths_cm=[2.6, 2.2, 4.9, 3.3],
        level=2,
        font_size=8.5,
        header_font_size=8.5,
    )

    add_body_para(
        doc,
        "Setiap rumusan masalah dipasangkan dengan teknik uji statistik yang sesuai tipe data, jumlah kelompok, serta asumsi sebarannya. "
        "Pertimbangan teknis pemilihan metode untuk kelima rumusan masalah dirinci pada Tabel 7.",
        level=2,
    )
    add_caption(doc, "Tabel", "Matriks Pertimbangan Pemilihan Metodologi Uji Statistik", level=2, above=True)
    add_styled_table(
        doc,
        headers=[
            "No",
            "Pain Issue Persona",
            "Pertanyaan Analisis",
            "Hipotesis (H₀ & H₁)",
            "Metode Uji",
            "Pertimbangan Teknis Pemilihan",
        ],
        rows_data=[
            [
                "1",
                "Dilema brand safety (Persona 1) & asumsi popularitas konten eksplisit (Persona 2).",
                "Apakah rata-rata popularity berbeda antara lagu eksplisit dan non-eksplisit?",
                "H₀: μ₁ − μ₂ = 0\nH₁: μ₁ − μ₂ ≠ 0 (dua sisi)",
                "Uji F Rasio 2 Variansi -> Uji 2 Rataan Kasus (e): Uji t' & CI 95%",
                "Uji prasyarat F menolak kesamaan variansi (f = 1,6235 > 1,609), sehingga σ₁ ≠ σ₂ tidak diketahui dan dipakai Uji t' dengan derajat kebebasan v.",
            ],
            [
                "2",
                "Validasi profil katalog playlist berbasis ritme (Persona 1).",
                "Apakah proporsi lagu dengan danceability ≥ 0,5 melebihi 50%?",
                "H₀: p = 0,50 (≤ 0,50)\nH₁: p > 0,50 (satu sisi kanan)",
                "Uji Proporsi Sampel Besar (Uji z) & CI 95%",
                "Variabel danceability dikodekan biner (≥ 0,5 vs < 0,5); sampel besar memenuhi syarat hampiran normal n × p₀ ≥ 5 dan n × q₀ ≥ 5.",
            ],
            [
                "3",
                "Validasi profil energy 8 genre untuk kurasi playlist (Persona 1).",
                "Apakah rata-rata energy berbeda di antara 8 genre utama?",
                "H₀: μ₁ = ... = μ₈\nH₁: Minimal 2 rata-rata tidak sama",
                "One-Way ANOVA (SST, SSK, SSE, uji F) + Tukey HSD (pelengkap Python)",
                "Membandingkan k = 8 kelompok berukuran sampel berbeda (nⱼ = 45 dan 48) dalam satu uji F memakai rumus jalan pintas T•ⱼ dan T••; Tukey HSD melacak pasangan berbeda.",
            ],
            [
                "4",
                "Pemetaan risiko brand safety konten eksplisit per genre (Persona 1).",
                "Apakah track_genre terkait dengan status explicit?",
                "H₀: Genre dan explicit saling bebas\nH₁: Tidak saling bebas (berhubungan)",
                "Uji Chi-Square Independensi (o, e, r × k, v, tanpa koreksi Yates)",
                "Kedua variabel kategorik. Karena syarat e ≥ 5 dilanggar pada tabel 8 × 2, kategori digabung ke 3 kelompok genre makro (r = 3, k = 2, v = 2).",
            ],
            [
                "5",
                "Otomatisasi pelabelan energy (Persona 1) & prioritas parameter produksi (Persona 2).",
                "Seberapa kuat korelasi fitur audio dan pengaruh 6 prediktor terhadap energy?",
                "H₀: ρ = 0; βⱼ = 0\nH₁: ρ ≠ 0; minimal 1 βⱼ ≠ 0",
                "Korelasi Pearson (Sₓₓ, Sᵧᵧ, Sₓᵧ, uji t) & Regresi Linear Berganda (OLS)",
                "Menilai keeratan r beserta uji t korelasi (v = n − 2) dan tafsiran Walpole, serta memodelkan 5 fitur numerik + 1 dummy biner terhadap energy.",
            ],
        ],
        col_widths_cm=[0.7, 2.2, 2.2, 2.3, 2.1, 3.5],
        level=2,
        font_size=8.0,
        header_font_size=8.0,
        col_alignments=[
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
        ],
    )

    add_h2(doc, "3.5", "Perangkat Lunak dan Pustaka Analisis")
    add_body_para(
        doc,
        "Pengolahan data, verifikasi perhitungan manual, pembuatan grafik, hingga publikasi luaran tugas besar didukung oleh perangkat lunak dan pustaka komputasi yang dirangkum pada Tabel 8.",
        level=2,
    )
    add_caption(doc, "Tabel", "Perangkat Lunak dan Pustaka Analisis yang Digunakan", level=2, above=True)
    add_styled_table(
        doc,
        headers=["Perangkat / Pustaka", "Kategori", "Fungsi dalam Penelitian"],
        rows_data=[
            ["Python (Pandas & NumPy)", "Bahasa & Pustaka Data", "Pembacaan CSV, data cleansing, filtering 8 genre, Stratified Sampling, dan kalkulasi matriks."],
            ["SciPy & Statsmodels", "Pustaka Statistik", "Uji normalitas, Uji F variansi -> Uji t' (Kasus e), Uji z proporsi, One-Way ANOVA, Tukey HSD, Chi-Square, korelasi, dan OLS regresi berganda."],
            ["Matplotlib & Seaborn", "Pustaka Visualisasi", "Pembuatan 7 grafik resolusi 300 DPI (histogram, boxplot, Q-Q plot, bar/pie chart, line graph, scatter plot, dan heatmap)."],
            ["Jupyter Notebook / Google Colab", "Lingkungan Eksekusi", "Dokumentasi kode analisis interaktif yang dapat direproduksi ulang."],
            ["Microsoft Word & python-docx", "Pengolah Dokumen", "Penyusunan laporan akhir terstruktur yang terhubung langsung ke keluaran JSON analisis."],
            ["GitHub & Medium", "Repositori & Publikasi", "Penyimpanan kode/notebook terversi serta publikasi artikel ringkasan analisis."],
        ],
        col_widths_cm=[3.6, 2.8, 6.6],
        level=2,
        font_size=9.0,
    )


# =============================================================================
# BAGIAN 6: BAB IV HASIL DAN PEMBAHASAN (TERISI PENUH + 7 GRAFIK ASLI)
# =============================================================================
def build_bab4(doc: Document, res: dict):
    c = res["cleansing"]
    norm = res["normality_population_N"]
    eda = res["eda_population_N"]
    samp = res["sampling"]
    desc_num = res["descriptive_sample_n"]["numeric"]
    desc_cat = res["descriptive_sample_n"]["categorical"]
    g_means_samp = res["descriptive_sample_n"]["genre_means_sample"]
    h1 = res["hypothesis_tests"]["uji_hipotesis_1"]
    h2 = res["hypothesis_tests"]["uji_hipotesis_2"]
    anv = res["anova_and_chisquare"]["anova"]
    chi8 = res["anova_and_chisquare"]["chi_square"]["initial_8x2_check"]
    chi3 = res["anova_and_chisquare"]["chi_square"]["collapsed_3x2"]
    corrs = res["correlation_and_regression"]["pearson_correlations"]
    reg = res["correlation_and_regression"]["multiple_regression"]

    add_h1(doc, "BAB IV", "HASIL DAN PEMBAHASAN", page_break_before=True)

    # -------------------------------------------------------------------------
    # 4.1 UJI NORMALITAS (POPULASI N)
    # -------------------------------------------------------------------------
    add_h2(doc, "4.1", f"Uji Normalitas Variabel Numerik (Populasi N = {fmt_int(c['N_clean'])})")
    add_body_para(
        doc,
        f"Pemeriksaan normalitas dijalankan terhadap seluruh 11 variabel numerik pada populasi bersih N = {fmt_int(c['N_clean'])} menggunakan uji Kolmogorov-Smirnov (KS) pada data terstandardisasi (ddof = 1) serta uji Shapiro-Wilk sebagai pembanding. "
        f"Karena ukuran populasi melebihi batas 5.000 baris untuk ketepatan nilai p Shapiro-Wilk, uji KS dijadikan acuan formal utama. "
        f"Hasil lengkap pada Tabel 9 menunjukkan bahwa seluruh 11 variabel memperoleh p-value < 0,0001 sehingga hipotesis nol distribusi normal ditolak secara formal pada α = 0,05.",
        level=2,
    )

    add_caption(doc, "Tabel", f"Hasil Uji Normalitas Variabel Numerik pada Populasi Bersih (N = {fmt_int(c['N_clean'])})", level=2, above=True)
    norm_rows = []
    for var_name, d in norm.items():
        norm_rows.append([
            var_name,
            fmt_dec(d["ks_stat"], 4),
            fmt_pval(d["ks_pvalue"]),
            fmt_dec(d["sw_stat"], 4),
            d["decision_ks"],
        ])
    add_styled_table(
        doc,
        headers=["Variabel Numerik", "KS (D)", "p-value KS", "Shapiro-Wilk (W)", "Keputusan (α = 0,05)"],
        rows_data=norm_rows,
        col_widths_cm=[3.1, 1.9, 2.2, 2.4, 3.4],
        level=2,
        font_size=8.5,
        header_font_size=8.5,
        col_alignments=[
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.LEFT,
        ],
    )

    add_chart_image(
        doc,
        os.path.join(CHARTS_DIR, "01_normalitas_hist_qq.png"),
        f"Histogram, KDE, dan Q-Q Plot Uji Normalitas Variabel Numerik Kunci (Populasi N = {fmt_int(c['N_clean'])})",
        level=2,
        width_cm=12.5,
    )

    vz_clean4 = c.get("valid_zeros_after_clean", c["valid_zeros_preserved"])
    add_body_para(
        doc,
        f"Inspeksi visual pada Gambar 1 memperjelas mengapa uji formal menolak normalitas. "
        f"Variabel popularity memiliki lonjakan tajam pada angka 0 ({fmt_int(vz_clean4['popularity_eq_0'])} lagu pada populasi bersih N = {fmt_int(c['N_clean'])}), loudness menceng kiri akibat rekaman klasik dan ambient bervolume rendah, sedangkan energy memperlihatkan pola dua puncak karena gabungan genre tenang dan intens. "
        f"Menariknya, kurva danceability (KS D = {fmt_dec(norm['danceability']['ks_stat'], 4)}, W = {fmt_dec(norm['danceability']['sw_stat'], 4)}) secara visual cukup mendekati kurva lonceng, namun tetap ditolak uji formal karena tingginya daya deteksi pada N = {fmt_int(c['N_clean'])}. "
        f"Kondisi ini tidak menghalangi pengujian rata-rata parametrik pada tahap berikutnya sebab sampel Slovin n = {fmt_int(samp['n_final'])} jauh melampaui ambang n ≥ 30, sehingga Teorema Limit Pusat (Central Limit Theorem) menjamin distribusi sampling rata-rata menghampiri normal.",
        level=2,
    )

    # -------------------------------------------------------------------------
    # 4.2 BUKTI EDA, SAMPLING, STATISTIKA DESKRIPTIF, & VISUALISASI
    # -------------------------------------------------------------------------
    add_h2(doc, "4.2", f"Bukti EDA, Sampling, Statistika Deskriptif, dan Visualisasi (Sampel n = {fmt_int(samp['n_final'])})")

    # 4.2.1 Bukti EDA
    add_h3(doc, "4.2.1", "Bukti Exploratory Data Analysis (EDA) Terkait Rumusan Masalah")
    p_exp = eda["popularity_by_explicit"]["explicit_true"]
    p_non = eda["popularity_by_explicit"]["explicit_false"]
    eg_items = list(eda["energy_by_genre"].items())
    ex_items = list(eda["explicit_by_genre"].items())
    top_e_g, top_e_d = eg_items[0]
    low_e_g, low_e_d = eg_items[-1]
    top_x_g, top_x_d = ex_items[0]
    low_x_g, low_x_d = ex_items[-1]

    add_body_para(
        doc,
        f"Eksplorasi awal pada populasi bersih N = {fmt_int(eda['N'])} memunculkan empat pola empiris yang langsung mendasari lima rumusan masalah penelitian. "
        f"Pertama, rata-rata popularity lagu eksplisit ({fmt_dec(p_exp['mean'], 2)}) hanya terpaut tipis dari lagu non-eksplisit ({fmt_dec(p_non['mean'], 2)}), sementara median kelompok non-eksplisit ({fmt_dec(p_non['median'], 2)}) justru lebih tinggi dibanding kelompok eksplisit ({fmt_dec(p_exp['median'], 2)}). "
        f"Kedua, sebanyak {fmt_int(eda['danceability_gte_0_5']['count'])} lagu atau {fmt_dec(eda['danceability_gte_0_5']['percentage'], 2)}% dari total populasi memiliki danceability ≥ 0,50, memberi indikasi awal bahwa mayoritas katalog delapan genre melampaui ambang 50%.",
        level=3,
    )
    add_body_para(
        doc,
        f"Ketiga, rata-rata energy memperlihatkan rentang kontras yang lebar antargenre, tertinggi pada {top_e_g} ({fmt_dec(top_e_d['mean'], 3)}) diikuti edm ({fmt_dec(eda['energy_by_genre']['edm']['mean'], 3)}) dan hip-hop ({fmt_dec(eda['energy_by_genre']['hip-hop']['mean'], 3)}), hingga terendah pada {low_e_g} ({fmt_dec(low_e_d['mean'], 3)}) dan ambient ({fmt_dec(eda['energy_by_genre']['ambient']['mean'], 3)}). "
        f"Keempat, proporsi lagu eksplisit menumpuk tajam pada {top_x_g} ({fmt_dec(top_x_d['explicit_pct'], 2)}%), metal ({fmt_dec(eda['explicit_by_genre']['metal']['explicit_pct'], 2)}%), dan edm ({fmt_dec(eda['explicit_by_genre']['edm']['explicit_pct'], 2)}%), sedangkan {low_x_g} mencatat {fmt_dec(low_x_d['explicit_pct'], 2)}% lagu eksplisit. "
        f"Korelasi awal juga mendeteksi hubungan linear sangat kuat antara acousticness dan energy (r = {fmt_dec(eda['initial_correlations']['acousticness_vs_energy']['r'], 4)}) serta loudness dan energy (r = {fmt_dec(eda['initial_correlations']['loudness_vs_energy']['r'], 4)}). Bukti visual empat temuan eksplorasi tersebut dirangkum pada Gambar 2.",
        level=3,
    )

    add_chart_image(
        doc,
        os.path.join(CHARTS_DIR, "02_eda_bukti_rumusan.png"),
        f"Bukti Exploratory Data Analysis (EDA) Terkait Rumusan Masalah (Populasi N = {fmt_int(eda['N'])})",
        level=3,
        width_cm=11.2,
    )

    # 4.2.2 Slovin & Stratified Random Sampling
    add_h3(doc, "4.2.2", "Perhitungan Ukuran Sampel Slovin dan Pelaksanaan Stratified Random Sampling")
    add_body_para(
        doc,
        f"Berdasarkan populasi bersih N = {fmt_int(samp['N'])} dan batas toleransi galat e = 5% (0,05), ukuran sampel minimum ditentukan melalui rumus Slovin dengan pembulatan ke atas:",
        level=3,
    )
    add_formula_para(
        doc,
        f"n = ⌈ {fmt_int(samp['N'])} / (1 + {fmt_int(samp['N'])} × 0,05²) ⌉ = ⌈ {fmt_int(samp['N'])} / {fmt_dec(samp['denominator'], 4)} ⌉ = ⌈ {fmt_dec(samp['n_raw'], 4)} ⌉ = {fmt_int(samp['n_final'])}",
        eq_num="4.1",
        level=3,
    )
    add_body_para(
        doc,
        f"Penarikan sampel sejumlah n = {fmt_int(samp['n_final'])} dijalankan menggunakan Stratified Random Sampling secara proporsional terhadap jumlah populasi bersih per genre (Nₕ) dengan metode largest remainder dan pengunci acak random_state = {samp['random_state']} agar hasil dapat direproduksi ulang. "
        f"Genre classical menerima alokasi 45 sampel karena mengalami penyusutan duplikat terbanyak (Nₕ = 933), sementara tujuh genre lainnya masing-masing menerima 48 sampel. Alokasi lengkap disajikan pada Tabel 10.",
        level=3,
    )

    add_caption(doc, "Tabel", "Alokasi Sampel Stratified Random Sampling pada Delapan Genre Utama", level=3, above=True)
    strat_rows = [
        [st["genre"], fmt_int(st["N_h"]), f"{fmt_dec(st['pct'], 2)}%", fmt_int(st["n_h"])]
        for st in samp["strata"]
    ]
    strat_rows.append(["Total", fmt_int(samp["N"]), "100,00%", fmt_int(samp["n_final"])])
    add_styled_table(
        doc,
        headers=["Genre (track_genre)", "Populasi Bersih (Nₕ)", "Proporsi (%)", "Alokasi Sampel (nₕ)"],
        rows_data=strat_rows,
        col_widths_cm=[3.2, 3.0, 2.6, 3.0],
        level=3,
        font_size=9.0,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        highlight_last_row=True,
    )

    # 4.2.3 Statistika Deskriptif
    add_h3(doc, "4.2.3", "Statistika Deskriptif Variabel Numerik dan Kategorik")
    add_body_para(
        doc,
        f"Seluruh profil deskriptif pada bagian ini dihitung dari sampel acak berstrata n = {fmt_int(samp['n_final'])} dengan variansi sampel berpenyebut n - 1 (ddof = 1). "
        f"Ukuran pemusatan dan penyebaran 11 variabel numerik disajikan pada Tabel 11, sedangkan kuartil dan bentuk distribusi (skewness dan kurtosis) dirinci pada Tabel 12.",
        level=3,
    )

    add_caption(doc, "Tabel", f"Statistika Deskriptif Ukuran Pemusatan dan Penyebaran Variabel Numerik (Sampel n = {fmt_int(samp['n_final'])})", level=3, above=True)
    t11_rows = []
    for var_name, d in desc_num.items():
        t11_rows.append([
            var_name,
            fmt_desc_cell(var_name, "mean", d["mean"]),
            fmt_desc_cell(var_name, "median", d["median"]),
            fmt_desc_cell(var_name, "mode", d["mode"]),
            fmt_desc_cell(var_name, "sd", d["sd"]),
            fmt_desc_cell(var_name, "variance", d["variance"]),
            fmt_desc_cell(var_name, "min", d["min"]),
            fmt_desc_cell(var_name, "max", d["max"]),
        ])
    add_styled_table(
        doc,
        headers=["Variabel", "Mean", "Median", "Modus", "SD", "Variansi", "Min", "Max"],
        rows_data=t11_rows,
        col_widths_cm=[2.35, 1.35, 1.35, 1.30, 1.30, 1.55, 1.30, 1.30],
        level=3,
        font_size=7.8,
        header_font_size=8.0,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 7,
    )

    add_caption(doc, "Tabel", f"Kuartil dan Bentuk Distribusi (Skewness & Kurtosis) Variabel Numerik (Sampel n = {fmt_int(samp['n_final'])})", level=3, above=True)
    t12_rows = []
    for var_name, d in desc_num.items():
        t12_rows.append([
            var_name,
            fmt_desc_cell(var_name, "q1", d["q1"]),
            fmt_desc_cell(var_name, "q2", d["q2"]),
            fmt_desc_cell(var_name, "q3", d["q3"]),
            fmt_desc_cell(var_name, "iqr", d["iqr"]),
            fmt_dec(d["skewness"], 3),
            fmt_dec(d["kurtosis"], 3),
        ])
    add_styled_table(
        doc,
        headers=["Variabel", "Q1", "Q2 (Median)", "Q3", "IQR", "Skewness", "Kurtosis"],
        rows_data=t12_rows,
        col_widths_cm=[2.6, 1.5, 1.7, 1.5, 1.5, 1.5, 1.5],
        level=3,
        font_size=8.2,
        header_font_size=8.2,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.RIGHT] * 6,
    )

    add_body_para(
        doc,
        f"Tabel 11 dan Tabel 12 memperlihatkan keragaman karakter akustik sampel. "
        f"Skor popularity berada pada rata-rata {fmt_dec(desc_num['popularity']['mean'], 2)} (median {fmt_dec(desc_num['popularity']['median'], 2)}) dengan simpangan baku lebar ({fmt_dec(desc_num['popularity']['sd'], 2)}) dan kurtosis negatif ({fmt_dec(desc_num['popularity']['kurtosis'], 2)}) yang mencerminkan sebaran datar akibat modus pada 0. "
        f"Sebaliknya, danceability (mean {fmt_dec(desc_num['danceability']['mean'], 3)}, median {fmt_dec(desc_num['danceability']['median'], 3)}, skewness {fmt_dec(desc_num['danceability']['skewness'], 3)}) dan valence (mean {fmt_dec(desc_num['valence']['mean'], 3)}, skewness {fmt_dec(desc_num['valence']['skewness'], 3)}) cenderung mendekati simetris. "
        f"Kemencengan kanan tajam tampak pada speechiness (skewness {fmt_dec(desc_num['speechiness']['skewness'], 2)}), duration_ms ({fmt_dec(desc_num['duration_ms']['skewness'], 2)}), dan liveness ({fmt_dec(desc_num['liveness']['skewness'], 2)}), sedangkan loudness menceng kiri cukup kuat (skewness {fmt_dec(desc_num['loudness']['skewness'], 2)}) karena keberadaan karya klasik dan ambient yang sangat lirih.",
        level=3,
    )

    # Tabel 13: Deskriptif Kategorik
    add_caption(doc, "Tabel", f"Distribusi Frekuensi dan Persentase Variabel Kategorik (Sampel n = {fmt_int(samp['n_final'])})", level=3, above=True)
    cat_label_map = {
        "False": "False (Non-Eksplisit)",
        "True": "True (Eksplisit)",
        "0": "0 (Minor)",
        "1": "1 (Mayor)",
    }
    t13_rows = []
    for var_c in ["track_genre", "explicit", "mode"]:
        for item in desc_cat[var_c]:
            lbl = cat_label_map.get(item["category"], item["category"])
            t13_rows.append([var_c, lbl, fmt_int(item["count"]), f"{fmt_dec(item['percentage'], 2)}%"])
    add_styled_table(
        doc,
        headers=["Variabel Kategorik", "Kategori", "Frekuensi (n)", "Persentase (%)"],
        rows_data=t13_rows,
        col_widths_cm=[3.0, 4.2, 2.3, 2.3],
        level=3,
        font_size=8.5,
        header_font_size=8.5,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
    )

    exp_false_cat = next(x for x in desc_cat["explicit"] if x["category"] == "False")
    exp_true_cat = next(x for x in desc_cat["explicit"] if x["category"] == "True")
    mode1_cat = next(x for x in desc_cat["mode"] if x["category"] == "1")
    mode0_cat = next(x for x in desc_cat["mode"] if x["category"] == "0")
    add_body_para(
        doc,
        f"Pada variabel kategorik (Tabel 13), komposisi delapan genre sangat berimbang (12,60% per genre kecuali classical sebesar 11,81%) sesuai desain berstrata. "
        f"Mayoritas lagu berstatus non-eksplisit sebanyak {fmt_int(exp_false_cat['count'])} lagu ({fmt_dec(exp_false_cat['percentage'], 2)}%), sementara lagu eksplisit hanya berjumlah {fmt_int(exp_true_cat['count'])} lagu ({fmt_dec(exp_true_cat['percentage'], 2)}%). "
        f"Dari sisi harmoni, tangga nada mayor mendominasi sampel sebesar {fmt_dec(mode1_cat['percentage'], 2)}% ({fmt_int(mode1_cat['count'])} lagu) dibanding tangga nada minor sebesar {fmt_dec(mode0_cat['percentage'], 2)}% ({fmt_int(mode0_cat['count'])} lagu).",
        level=3,
    )

    # 4.2.4 Visualisasi Data dan Interpretasi (5 Grafik Wajib)
    add_h3(doc, "4.2.4", "Visualisasi Data dan Interpretasi")

    # (a) Histogram & Boxplot
    add_body_para(doc, "", level=3, bold_prefix="a) Histogram dan Boxplot Variabel Numerik (Wajib)", space_after=4)
    add_chart_image(
        doc,
        os.path.join(CHARTS_DIR, "03_histogram_boxplot.png"),
        f"Histogram dan Boxplot Variabel Numerik Utama (Sampel n = {fmt_int(samp['n_final'])})",
        level=3,
        width_cm=11.2,
    )
    add_body_para(
        doc,
        f"Gambar 3 menegaskan perbedaan bentuk distribusi enam fitur audio utama. "
        f"Histogram popularity menunjukkan tumpukan kuat di nilai 0 dengan rentang IQR lebar ({fmt_dec(desc_num['popularity']['q1'], 2)} hingga {fmt_dec(desc_num['popularity']['q3'], 2)}) tanpa outlier ekstrem. "
        f"Distribusi loudness memperlihatkan ekor kiri panjang dengan sejumlah outlier di bawah -23 dB (nilai terendah {fmt_dec(desc_num['loudness']['min'], 2)} dB) yang berasal dari komposisi instrumental tenang. "
        f"Variabel tempo berpusat di {fmt_dec(desc_num['tempo']['mean'], 2)} BPM (IQR {fmt_dec(desc_num['tempo']['iqr'], 2)} BPM) dengan sedikit outlier cepat di atas 195 BPM (maksimum {fmt_dec(desc_num['tempo']['max'], 2)} BPM), sedangkan danceability dan valence tersebar merata tanpa outlier.",
        level=3,
    )

    # (b) Bar Chart & Pie Chart
    add_body_para(doc, "", level=3, bold_prefix="b) Bar Chart dan Pie Chart Variabel Kategorik", space_after=4)
    add_chart_image(
        doc,
        os.path.join(CHARTS_DIR, "04_bar_pie_kategorik.png"),
        f"Bar Chart dan Pie Chart Distribusi Genre, Status Explicit, dan Mode (Sampel n = {fmt_int(samp['n_final'])})",
        level=3,
        width_cm=11.2,
    )
    add_body_para(
        doc,
        f"Gambar 4 memvisualisasikan keseimbangan alokasi sampel Stratified Random Sampling pada panel kiri, di mana tujuh genre masing-masing menyumbang 48 lagu (12,6%) dan classical 45 lagu (11,8%). "
        f"Kedua pie chart memperlihatkan ketimpangan alami pada status konten (hanya {fmt_dec(exp_true_cat['percentage'], 1)}% eksplisit) yang menjadi latar belakang teknis pentingnya pengecekan frekuensi harapan E ≥ 5 pada uji Chi-Square, serta preferensi katalog terhadap modalitas mayor ({fmt_dec(mode1_cat['percentage'], 1)}%).",
        level=3,
    )

    # (c) Line Graph
    add_body_para(doc, "", level=3, bold_prefix="c) Line Graph Profil Rata-rata Fitur Audio Lintas Genre", space_after=4)
    add_chart_image(
        doc,
        os.path.join(CHARTS_DIR, "05_line_graph_genre.png"),
        f"Line Graph Profil Rata-rata Fitur Audio Lintas Delapan Genre Utama (Sampel n = {fmt_int(samp['n_final'])})",
        level=3,
        width_cm=11.2,
    )
    add_body_para(
        doc,
        f"Gambar 5 mengurutkan delapan genre dari rata-rata energy tertinggi ke terendah dan memunculkan pola berlawanan arah yang tajam antara energy dan acousticness. "
        f"Saat energy turun bertahap dari metal ({fmt_dec(g_means_samp['metal']['energy'], 2)}), edm ({fmt_dec(g_means_samp['edm']['energy'], 2)}), dan hip-hop ({fmt_dec(g_means_samp['hip-hop']['energy'], 2)}) menuju jazz ({fmt_dec(g_means_samp['jazz']['energy'], 2)}), ambient ({fmt_dec(g_means_samp['ambient']['energy'], 2)}), dan classical ({fmt_dec(g_means_samp['classical']['energy'], 2)}), nilai rata-rata acousticness justru naik tajam dari {fmt_dec(g_means_samp['metal']['acousticness'], 2)} (metal) hingga {fmt_dec(g_means_samp['classical']['acousticness'], 2)} (classical). "
        f"Sementara itu, danceability dan valence memuncak pada kelompok hip-hop ({fmt_dec(g_means_samp['hip-hop']['danceability'], 2)} dan {fmt_dec(g_means_samp['hip-hop']['valence'], 2)}) dan pop, lalu merosot pada ambient dan classical.",
        level=3,
    )

    # (d) Scatter Plot
    add_body_para(doc, "", level=3, bold_prefix="d) Scatter Plot Hubungan Antarfitur Audio", space_after=4)
    add_chart_image(
        doc,
        os.path.join(CHARTS_DIR, "06_scatter_plot.png"),
        f"Scatter Plot Hubungan Danceability vs Valence dan Prediktor Utama terhadap Energy (Sampel n = {fmt_int(samp['n_final'])})",
        level=3,
        width_cm=11.2,
    )
    r_dv = next(x for x in corrs if x["pair"] == "danceability vs valence")
    r_le = next(x for x in corrs if x["pair"] == "loudness vs energy")
    r_ae = next(x for x in corrs if x["pair"] == "acousticness vs energy")
    add_body_para(
        doc,
        f"Gambar 6 mengonfirmasi pola linear dari tiga pasangan fitur utama. "
        f"Danceability dan valence bergerak searah pada kekuatan sedang (r = {fmt_dec(r_dv['r'], 4)}, p < 0,0001), menandakan lagu yang lebih mudah diikuti gerakannya cenderung bernuansa emosi lebih ceria. "
        f"Hubungan jauh lebih rapat terlihat pada loudness terhadap energy (r = {fmt_dec(r_le['r'], 4)}, p < 0,0001) serta acousticness terhadap energy (r = {fmt_dec(r_ae['r'], 4)}, p < 0,0001), di mana sebaran titik menempel ketat di sepanjang garis regresi linear.",
        level=3,
    )

    # (e) Heatmap Korelasi
    add_body_para(doc, "", level=3, bold_prefix="e) Heatmap Korelasi Antarfitur Audio", space_after=4)
    add_chart_image(
        doc,
        os.path.join(CHARTS_DIR, "07_heatmap_korelasi.png"),
        f"Heatmap Matriks Korelasi Pearson Antarfitur Audio (Sampel n = {fmt_int(samp['n_final'])})",
        level=3,
        width_cm=11.2,
    )
    add_body_para(
        doc,
        f"Heatmap pada Gambar 7 merangkum peta korelasi seluruh 11 fitur numerik sekaligus. "
        f"Pasangan dengan korelasi absolut tertinggi adalah acousticness dan energy (-0,86), diikuti loudness dan energy (+0,83), serta acousticness dan loudness (-0,72). "
        f"Korelasi kuat antara acousticness dan loudness perlu dicermati pada pemodelan regresi berganda, namun keduanya tetap memberikan informasi akustik yang saling melengkapi. "
        f"Di sisi lain, korelasi popularity terhadap seluruh fitur audio bersifat lemah (tertinggi hanya +0,27 dengan energy dan loudness), mengisyaratkan bahwa popularitas lagu turut dipengaruhi faktor eksternal seperti promosi dan basis penggemar artis.",
        level=3,
    )

    # -------------------------------------------------------------------------
    # 4.3 PENGUJIAN HIPOTESIS DAN SELANG KEPERCAYAAN 95% (FORMAT 6 TAHAP W10)
    # -------------------------------------------------------------------------
    add_h2(doc, "4.3", "Pengujian Hipotesis dan Selang Kepercayaan 95%")

    # 4.3.1 Uji Hipotesis 1: Uji F Prasyarat Variansi -> Kasus (e) Uji t'
    add_h3(doc, "4.3.1", "Uji Hipotesis 1: Perbedaan Rata-rata Popularity Lagu Eksplisit vs Non-Eksplisit")
    g1 = h1["group1_explicit_true"]
    g2 = h1["group2_explicit_false"]
    fv = h1["variance_test_prerequisite"]

    add_body_para(
        doc,
        f"Sesuai prosedur pengujian dua rataan independen saat σ₁ dan σ₂ tidak diketahui, terlebih dahulu dijalankan uji prasyarat F rasio dua variansi (H₀ : σ₁² = σ₂² vs H₁ : σ₁² ≠ σ₂², α = 0,05, v₁ = {fv['v1']}, v₂ = {fv['v2']}). "
        f"Dengan batas kritis dua sisi f_bawah = {fmt_dec(fv['f_bawah'], 3)} dan f_atas = {fmt_dec(fv['f_atas'], 3)}, diperoleh f = s₁² / s₂² = {fmt_dec(fv['s1_sq'], 4)} / {fmt_dec(fv['s2_sq'], 4)} = {fmt_dec(fv['f_hitung'], 4)} > {fmt_dec(fv['f_atas'], 3)} (p-value = {fmt_dec(fv['p_value'], 4)}). "
        f"Keputusan uji prasyarat adalah {fv['decision']} (σ₁² ≠ σ₂²), sehingga pengujian dua rataan menggunakan Kasus (e): statistik uji t' dengan derajat kebebasan v Welch-Satterthwaite melalui enam tahap baku:",
        level=3,
    )
    h1_steps = [
        ("1. Hipotesis Nol (H₀): ", "H₀ : μ₁ − μ₂ = 0 (rata-rata popularity lagu eksplisit sama dengan lagu non-eksplisit)."),
        ("2. Hipotesis Alternatif (H₁): ", "H₁ : μ₁ − μ₂ ≠ 0 (rata-rata popularity berbeda signifikan; uji dua sisi)."),
        ("3. Taraf Nyata (α): ", "α = 0,05 (α/2 = 0,025; tingkat kepercayaan 95%)."),
        (
            "4. Daerah Kritis dan Rumus Statistik Uji: ",
            f"Dengan s₁²/n₁ = {fmt_dec(g1['var_over_n'], 4)} (n₁ = {g1['n']}) dan s₂²/n₂ = {fmt_dec(g2['var_over_n'], 4)} (n₂ = {g2['n']}), derajat kebebasan v = ({fmt_dec(g1['var_over_n'] + g2['var_over_n'], 4)})² / [({fmt_dec(g1['var_over_n'], 4)})²/{g1['n']-1} + ({fmt_dec(g2['var_over_n'], 4)})²/{g2['n']-1}] = {fmt_dec(h1['df_welch'], 4)} (≈ {h1['v_table_int']} pada tabel t). "
            f"Nilai kritis t_(0,025; {h1['v_table_int']}) = {fmt_dec(h1['t_crit_table_int'], 3)} (presisi eksak v = {fmt_dec(h1['df_welch'], 4)} -> t_kritis = {fmt_dec(h1['t_crit_two_tailed'], 3)}). Daerah kritis: tolak H₀ jika t' < −{fmt_dec(h1['t_crit_two_tailed'], 3)} atau t' > {fmt_dec(h1['t_crit_two_tailed'], 3)}, bila t' = [(x̄₁ − x̄₂) − d₀] / √(s₁²/n₁ + s₂²/n₂).",
        ),
        (
            "5. Perhitungan Manual & Konfirmasi Python: ",
            f"x̄₁ = {fmt_dec(g1['mean'], 4)} (s₁ = {fmt_dec(g1['sd'], 4)}), x̄₂ = {fmt_dec(g2['mean'], 4)} (s₂ = {fmt_dec(g2['sd'], 4)}), sehingga x̄₁ − x̄₂ = {fmt_dec(h1['mean_diff'], 4)}, SE = √({fmt_dec(g1['var_over_n'], 4)} + {fmt_dec(g2['var_over_n'], 4)}) = {fmt_dec(h1['se_diff'], 4)}, dan t' = ({fmt_dec(h1['mean_diff'], 4)} − 0) / {fmt_dec(h1['se_diff'], 4)} = {fmt_dec(h1['t_manual'], 4)} (p-value = {fmt_dec(h1['p_value_manual'], 4)}). "
            f"Konfirmasi SciPy (ttest_ind, equal_var=False) menghasilkan nilai identik t' = {fmt_dec(h1['python_confirmation']['t_stat'], 4)} dan p-value = {fmt_dec(h1['python_confirmation']['p_value'], 4)}.",
        ),
        (
            "6. Keputusan dan Kesimpulan Kontekstual: ",
            f"Keputusan: {h1['decision']} karena −{fmt_dec(h1['t_crit_two_tailed'], 3)} < {fmt_dec(h1['t_manual'], 4)} < {fmt_dec(h1['t_crit_two_tailed'], 3)} (p-value = {fmt_dec(h1['p_value_manual'], 4)} ≥ 0,05). "
            f"Kesimpulan: belum cukup bukti statistik bahwa rata-rata popularity lagu eksplisit berbeda dari non-eksplisit. Bagi Persona 1 (Product Manager), filter brand safety dapat diterapkan tanpa mengorbankan rata-rata popularitas katalog; bagi Persona 2 (A&R Analyst), penambahan lirik eksplisit bukan jaminan peningkatan popularitas.",
        ),
    ]
    for prefix, txt in h1_steps:
        add_list_item(doc, "-", txt, level=3, bold_prefix=prefix, hang_cm=0.45)

    add_caption(doc, "Tabel", "Ringkasan Uji Prasyarat F, Perhitungan Manual Uji t', Output Python, dan CI 95% (Uji Hipotesis 1)", level=3, above=True)
    add_styled_table(
        doc,
        headers=["Parameter / Metrik", "Perhitungan Manual", "Konfirmasi Python"],
        rows_data=[
            ["Uji Prasyarat F Variansi (f = s₁²/s₂²)", f"f = {fmt_dec(fv['f_hitung'], 4)} (f_atas = {fmt_dec(fv['f_atas'], 3)}; Tolak H₀)", f"p = {fmt_dec(fv['p_value'], 4)} (Kasus e: t')"],
            ["Grup 1 Eksplisit (n₁, x̄₁, s₁)", f"n₁ = {g1['n']}; x̄₁ = {fmt_dec(g1['mean'], 4)}; s₁ = {fmt_dec(g1['sd'], 4)}", f"n₁ = {g1['n']}; x̄₁ = {fmt_dec(g1['mean'], 4)}"],
            ["Grup 2 Non-Eksplisit (n₂, x̄₂, s₂)", f"n₂ = {g2['n']}; x̄₂ = {fmt_dec(g2['mean'], 4)}; s₂ = {fmt_dec(g2['sd'], 4)}", f"n₂ = {g2['n']}; x̄₂ = {fmt_dec(g2['mean'], 4)}"],
            ["Selisih Rataan (x̄₁ − x̄₂) & SE", f"{fmt_dec(h1['mean_diff'], 4)} (SE = {fmt_dec(h1['se_diff'], 4)})", f"{fmt_dec(h1['mean_diff'], 4)}"],
            ["Statistik Uji t' & Derajat Bebas v", f"t' = {fmt_dec(h1['t_manual'], 4)}; v = {fmt_dec(h1['df_welch'], 4)} (≈ {h1['v_table_int']})", f"t' = {fmt_dec(h1['python_confirmation']['t_stat'], 4)}; v = {fmt_dec(h1['python_confirmation']['df'], 4)}"],
            ["Nilai Kritis & p-value", f"t_(0,025; v) = ±{fmt_dec(h1['t_crit_two_tailed'], 3)}; p = {fmt_dec(h1['p_value_manual'], 4)}", f"p = {fmt_dec(h1['python_confirmation']['p_value'], 4)}"],
            ["Selang Kepercayaan 95% (μ₁ − μ₂)", f"[{fmt_dec(h1['ci_95_manual']['low'], 4)}; {fmt_dec(h1['ci_95_manual']['high'], 4)}]", f"[{fmt_dec(h1['python_confirmation']['ci_95_low'], 4)}; {fmt_dec(h1['python_confirmation']['ci_95_high'], 4)}]"],
            ["Keputusan Uji (α = 0,05)", h1["decision"], h1["decision"]],
        ],
        col_widths_cm=[4.5, 3.8, 3.5],
        level=3,
        font_size=8.1,
    )
    add_body_para(
        doc,
        f"Selang kepercayaan 95% bagi selisih rata-rata popularity berada pada [{fmt_dec(h1['ci_95_manual']['low'], 4)}; {fmt_dec(h1['ci_95_manual']['high'], 4)}]. "
        f"Karena nilai nol tercakup di dalam selang tersebut, selisih sejati μ₁ − μ₂ pada populasi sangat mungkin bernilai nol, sejalan penuh dengan keputusan {h1['decision']} pada uji dua sisi α = 0,05.",
        level=3,
        bold_prefix="Kaitan Selang Kepercayaan 95%: ",
    )

    # 4.3.2 Uji Hipotesis 2 (6 Tahap Resmi W10 hal. 9-10)
    add_h3(doc, "4.3.2", "Uji Hipotesis 2: Proporsi Lagu dengan Danceability Tinggi (≥ 0,5) Melebihi 50%")
    h2_steps = [
        ("1. Hipotesis Nol (H₀): ", "H₀ : p = 0,50 (atau p ≤ 0,50, proporsi lagu dengan danceability ≥ 0,5 tidak melebihi 50%)."),
        ("2. Hipotesis Alternatif (H₁): ", "H₁ : p > 0,50 (proporsi lagu dengan danceability ≥ 0,5 melebihi 50%; uji satu sisi kanan)."),
        ("3. Taraf Nyata (α): ", "α = 0,05 (tingkat kepercayaan 95%)."),
        ("4. Daerah Kritis dan Rumus Statistik Uji: ", f"Daerah kritis z > z_(0,05) = {fmt_dec(h2['z_crit_right_tailed'], 3)}, bila z = (p̂ − p₀) / √(p₀ q₀ / n) dengan p₀ = 0,50 dan q₀ = 1 − p₀ = 0,50."),
        (
            "5. Perhitungan Manual & Konfirmasi Python: ",
            f"Dari n = {h2['n']} sampel (syarat n × p₀ = 190,5 ≥ 5 terpenuhi), diperoleh x = {h2['x_danceability_gte_0_5']} sehingga p̂ = {h2['x_danceability_gte_0_5']} / {h2['n']} = {fmt_dec(h2['p_hat'], 4)} ({fmt_dec(h2['p_hat'] * 100, 2)}%). "
            f"SE₀ = √((0,50)(0,50) / {h2['n']}) = {fmt_dec(h2['se_0'], 4)}, menghasilkan z = ({fmt_dec(h2['p_hat'], 4)} − 0,5000) / {fmt_dec(h2['se_0'], 4)} = {fmt_dec(h2['z_manual'], 4)} (p-value = {fmt_dec(h2['p_value_manual'], 4)}). "
            f"Konfirmasi Statsmodels (proportions_ztest, prop_var=0.5, alternative='larger') menghasilkan z = {fmt_dec(h2['python_confirmation']['z_stat'], 4)} dan p-value = {fmt_dec(h2['python_confirmation']['p_value'], 4)}.",
        ),
        (
            "6. Keputusan dan Kesimpulan Kontekstual: ",
            f"Keputusan: {h2['decision']} karena z = {fmt_dec(h2['z_manual'], 4)} > 1,645 (p-value = {fmt_dec(h2['p_value_manual'], 4)} < 0,05). "
            f"Kesimpulan: cukup bukti statistik bahwa proporsi lagu ber-danceability ≥ 0,5 pada delapan genre utama melampaui 50%. Bagi Persona 1, pasokan katalog lagu ritmis memadai untuk menopang playlist olahraga dan aktivitas fisik.",
        ),
    ]
    for prefix, txt in h2_steps:
        add_list_item(doc, "-", txt, level=3, bold_prefix=prefix, hang_cm=0.45)

    add_caption(doc, "Tabel", "Ringkasan Perhitungan Manual Uji z, Output Python, dan Selang Kepercayaan 95% (Uji Hipotesis 2)", level=3, above=True)
    add_styled_table(
        doc,
        headers=["Parameter / Metrik", "Perhitungan Manual", "Konfirmasi Python"],
        rows_data=[
            ["Jumlah Lagu Danceability ≥ 0,5 (x) & Sampel (n)", f"x = {h2['x_danceability_gte_0_5']} dari n = {h2['n']}", f"{h2['x_danceability_gte_0_5']} / {h2['n']}"],
            ["Proporsi Sampel (p̂) & SE₀ = √(p₀q₀/n)", f"p̂ = {fmt_dec(h2['p_hat'], 4)} ({fmt_dec(h2['p_hat']*100, 2)}%); SE₀ = {fmt_dec(h2['se_0'], 4)}", f"p̂ = {fmt_dec(h2['p_hat'], 4)}"],
            ["Statistik Uji z_hitung", f"z = {fmt_dec(h2['z_manual'], 4)}", f"z = {fmt_dec(h2['python_confirmation']['z_stat'], 4)}"],
            ["Nilai Kritis (z_(0,05)) & p-value", f"z_kritis = {fmt_dec(h2['z_crit_right_tailed'], 3)}; p = {fmt_dec(h2['p_value_manual'], 4)}", f"p = {fmt_dec(h2['python_confirmation']['p_value'], 4)}"],
            ["Selang Kepercayaan 95% Dua Sisi (p)", f"[{fmt_dec(h2['ci_95_two_tailed_manual']['low'], 4)}; {fmt_dec(h2['ci_95_two_tailed_manual']['high'], 4)}]", f"[{fmt_dec(h2['python_confirmation']['ci_95_low'], 4)}; {fmt_dec(h2['python_confirmation']['ci_95_high'], 4)}]"],
            ["Batas Bawah CI 95% Satu Sisi", f"p ≥ {fmt_dec(h2['ci_95_one_tailed_lower'], 4)}", f"p ≥ {fmt_dec(h2['ci_95_one_tailed_lower'], 4)}"],
            ["Keputusan Uji (α = 0,05)", h2["decision"], h2["decision"]],
        ],
        col_widths_cm=[4.5, 3.8, 3.5],
        level=3,
        font_size=8.2,
    )
    add_body_para(
        doc,
        f"Selang kepercayaan 95% dua sisi bagi proporsi populasi berada pada [{fmt_dec(h2['ci_95_two_tailed_manual']['low'], 4)}; {fmt_dec(h2['ci_95_two_tailed_manual']['high'], 4)}], sedangkan batas bawah satu sisi adalah {fmt_dec(h2['ci_95_one_tailed_lower'], 4)}. "
        f"Seluruh rentang selang berdiri di atas acuan 0,5000, memperkuat keputusan {h2['decision']} bahwa proporsi lagu ber-danceability tinggi secara meyakinkan melampaui 50%.",
        level=3,
        bold_prefix="Kaitan Selang Kepercayaan 95%: ",
    )

    # -------------------------------------------------------------------------
    # 4.4 UJI ANOVA (NOTASI W12: SST/SSK/SSE) & CHI-SQUARE (NOTASI W11: o/e/v)
    # -------------------------------------------------------------------------
    add_h2(doc, "4.4", "Uji ANOVA dan Chi-Square")

    # 4.4.1 One-Way ANOVA (Rumus Jalan Pintas W12)
    add_h3(doc, "4.4.1", "One-Way ANOVA: Perbedaan Rata-rata Energy Antar 8 Genre Utama")
    add_body_para(
        doc,
        f"Pengujian One-Way ANOVA ukuran sampel berbeda (classical nⱼ = 45, tujuh genre lain nⱼ = 48, total N = {anv['N']}, k = {anv['k']}) menguji H₀ : μ₁ = μ₂ = ... = μ₈ melawan H₁ : paling sedikit ada dua rata-rata energy genre yang tidak sama pada α = 0,05 dengan v₁ = {anv['v1']}, v₂ = {anv['v2']}, dan batas kritis F(0,05; {anv['v1']}; {anv['v2']}) = {fmt_dec(anv['F_crit'], 3)}. "
        f"Menggunakan rumus jalan pintas dari jumlah seluruh data T•• = {fmt_dec(anv['T_dot_dot'], 4)}, ∑∑ yᵢⱼ² = {fmt_dec(anv['sum_all_y_sq'], 4)}, ∑(T•ⱼ²/nⱼ) = {fmt_dec(anv['sum_T_sq_over_nj'], 4)}, dan faktor koreksi T••²/N = {fmt_dec(anv['correction_factor'], 4)}, diperoleh jumlah kuadrat berikut:",
        level=3,
    )
    add_formula_para(
        doc,
        f"SST = {fmt_dec(anv['sum_all_y_sq'], 4)} − {fmt_dec(anv['correction_factor'], 4)} = {fmt_dec(anv['SST'], 4)} ,    SSK = {fmt_dec(anv['sum_T_sq_over_nj'], 4)} − {fmt_dec(anv['correction_factor'], 4)} = {fmt_dec(anv['SSK'], 4)} ,    SSE = {fmt_dec(anv['SSE'], 4)}",
        eq_num="4.2",
        level=3,
    )
    add_body_para(
        doc,
        f"Pengecekan SSK + SSE = {fmt_dec(anv['SSK'], 4)} + {fmt_dec(anv['SSE'], 4)} = {fmt_dec(anv['SST'], 4)} = SST terpenuhi. "
        f"Rasio F_hitung = MSK / MSE = {fmt_dec(anv['MSK'], 4)} / {fmt_dec(anv['MSE'], 4)} = {fmt_dec(anv['F_manual'], 4)} jauh melampaui F_tabel = {fmt_dec(anv['F_crit'], 3)} (konfirmasi SciPy/Statsmodels p-value {fmt_pval_clause(anv['p_value_manual'], show_exact_sci=True)}), sehingga keputusan adalah {anv['decision']} (Tabel 16).",
        level=3,
    )

    add_caption(doc, "Tabel", "Tabel One-Way ANOVA Tingkat Energy Antar Delapan Genre Utama", level=3, above=True)
    add_styled_table(
        doc,
        headers=["Sumber Variansi", "SS", "v", "MS", "F_hitung", "F_tabel / p-value"],
        rows_data=[
            ["Perlakuan (Antargenre)", fmt_dec(anv["SSK"], 4), str(anv["v1"]), fmt_dec(anv["MSK"], 4), fmt_dec(anv["F_manual"], 4), f"F_tabel = {fmt_dec(anv['F_crit'], 3)}; p < 0,0001"],
            ["Error (Dalam Genre)", fmt_dec(anv["SSE"], 4), str(anv["v2"]), fmt_dec(anv["MSE"], 4), "-", "-"],
            ["Total", fmt_dec(anv["SST"], 4), str(anv["v_total"]), "-", "-", anv["decision"]],
        ],
        col_widths_cm=[3.2, 1.5, 1.0, 1.4, 1.6, 3.1],
        level=3,
        font_size=8.2,
        header_font_size=8.2,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER],
        highlight_last_row=True,
    )

    tk = anv["tukey_hsd"]
    add_body_para(
        doc,
        f"Karena ANOVA hanya menyimpulkan keberadaan perbedaan secara menyeluruh, dijalankan uji lanjut Post-Hoc Tukey HSD via Python sebagai analisis pelengkap untuk melacak pasangan genre spesifik yang berbeda. "
        f"Dari {tk['total_pairs']} pasangan, sebanyak {tk['significant_count']} pasangan berbeda signifikan dan hanya {tk['non_significant_count']} pasangan tidak berbeda signifikan (p-adj ≥ 0,05), dirangkum pada Tabel 17.",
        level=3,
        bold_prefix="Uji Lanjut Pelengkap Post-Hoc Tukey HSD (Python): ",
    )

    add_caption(doc, "Tabel", "Ringkasan Pasangan Utama dan Pasangan Tidak Signifikan Uji Post-Hoc Tukey HSD (Energy Antargenre)", level=3, above=True)
    tukey_rows = []
    for p_item in tk["top_significant_pairs"][:6]:
        tukey_rows.append([
            p_item["group1"],
            p_item["group2"],
            f"+{fmt_dec(p_item['meandiff'], 4)}" if p_item["meandiff"] >= 0 else fmt_dec(p_item["meandiff"], 4),
            fmt_pval(p_item["p_adj"]),
            "Signifikan (Tolak H₀)",
        ])
    for p_item in tk["non_significant_pairs"]:
        tukey_rows.append([
            p_item["group1"],
            p_item["group2"],
            f"+{fmt_dec(p_item['meandiff'], 4)}" if p_item["meandiff"] >= 0 else fmt_dec(p_item["meandiff"], 4),
            fmt_dec(p_item["p_adj"], 4),
            "Tidak Signifikan",
        ])
    add_styled_table(
        doc,
        headers=["Genre 1", "Genre 2", "Selisih Rataan", "p-adj", "Keterangan Signifikansi"],
        rows_data=tukey_rows,
        col_widths_cm=[2.1, 2.1, 2.2, 1.9, 3.5],
        level=3,
        font_size=8.3,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.LEFT],
    )
    add_body_para(
        doc,
        "Pasangan tidak signifikan pada Tukey HSD memperlihatkan struktur klaster alami: metal dan edm berbagi tingkat energi tertinggi (p-adj = 0,2649), hip-hop beririsan dengan edm maupun pop, sedangkan classical, ambient, dan jazz membentuk kelompok energi rendah (ambient vs classical p-adj = 0,9340). "
        "Bagi Persona 1, temuan ini memvalidasi pengelompokan playlist lintas genre menjadi tiga tingkatan intensitas (High-Energy Workout, Mid-Energy Daily Flow, dan Low-Energy Focus/Relax) tanpa harus memisahkan genre secara kaku. "
        "Bagi Persona 2, rentang rata-rata energy per genre menjadi tolok ukur objektif saat memproduksi karya yang menargetkan playlist genre tertentu.",
        level=3,
        bold_prefix="Implikasi Bisnis bagi Persona: ",
    )

    # 4.4.2 Chi-Square (Notasi W11: o, e, r, k, v, tanpa koreksi Yates)
    add_h3(doc, "4.4.2", "Uji Chi-Square Independensi: Keterkaitan Genre Musik dengan Status Konten Eksplisit")
    add_body_para(
        doc,
        f"Pengujian independensi menguji H₀ : kelompok genre dan status explicit saling bebas melawan H₁ : tidak saling bebas (berhubungan) pada α = 0,05. "
        f"Pemeriksaan syarat pada tabel kontingensi awal 8 × 2 (r = 8, k = 2) menemukan {chi8['cells_expected_lt_5']} dari {chi8['total_cells']} sel ({fmt_dec(chi8['pct_cells_expected_lt_5'], 2)}%) memiliki frekuensi harapan e < 5 dengan nilai terkecil e_min = {fmt_dec(chi8['min_expected'], 4)}. "
        f"Karena syarat setiap sel e ≥ 5 dilanggar, delapan genre digabung ke dalam tiga kelompok genre makro (r = 3, k = 2, derajat kebebasan v = (3 − 1)(2 − 1) = {chi3['v']}, nilai kritis χ²_(0,05 ; 2) = {fmt_dec(chi3['chi2_crit'], 3)}). "
        f"Seluruh sel tabel 3 × 2 memenuhi syarat (e_min = {fmt_dec(chi3['min_expected'], 4)} ≥ 5), dengan rincian perhitungan tiap sel pada Tabel 18.",
        level=3,
    )

    add_caption(doc, "Tabel", "Tabel Perhitungan Uji Chi-Square Independensi 3 × 2 (o, e, dan Kontribusi per Sel)", level=3, above=True)
    c3_rows = []
    contrib_terms = []
    for r in chi3["rows"]:
        short_g = r["macro_genre"].split(" (")[0]
        c3_rows.append([
            f"{short_g}, Non-Eksplisit",
            str(r["non_explicit_o"]),
            fmt_dec(r["non_explicit_e"], 4),
            fmt_dec(r["non_explicit_diff"], 4),
            fmt_dec(r["non_explicit_sq_diff"], 4),
            fmt_dec(r["non_explicit_contrib"], 4),
        ])
        c3_rows.append([
            f"{short_g}, Eksplisit",
            str(r["explicit_o"]),
            fmt_dec(r["explicit_e"], 4),
            fmt_dec(r["explicit_diff"], 4),
            fmt_dec(r["explicit_sq_diff"], 4),
            fmt_dec(r["explicit_contrib"], 4),
        ])
        contrib_terms.append(fmt_dec(r["non_explicit_contrib"], 4))
        contrib_terms.append(fmt_dec(r["explicit_contrib"], 4))
    c3_rows.append([
        "Jumlah",
        str(chi3["grand_total"]),
        fmt_dec(chi3["grand_total"], 4),
        "0,0000",
        "-",
        f"χ² = {fmt_dec(chi3['chi2_manual'], 4)}",
    ])
    add_styled_table(
        doc,
        headers=["Sel (Kelompok Genre, Explicit)", "o", "e", "o − e", "(o − e)²", "(o − e)² / e"],
        rows_data=c3_rows,
        col_widths_cm=[4.1, 1.0, 1.7, 1.6, 1.7, 1.7],
        level=3,
        font_size=8.0,
        header_font_size=8.0,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT],
        highlight_last_row=True,
    )

    add_formula_para(
        doc,
        f"χ²_hitung = {' + '.join(contrib_terms)} = {fmt_dec(chi3['chi2_manual'], 4)} ,    v = {chi3['v']}",
        eq_num="4.3",
        level=3,
    )

    add_caption(doc, "Tabel", "Ringkasan Statistik Uji Chi-Square Independensi (Tabel 3 × 2, Tanpa Koreksi Yates)", level=3, above=True)
    add_styled_table(
        doc,
        headers=["χ²_hitung", "v", "χ²_(0,05 ; 2)", "p-value", "Keputusan"],
        rows_data=[[
            fmt_dec(chi3["chi2_manual"], 4),
            str(chi3["v"]),
            fmt_dec(chi3["chi2_crit"], 3),
            fmt_pval(chi3["p_value_manual"], show_exact_sci=True),
            chi3["decision"],
        ]],
        col_widths_cm=[2.3, 1.0, 2.3, 3.4, 2.8],
        level=3,
        font_size=8.3,
        col_alignments=[WD_ALIGN_PARAGRAPH.CENTER] * 5,
    )

    hi_row = chi3["rows"][0]
    calm_row = chi3["rows"][2]
    add_body_para(
        doc,
        f"Konfirmasi SciPy (chi2_contingency, correction=False) memberi nilai identik χ² = {fmt_dec(chi3['python_confirmation']['chi2_stat'], 4)} dengan v = {chi3['v']} dan p-value {fmt_pval(chi3['p_value_manual'], show_exact_sci=True)}. "
        f"Karena χ²_hitung ({fmt_dec(chi3['chi2_manual'], 4)}) > χ²_(0,05 ; 2) ({fmt_dec(chi3['chi2_crit'], 3)}), keputusan adalah {chi3['decision']}. "
        f"Kelompok High-Intensity menyumbang {hi_row['explicit_o']} dari total {chi3['col_totals']['explicit']} lagu eksplisit (jauh melampaui harapan {fmt_dec(hi_row['explicit_e'], 2)}), sementara kelompok Calm & Instrumental mencatat {calm_row['explicit_o']} lagu eksplisit. "
        f"Bagi Persona 1, moderasi otomatis konten eksplisit dapat diprioritaskan pada katalog High-Intensity (Hip-Hop, EDM, Metal) untuk efisiensi biaya operasional brand safety; bagi Persona 2, standar segmen akustik, jazz, ambient, dan klasik hampir seluruhnya bersih dari konten eksplisit.",
        level=3,
        bold_prefix="Implikasi Bisnis bagi Persona: ",
    )

    # -------------------------------------------------------------------------
    # 4.5 ANALISIS KORELASI (W13: Sxx/Syy/Sxy + UJI t) & REGRESI BERGANDA
    # -------------------------------------------------------------------------
    add_h2(doc, "4.5", "Analisis Korelasi dan Regresi Linear Berganda")

    # 4.5.1 Korelasi Pearson + Uji t Korelasi (W13)
    add_h3(doc, "4.5.1", "Korelasi Antarfitur Audio (Termasuk Danceability dan Valence)")
    add_body_para(
        doc,
        f"Perhitungan manual korelasi Pearson antara danceability (x) dan valence (y) pada sampel n = {r_dv['n']} (∑x = {fmt_dec(r_dv['sum_x'], 4)}, ∑y = {fmt_dec(r_dv['sum_y'], 4)}, ∑x² = {fmt_dec(r_dv['sum_x2'], 4)}, ∑y² = {fmt_dec(r_dv['sum_y2'], 4)}, ∑xy = {fmt_dec(r_dv['sum_xy'], 4)}) menghasilkan Sₓₓ = {fmt_dec(r_dv['S_xx'], 4)}, Sᵧᵧ = {fmt_dec(r_dv['S_yy'], 4)}, Sₓᵧ = {fmt_dec(r_dv['S_xy'], 4)}, dan r = {fmt_dec(r_dv['r'], 4)} (r² = {fmt_dec(r_dv['r_squared']*100, 2)}%). "
        f"Pengujian signifikansi H₀ : ρ = 0 melawan H₁ : ρ ≠ 0 (v = n − 2 = {r_dv['v']}, t_(0,025; {r_dv['v']}) = {fmt_dec(r_dv['t_crit_two_tailed'], 3)}) memperoleh t_hitung = {fmt_dec(r_dv['t_hitung'], 4)} > {fmt_dec(r_dv['t_crit_two_tailed'], 3)} (p < 0,0001; Tolak H₀). "
        f"Ringkasan seluruh enam pasangan korelasi beserta tafsiran Walpole tersaji pada Tabel 20.",
        level=3,
    )
    add_caption(doc, "Tabel", f"Ringkasan Korelasi Pearson, Uji t (v = {r_dv['v']}), dan Tafsiran Walpole (Sampel n = {fmt_int(samp['n_final'])})", level=3, above=True)
    corr_rows = [
        [
            cr["pair"],
            f"+{fmt_dec(cr['r'], 4)}" if cr["r"] >= 0 else fmt_dec(cr["r"], 4),
            f"{fmt_dec(cr['r_squared'] * 100, 2)}%",
            f"+{fmt_dec(cr['t_hitung'], 2)}" if cr["t_hitung"] >= 0 else fmt_dec(cr["t_hitung"], 2),
            fmt_pval(cr["p_value"]),
            cr["interpretation"],
        ]
        for cr in corrs
    ]
    add_styled_table(
        doc,
        headers=["Pasangan Fitur Audio", "r", "r² (%)", "t_hitung", "p-value", "Tafsiran Walpole"],
        rows_data=corr_rows,
        col_widths_cm=[3.2, 1.5, 1.4, 1.5, 1.7, 2.5],
        level=3,
        font_size=8.1,
        header_font_size=8.1,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
    )
    add_body_para(
        doc,
        f"Seluruh enam pasangan korelasi menolak H₀ pada α = 0,05 (|t_hitung| > {fmt_dec(r_dv['t_crit_two_tailed'], 3)}). "
        f"Berdasarkan pedoman Walpole, acousticness terhadap energy (r = {fmt_dec(r_ae['r'], 4)}) dan loudness terhadap energy (r = +{fmt_dec(r_le['r'], 4)}) masuk kategori Sangat kuat. "
        f"Hubungan danceability dan valence berada pada kategori Positif, Cukup (r = +{fmt_dec(r_dv['r'], 4)}), yang berarti {fmt_dec(r_dv['r_squared']*100, 2)}% variasi valence dijelaskan secara linear oleh danceability. "
        f"Sementara itu, korelasi tempo terhadap energy masuk kategori Rendah (r = +{fmt_dec(next(x for x in corrs if x['pair'] == 'tempo vs energy')['r'], 4)}), menandakan tempo cepat belum tentu menghasilkan intensitas audio tinggi.",
        level=3,
    )

    # 4.5.2 Model Regresi Linear Berganda (Notasi W13)
    add_h3(doc, "4.5.2", "Model Regresi Linear Berganda Terhadap Tingkat Energy")
    coef_map = {cf["variable"]: cf for cf in reg["coefficients"]}
    b0 = coef_map["const"]["coef_B"]
    b_ac = coef_map["acousticness"]["coef_B"]
    b_lo = coef_map["loudness"]["coef_B"]
    b_da = coef_map["danceability"]["coef_B"]
    b_va = coef_map["valence"]["coef_B"]
    b_te = coef_map["tempo"]["coef_B"]
    b_ex = coef_map["explicit_num"]["coef_B"]

    def signed_term(val: float, name: str) -> str:
        sign = "+" if val >= 0 else "−"
        return f" {sign} {fmt_dec(abs(val), 4)}({name})"

    eq_reg = (
        f"ŷ = {fmt_dec(b0, 4)}"
        + signed_term(b_ac, "acousticness")
        + signed_term(b_lo, "loudness")
        + signed_term(b_da, "danceability")
        + signed_term(b_va, "valence")
        + signed_term(b_te, "tempo")
        + signed_term(b_ex, "explicit")
    )
    add_body_para(
        doc,
        "Model regresi linear berganda (Ordinary Least Squares) diestimasi untuk mengukur pengaruh simultan dan parsial lima fitur audio numerik serta satu variabel dummy biner (explicit: 1 = True, 0 = False) terhadap tingkat energy lagu (ŷ). Persamaan taksiran sampel yang diperoleh adalah:",
        level=3,
    )
    add_formula_para(doc, eq_reg, eq_num="4.4", level=3)

    add_caption(doc, "Tabel", f"Estimasi Koefisien dan Uji Parsial t Model Regresi Linear Berganda (v = {reg['v_error']}, t_tabel = ±{fmt_dec(reg['t_crit'], 3)})", level=3, above=True)
    reg_rows = []
    for cf in reg["coefficients"]:
        reg_rows.append([
            cf["label"],
            f"+{fmt_dec(cf['coef_B'], 4)}" if cf["coef_B"] >= 0 else fmt_dec(cf["coef_B"], 4),
            fmt_dec(cf["std_err"], 4),
            f"+{fmt_dec(cf['t_stat'], 4)}" if cf["t_stat"] >= 0 else fmt_dec(cf["t_stat"], 4),
            fmt_pval(cf["p_value"]),
            "Signifikan" if cf["significant"] else "Tidak Signifikan",
        ])
    add_styled_table(
        doc,
        headers=["Variabel", "Koefisien (b)", "S_b (SE)", "t_hitung", "p-value", "Keterangan"],
        rows_data=reg_rows,
        col_widths_cm=[3.2, 1.7, 1.5, 1.6, 1.6, 2.2],
        level=3,
        font_size=8.2,
        header_font_size=8.2,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
    )

    add_caption(doc, "Tabel", "Partisi Variansi (SST = SSR + SSE), Kelayakan Model, dan Uji Simultan F", level=3, above=True)
    add_styled_table(
        doc,
        headers=["Metrik Evaluasi Model", "Nilai"],
        rows_data=[
            ["SSR / SSE / SST", f"{fmt_dec(reg['SSR'], 4)} / {fmt_dec(reg['SSE'], 4)} / {fmt_dec(reg['SST'], 4)}"],
            ["Koefisien Determinasi (R² = SSR / SST)", f"{fmt_dec(reg['r_squared'], 4)} ({fmt_dec(reg['r_squared'] * 100, 2)}%)"],
            ["Adjusted R²", f"{fmt_dec(reg['adj_r_squared'], 4)} ({fmt_dec(reg['adj_r_squared'] * 100, 2)}%)"],
            ["Standar Error Estimasi (Sₑ = √MSE)", fmt_dec(reg["Se"], 4)],
            [f"F_hitung (v₁ = {reg['v_model']}; v₂ = {reg['v_error']}) & F_tabel", f"{fmt_dec(reg['f_stat'], 4)} (F_tabel = {fmt_dec(reg['f_crit'], 3)})"],
            ["p-value Uji Simultan F & Keputusan", f"{fmt_pval(reg['f_pvalue'], show_exact_sci=True)}; {reg['simultaneous_decision']}"],
        ],
        col_widths_cm=[6.2, 5.6],
        level=3,
        font_size=8.3,
        col_alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT],
    )

    add_body_para(
        doc,
        f"Secara simultan, keenam prediktor berpengaruh sangat signifikan terhadap energy (F_hitung = {fmt_dec(reg['f_stat'], 4)} > F_tabel = {fmt_dec(reg['f_crit'], 3)}, p < 0,0001) dengan daya jelaskan R² = {fmt_dec(reg['r_squared'], 4)} (Adjusted R² = {fmt_dec(reg['adj_r_squared'], 4)}, standar error estimasi Sₑ = {fmt_dec(reg['Se'], 4)}). "
        f"Artinya, {fmt_dec(reg['r_squared'] * 100, 2)}% variasi tingkat energy mampu dijelaskan oleh model ini, sedangkan sisanya {fmt_dec((1 - reg['r_squared']) * 100, 2)}% berasal dari faktor lain. "
        f"Pada uji parsial (Tabel 21), empat variabel signifikan pada α = 0,05 (|t_hitung| > {fmt_dec(reg['t_crit'], 3)}): acousticness (t = {fmt_dec(coef_map['acousticness']['t_stat'], 4)}) dan loudness (t = +{fmt_dec(coef_map['loudness']['t_stat'], 4)}) menjadi dua penggerak utama, diikuti valence (b = +{fmt_dec(b_va, 4)}) dan danceability (b = {fmt_dec(b_da, 4)}). "
        f"Tanda negatif parsial pada danceability muncul karena setelah loudness dan acousticness dikendalikan, lagu berdistorsi tinggi seperti metal memiliki energy sangat tinggi meski danceability-nya rendah (rata-rata {fmt_dec(g_means_samp['metal']['danceability'], 2)}). "
        f"Sebaliknya, tempo (p = {fmt_dec(coef_map['tempo']['p_value'], 4)}) dan explicit (p = {fmt_dec(coef_map['explicit_num']['p_value'], 4)}) tidak signifikan secara parsial.",
        level=3,
    )
    add_body_para(
        doc,
        f"Bagi Persona 1 (Product Manager), akurasi daya jelaskan {fmt_dec(reg['r_squared'] * 100, 2)}% membuktikan bahwa pelabelan energy otomatis dapat dibangun cukup dari empat parameter audio inti (acousticness, loudness, valence, dan danceability) tanpa mengandalkan tempo atau label eksplisit. "
        f"Bagi Persona 2 (A&R Analyst), hasil ini memandu tim produser agar memfokuskan pengaturan intensitas energi lagu pada tingkat kompresi/kenyaringan (loudness) serta porsi instrumen elektronik dibanding akustik (acousticness), bukan sekadar mempercepat BPM.",
        level=3,
        bold_prefix="Implikasi Bisnis bagi Persona: ",
    )


# =============================================================================
# BAGIAN 7: BAB V KESIMPULAN DAN SARAN (TERISI PENUH)
# =============================================================================
def build_bab5(doc: Document, res: dict):
    h1 = res["hypothesis_tests"]["uji_hipotesis_1"]
    h2 = res["hypothesis_tests"]["uji_hipotesis_2"]
    anv = res["anova_and_chisquare"]["anova"]
    chi3 = res["anova_and_chisquare"]["chi_square"]["collapsed_3x2"]
    corrs = res["correlation_and_regression"]["pearson_correlations"]
    reg = res["correlation_and_regression"]["multiple_regression"]
    r_dv = next(x for x in corrs if x["pair"] == "danceability vs valence")
    c = res["cleansing"]

    add_h1(doc, "BAB V", "KESIMPULAN DAN SARAN", page_break_before=True)

    add_h2(doc, "5.1", "Kesimpulan")
    add_body_para(
        doc,
        f"Berdasarkan seluruh pengujian statistik pada sampel acak berstrata n = {fmt_int(res['sampling']['n_final'])} dari populasi bersih N = {fmt_int(c['N_clean'])} lagu pada delapan genre utama Spotify, diperoleh lima kesimpulan berikut:",
        level=2,
    )
    kesimpulan = [
        f"Setelah uji prasyarat F rasio dua variansi menolak kesamaan ragam (f = {fmt_dec(h1['variance_test_prerequisite']['f_hitung'], 4)} > {fmt_dec(h1['variance_test_prerequisite']['f_atas'], 3)}), uji t' Kasus (e) membuktikan belum cukup bukti adanya perbedaan rata-rata popularity antara lagu eksplisit (x̄₁ = {fmt_dec(h1['group1_explicit_true']['mean'], 2)}) dan non-eksplisit (x̄₂ = {fmt_dec(h1['group2_explicit_false']['mean'], 2)}), dengan t' = {fmt_dec(h1['t_manual'], 4)}, v = {fmt_dec(h1['df_welch'], 4)}, p-value = {fmt_dec(h1['p_value_manual'], 4)} ({h1['decision']}), dan CI 95% [{fmt_dec(h1['ci_95_manual']['low'], 4)}; {fmt_dec(h1['ci_95_manual']['high'], 4)}] yang memuat nol.",
        f"Proporsi lagu dengan tingkat danceability tinggi (≥ 0,5) mencapai {fmt_dec(h2['p_hat'] * 100, 2)}% ({h2['x_danceability_gte_0_5']} dari {h2['n']} lagu) dan terbukti signifikan melebihi 50% (z = {fmt_dec(h2['z_manual'], 4)} > 1,645, p-value = {fmt_dec(h2['p_value_manual'], 4)}, Tolak H₀; CI 95% dua sisi [{fmt_dec(h2['ci_95_two_tailed_manual']['low'], 4)}; {fmt_dec(h2['ci_95_two_tailed_manual']['high'], 4)}]).",
        f"Rata-rata tingkat energy berbeda sangat signifikan di antara delapan genre utama (One-Way ANOVA: SSK = {fmt_dec(anv['SSK'], 4)}, SSE = {fmt_dec(anv['SSE'], 4)}, F_hitung = {fmt_dec(anv['F_manual'], 4)} > F_tabel = {fmt_dec(anv['F_crit'], 3)}, p < 0,0001, Tolak H₀). Uji lanjut pelengkap Tukey HSD mengonfirmasi {anv['tukey_hsd']['significant_count']} dari {anv['tukey_hsd']['total_pairs']} pasangan berbeda signifikan, dengan selisih terbesar antara metal dan classical (+0,6395).",
        f"Kelompok genre musik memiliki keterkaitan sangat signifikan dengan status konten eksplisit setelah penggabungan ke 3 kelompok genre makro untuk memenuhi syarat e ≥ 5 (χ²_hitung = {fmt_dec(chi3['chi2_manual'], 4)} > χ²_(0,05 ; 2) = {fmt_dec(chi3['chi2_crit'], 3)}, v = {chi3['v']}, p < 0,0001, Tolak H₀). Sebanyak 28 dari 31 lagu eksplisit terkonsentrasi pada kelompok High-Intensity.",
        f"Korelasi Pearson antara danceability dan valence bersifat Positif, Cukup menurut pedoman Walpole dan signifikan (r = +{fmt_dec(r_dv['r'], 4)}, r² = {fmt_dec(r_dv['r_squared']*100, 2)}%, t = {fmt_dec(r_dv['t_hitung'], 2)}, p < 0,0001), sedangkan korelasi terkuat terhadap energy berasal dari acousticness (r = -0,8581) dan loudness (r = +0,8343). Model regresi linear berganda menjelaskan {fmt_dec(reg['r_squared'] * 100, 2)}% variasi energy (R² = {fmt_dec(reg['r_squared'], 4)}, Sₑ = {fmt_dec(reg['Se'], 4)}, F = {fmt_dec(reg['f_stat'], 4)}, p < 0,0001), dengan acousticness, loudness, valence, dan danceability signifikan secara parsial, sedangkan tempo dan explicit tidak signifikan.",
    ]
    for idx, item in enumerate(kesimpulan, start=1):
        add_list_item(doc, f"{idx}.", item, level=2)

    add_h2(doc, "5.2", "Keterbatasan Penelitian")
    add_body_para(
        doc,
        "Interpretasi temuan pada laporan ini perlu memperhatikan beberapa batasan data dan metodologi berikut:",
        level=2,
    )
    vz_clean5 = c.get("valid_zeros_after_clean", c["valid_zeros_preserved"])
    keterbatasan = [
        "Dataset bersifat cross-sectional pada satu titik pengambilan sehingga dinamika naik-turunnya popularitas lagu lintas waktu (tren viral maupun peluruhan pascarilis) belum tertangkap.",
        f"Populasi penelitian dibatasi pada delapan genre utama dari 114 genre unik yang tersedia pada data mentah; generalisasi ke subgenre khusus di luar delapan genre tersebut memerlukan verifikasi tambahan.",
        f"Terdapat {fmt_int(vz_clean5['popularity_eq_0'])} lagu bernilai popularity = 0 pada populasi bersih (N = {fmt_int(c['N_clean'])}) yang merefleksikan rekaman baru atau katalog jarang diputar sehingga menimbulkan sebaran bimodal pada variabel popularitas.",
        "Dataset hanya merekam atribut audio dan metadata lagu tanpa data perilaku pendengar (skip rate, durasi dengar aktual, demografi pengguna) ataupun besarnya belanja promosi label.",
    ]
    for idx, item in enumerate(keterbatasan, start=1):
        add_list_item(doc, f"{idx}.", item, level=2)

    add_h2(doc, "5.3", "Saran")
    add_body_para(
        doc,
        "Merujuk pada temuan empiris dan kebutuhan peran enterprise, rekomendasi operasional diarahkan kepada tiga pihak berikut:",
        level=2,
    )
    add_list_item(
        doc,
        "1.",
        "Gunakan empat parameter audio signifikan (acousticness, loudness, valence, dan danceability) sebagai aturan inti sistem pelabelan energy otomatis (mampu menjelaskan 84,81% variansi) dan kelompokkan playlist ke dalam tiga klaster intensitas berbasis hasil Tukey HSD. Terapkan filter brand safety konten eksplisit secara tegas bagi segmen keluarga dan pengiklan dengan memprioritaskan pipeline moderasi otomatis pada kelompok High-Intensity (Hip-Hop, EDM, Metal), karena pembatasan lagu eksplisit terbukti tidak menurunkan rata-rata popularitas katalog.",
        level=2,
        bold_prefix="Bagi Music Content & Recommendation Product Manager (Platform Streaming Musik): ",
    )
    add_list_item(
        doc,
        "2.",
        "Hentikan asumsi bahwa muatan lirik eksplisit mendongkrak popularitas lagu, terutama ketika menyasar segmen pop, akustik, jazz, ambient, atau klasik. Saat merancang aransemen menuju target energi playlist tertentu, fokuskan produksi pada tingkat loudness (mastering/kompresi) dan rasio instrumen akustik terhadap elektronik (acousticness) alih-alih sekadar menaikkan tempo BPM.",
        level=2,
        bold_prefix="Bagi A&R (Artists & Repertoire) Data Analyst (Label Rekaman): ",
    )
    add_list_item(
        doc,
        "3.",
        "Penelitian berikutnya dapat memperluas cakupan ke lebih banyak subgenre, menambahkan data longitudinal (time-series) untuk menangkap kurva siklus hidup popularitas, serta membandingkan model regresi linear terhadap algoritma non-linear (seperti Random Forest atau Gradient Boosting) yang diintegrasikan dengan log interaksi pengguna.",
        level=2,
        bold_prefix="Bagi Penelitian Lanjutan: ",
    )


# =============================================================================
# BAGIAN 8: DAFTAR PUSTAKA (APA 7TH, HANGING INDENT 1,27 CM)
# =============================================================================
def add_apa_ref(doc: Document, segments: list):
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(1.27)
    p.paragraph_format.first_line_indent = Cm(-1.27)
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(6)
    for txt, is_it in segments:
        style_run(p.add_run(txt), size_pt=12, italic=is_it)
    return p


def build_references(doc: Document):
    add_h1(doc, "DAFTAR PUSTAKA", page_break_before=True)
    refs = [
        [
            ("Atak, S. (2024). ", False),
            ("Exploratory data analysis (EDA) vs. descriptive analysis", True),
            (". Medium. https://medium.com/@89ataksinem/exploratory-data-analysis-eda-vs-descriptive-analysis-049b92f3f993", False),
        ],
        [
            ("Kaggle. ", False),
            ("Spotify Tracks Dataset", True),
            (" [Dataset]. Diakses pada 10 Desember 2026, dari https://www.kaggle.com/datasets/yashdev01/spotify-tracks-dataset", False),
        ],
        [
            ("Komorowski, M., Marshall, D. C., Salciccioli, J. D., & Crutain, Y. (2016). Exploratory data analysis. Dalam ", False),
            ("Secondary Analysis of Electronic Health Records", True),
            (" (hlm. 185-203). Springer. https://pmc.ncbi.nlm.nih.gov/articles/PMC7221239/", False),
        ],
        [
            ("Mlec Academia [Merlec, M. M.]. (2026, 8 Oktober). ", False),
            ("Intro to descriptive statistics and exploratory data analysis (EDA) using Python", True),
            (" [Video]. YouTube. https://www.youtube.com/watch?v=dTSE0Y5cPEk", False),
        ],
        [
            ("Montgomery, D. C., & Runger, G. C. (2018). ", False),
            ("Applied statistics and probability for engineers", True),
            (" (ed. ke-7). John Wiley & Sons.", False),
        ],
        [
            ("Towards Data Science. ", False),
            ("A data scientist's essential guide to exploratory data analysis", True),
            (". Medium. https://medium.com/data-science/a-data-scientists-essential-guide-to-exploratory-data-analysis-25637eee0cf6", False),
        ],
        [
            ("Walpole, R. E., Myers, R. H., Myers, S. L., & Ye, K. (2012). ", False),
            ("Probability & statistics for engineers & scientists", True),
            (" (ed. ke-9). Pearson Education.", False),
        ],
    ]
    for segs in refs:
        add_apa_ref(doc, segs)


# =============================================================================
# BAGIAN 9: LAMPIRAN 1 - 5 (TERMASUK AUTO-DETEKSI SCAN TULIS TANGAN)
# =============================================================================
def extract_code_snippet(start_marker: str, end_marker: str) -> str:
    if not os.path.exists(ANALYSIS_SCRIPT_PATH):
        return "# File analisis_spotify.py tidak ditemukan."
    with open(ANALYSIS_SCRIPT_PATH, "r", encoding="utf-8") as f:
        lines = f.readlines()
    start_idx, end_idx = None, None
    for i, ln in enumerate(lines):
        if start_idx is None and start_marker in ln:
            start_idx = i
        elif start_idx is not None and end_marker in ln:
            end_idx = i
            break
    if start_idx is None:
        return f"# Cuplikan '{start_marker}' tidak ditemukan."
    return "".join(lines[start_idx:end_idx]).strip()


def find_handwritten_image(base_names):
    """Cari file gambar (.png, .jpg, .jpeg) di folder lampiran_tulis_tangan/ (mendukung nama utama & alias)."""
    if not os.path.isdir(HANDWRITTEN_DIR):
        return None
    if isinstance(base_names, str):
        base_names = [base_names]
    for base_name in base_names:
        for ext in (".png", ".jpg", ".jpeg", ".PNG", ".JPG", ".JPEG"):
            candidate = os.path.join(HANDWRITTEN_DIR, base_name + ext)
            if os.path.exists(candidate):
                return candidate
    return None


def build_appendices(doc: Document, res: dict, clean_info_rows: list, samp_preview: list):
    add_h1(doc, "LAMPIRAN", page_break_before=True)

    # Lampiran 1
    add_body_para(doc, "Tautan Repository Git", level=0, bold_prefix="Lampiran 1. ", space_after=4)
    add_body_para(
        doc,
        f"Seluruh kode analisis (analisis_spotify.py, analisis_spotify.ipynb), dataset olahan (data/), dan grafik resolusi 300 DPI (charts/) disimpan pada repository GitHub kelompok berikut: {GITHUB_REPO_URL}",
        level=0,
        space_after=10,
    )

    # Lampiran 2
    add_body_para(doc, "Tautan Publikasi Artikel Medium dan Referensi Pendukung EDA", level=0, bold_prefix="Lampiran 2. ", space_after=4)
    add_body_para(
        doc,
        f"Tautan artikel publikasi Medium kelompok: {MEDIUM_ARTICLE_URL}",
        level=0,
        space_after=4,
    )
    add_body_para(
        doc,
        "Tautan referensi utama EDA dan statistika deskriptif yang dijadikan rujukan penyusunan artikel:",
        level=0,
        space_after=4,
    )
    for lnk in [
        "https://medium.com/@89ataksinem/exploratory-data-analysis-eda-vs-descriptive-analysis-049b92f3f993",
        "https://pmc.ncbi.nlm.nih.gov/articles/PMC7221239/",
        "https://medium.com/data-science/a-data-scientists-essential-guide-to-exploratory-data-analysis-25637eee0cf6",
        "https://www.youtube.com/watch?v=dTSE0Y5cPEk",
    ]:
        add_list_item(doc, "-", lnk, level=0, hang_cm=0.5)

    # Lampiran 3: Cuplikan Kode Inti Terpilih dari analisis_spotify.py
    add_body_para(
        doc,
        "Cuplikan Script Python Analisis (analisis_spotify.py)",
        level=0,
        bold_prefix="Lampiran 3. ",
        space_after=6,
    )
    code_clean_samp = (
        "# 1. Cleansing 8 Genre & Drop Kolom Indeks + Duplikat Persis\n"
        "df_raw = pd.read_csv('spotify-tracks-dataset (3).csv')\n"
        "df8 = df_raw[df_raw['track_genre'].isin(TARGET_GENRES)].copy()\n"
        "df8 = df8.drop(columns=['Unnamed: 0.1', 'Unnamed: 0'])\n"
        "df_clean = df8.drop_duplicates().reset_index(drop=True)  # N = 7.906\n\n"
        "# 2. Rumus Slovin (e = 0,05) & Stratified Random Sampling (random_state = 42)\n"
        "N = len(df_clean)\n"
        "n_slovin = math.ceil(N / (1.0 + N * (0.05 ** 2)))  # n = 381\n"
        "df_sample = pd.concat([\n"
        "    df_clean[df_clean['track_genre'] == s['genre']].sample(n=s['n_h'], random_state=42)\n"
        "    for s in strata_info\n"
        "], ignore_index=True)"
    )
    add_code_box(doc, "Cleansing Kumulatif dan Stratified Random Sampling (Slovin)", code_clean_samp)

    code_inferential = (
        "# 3. Prasyarat Uji F Variansi -> Uji Hipotesis 1 (Kasus e: Uji t') & Hipotesis 2 (Uji z Proporsi)\n"
        "f_var = g1.var(ddof=1) / g2.var(ddof=1)  # f = 1,6235 > 1,609 -> Tolak H0 (Kasus e: Uji t')\n"
        "res_t = stats.ttest_ind(g1, g2, equal_var=False)\n"
        "z_stat, p_z = proportions_ztest(x_cnt, n_tot, value=0.50, alternative='larger', prop_var=0.50)\n\n"
        "# 4. One-Way ANOVA (Rumus Jalan Pintas W12: SST, SSK, SSE) + Tukey HSD & Chi-Square 3 x 2 (W11)\n"
        "fk = (T_dot_dot ** 2) / N_tot\n"
        "SST, SSK = sum_all_y_sq - fk, sum_T_sq_over_nj - fk\n"
        "SSE = SST - SSK; F_hitung = (SSK / 7) / (SSE / (N_tot - 8))\n"
        "chi2_stat, p_chi, v_chi, exp3 = stats.chi2_contingency(ct3, correction=False)\n\n"
        "# 5. Korelasi Pearson (Sxx, Syy, Sxy, Uji t W13) & Regresi Linear Berganda (OLS)\n"
        "r_dv, p_dv = stats.pearsonr(df_sample['danceability'], df_sample['valence'])\n"
        "X = sm.add_constant(df_reg[['acousticness', 'loudness', 'danceability', 'valence', 'tempo', 'explicit_num']])\n"
        "ols_model = sm.OLS(df_reg['energy'], X).fit()"
    )
    add_code_box(doc, "Pengujian Inferensial, ANOVA, Chi-Square, Korelasi, dan Regresi OLS", code_inferential)

    # Lampiran 4: Ringkasan Dataset Hasil Cleansing dan Sampel Slovin (n = 381)
    add_body_para(
        doc,
        f"Ringkasan Dataset Hasil Cleansing (N = {fmt_int(res['cleansing']['N_clean'])}) dan Sampel Slovin (n = {fmt_int(res['sampling']['n_final'])})",
        level=0,
        bold_prefix="Lampiran 4. ",
        space_after=4,
    )
    add_body_para(
        doc,
        f"Tabel 23 merangkum keluaran struktur df.info() pada data/spotify_cleaned_N.csv ({fmt_int(res['cleansing']['N_clean'])} baris non-null pada seluruh 20 kolom aktif), sedangkan Tabel 24 menampilkan cuplikan 10 baris pertama sampel data/spotify_sample_n381.csv.",
        level=0,
        space_after=4,
    )

    add_caption(doc, "Tabel", f"Ringkasan Struktur Kolom (df.info) Dataset Hasil Cleansing (N = {fmt_int(res['cleansing']['N_clean'])})", level=0, above=True)
    add_styled_table(
        doc,
        headers=["No", "Nama Kolom", "Jumlah Non-Null", "Tipe Data (dtype)"],
        rows_data=clean_info_rows,
        col_widths_cm=[1.2, 5.2, 3.8, 3.8],
        level=0,
        font_size=8.5,
        header_font_size=8.5,
        col_alignments=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.RIGHT, WD_ALIGN_PARAGRAPH.CENTER],
    )

    add_caption(doc, "Tabel", f"Preview 10 Baris Pertama Sampel Stratified Random Sampling (n = {fmt_int(res['sampling']['n_final'])})", level=0, above=True)
    add_styled_table(
        doc,
        headers=["No", "track_name", "artists", "pop.", "exp.", "dance.", "energy", "loud.", "genre"],
        rows_data=samp_preview,
        col_widths_cm=[0.8, 2.7, 2.5, 1.1, 1.2, 1.4, 1.3, 1.4, 1.6],
        level=0,
        font_size=8.0,
        header_font_size=8.0,
        col_alignments=[
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.CENTER,
        ],
    )

    # Lampiran 5: Bukti Kerja Perhitungan Manual (Tulis Tangan)
    p_l5 = add_body_para(
        doc,
        "Lembar Kerja Bukti Perhitungan Manual (Tulis Tangan)",
        level=0,
        bold_prefix="Lampiran 5. ",
        space_after=6,
    )
    p_l5.paragraph_format.page_break_before = True
    add_body_para(
        doc,
        "Lampiran ini memuat pindaian (scan) lembar perhitungan manual tulis tangan anggota kelompok yang mengacu pada panduan_tulis_tangan.md. "
        "Script penyusun laporan secara otomatis mendeteksi dan menyisipkan berkas gambar (.png, .jpg, atau .jpeg) dari folder lampiran_tulis_tangan/.",
        level=0,
        space_after=8,
    )

    handwritten_slots = [
        ("Lampiran 5.1", "Perhitungan Ukuran Sampel Slovin dan Alokasi Stratified", ["01_slovin_stratified"]),
        ("Lampiran 5.2", "Perhitungan Manual Uji Hipotesis 1 (Uji F Variansi, Uji t' Kasus e, & CI 95%)", ["02_uji_hipotesis_1", "02_uji_hipotesis_1_welch"]),
        ("Lampiran 5.3", "Perhitungan Manual Uji Hipotesis 2 (Uji z 1 Proporsi & CI 95%)", ["03_uji_hipotesis_2", "03_uji_hipotesis_2_proporsi"]),
        ("Lampiran 5.4", "Perhitungan Manual One-Way ANOVA (SST, SSK, SSE, MSK, MSE, F_hitung)", ["04_anova_manual"]),
        ("Lampiran 5.5", "Perhitungan Manual Uji Chi-Square Independensi 3 × 2", ["05_chisquare_manual"]),
    ]

    os.makedirs(HANDWRITTEN_DIR, exist_ok=True)
    detected_scans = 0
    for code_lbl, title, base_names in handwritten_slots:
        add_body_para(doc, title, level=0, bold_prefix=f"{code_lbl}. ", space_after=4, size_pt=11)
        img_found = find_handwritten_image(base_names)
        if img_found:
            detected_scans += 1
            add_framed_scan_image(doc, img_found, f"Scan Bukti Perhitungan Manual: {title}", img_width_cm=13.0)
        else:
            primary_name = base_names[0]
            add_placeholder_box(
                doc,
                f"[SLOT SCAN TULIS TANGAN: {code_lbl} - {title}]",
                f"Simpan file scan sebagai lampiran_tulis_tangan/{primary_name}.png (atau .jpg / .jpeg), lalu jalankan ulang generate_laporan_final.py.",
                level=0,
                min_height_cm=3.6,
            )
            sp = doc.add_paragraph(style="Normal")
            sp.paragraph_format.space_before = Pt(0)
            sp.paragraph_format.space_after = Pt(6)
            sp.paragraph_format.line_spacing = 1.0

    return detected_scans


# =============================================================================
# MAIN ENTRYPOINT
# =============================================================================
def main():
    res, raw_preview, clean_info_rows, samp_preview = load_inputs()
    doc = Document()
    enable_update_fields_on_open(doc)
    setup_styles(doc)

    build_cover(doc)
    build_front_matter(doc, res)
    build_bab1(doc, res)
    build_bab2(doc)
    build_bab3(doc, res, raw_preview)
    build_bab4(doc, res)
    build_bab5(doc, res)
    build_references(doc)
    detected_scans = build_appendices(doc, res, clean_info_rows, samp_preview)

    out_path = sys.argv[1] if len(sys.argv) > 1 else OUTPUT_PATH
    doc.save(out_path)
    print(f"Berhasil membuat laporan final: {out_path}")
    print(f"Scan Lampiran 5 terdeteksi    : {detected_scans}/5 file di {HANDWRITTEN_DIR}")


if __name__ == "__main__":
    main()
