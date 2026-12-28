# -*- coding: utf-8 -*-
"""
İST-309-02 Örnekleme Dersi — Klasik Akademik / LaTeX Tez Stili (Taslak A)
Hacettepe Üniversitesi İstatistik Bölümü
Dersin Öğretim Üyesi: Prof. Dr. Sevil Bacanlı
Hazırlayan: Osman Karatay (—)

Tüm formül, teorem, kavram ve yorumlar yalnızca ders sunumlarına dayalıdır.

Çıktılar:
  - IST309_Odev_Osman_Karatay.docx
  - IST309_Odev_Osman_Karatay.pdf
"""

import base64
import html
import json
import re
import subprocess
import tempfile
import zipfile
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree
from pypdf import PdfReader

BASE_DIR = Path(__file__).resolve().parent
RESULTS_JSON = BASE_DIR / "analiz_sonuclari.json"
OUTPUT_DOCX = BASE_DIR / "IST309_Odev_Osman_Karatay.docx"
OUTPUT_PDF = BASE_DIR / "IST309_Odev_Osman_Karatay.pdf"
OUTPUT_TXT = BASE_DIR / "analiz_ciktisi.txt"
S3_CSV = BASE_DIR / "orneklem_s3_tro.csv"
S4_CSV = BASE_DIR / "orneklem_s4_bro.csv"
S5_CSV = BASE_DIR / "orneklem_s5_sistematik.csv"
GRAPH_DIR = BASE_DIR / "grafikler"

# Taslak A — Klasik Siyah-Beyaz LaTeX / Tez Paleti
BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_TEXT = RGBColor(0x11, 0x11, 0x11)
MUTED_TEXT = RGBColor(0x44, 0x44, 0x44)
FONT_BODY = "Times New Roman"
FONT_MATH = "Cambria Math"

# Ek A: Doğrudan çalıştırılabilir, Windows uyumlu, 79 karakter sınırında temiz kod
DATA_FETCH_SNIPPET = '''from pathlib import Path
import tempfile
import pandas as pd
import requests

DATASET_URL = (
    "https://huggingface.co/datasets/FronkonGames/"
    "steam-games-dataset/resolve/main/games.csv"
)
USE_COLS = [
    "AppID", "Name", "Release date", "Price",
    "Positive", "Negative", "Genres",
]
ALL_GENRES = {
    "Action", "Adventure", "Casual", "Indie", "RPG",
    "Simulation", "Strategy", "Sports", "Racing",
}
TARGET_MAP = {
    "Action": "Aksiyon", "Adventure": "Macera", "RPG": "Rol Yapma (RPG)",
}


def assign_primary_stratum(genres_val):
    if not isinstance(genres_val, str) or not genres_val.strip():
        return None
    for genre in (p.strip() for p in genres_val.split(",") if p.strip()):
        if genre in ALL_GENRES:
            return TARGET_MAP.get(genre)
    return None


# 1. Ham veriyi geçici klasöre indir, yalnızca 7 sütunu oku ve temizle
tmp_path = Path(tempfile.gettempdir()) / "steam_games_raw.csv"
try:
    with requests.get(DATASET_URL, stream=True, timeout=120) as resp:
        resp.raise_for_status()
        with open(tmp_path, "wb") as out_f:
            for chunk in resp.iter_content(chunk_size=1024 * 1024):
                if chunk:
                    out_f.write(chunk)
    df = pd.read_csv(tmp_path, usecols=USE_COLS, low_memory=False)
finally:
    tmp_path.unlink(missing_ok=True)

# 2. Tekilleştirme, 2015–2025 yılı, ücretli (Price > 0) ve inceleme filtresi
df["AppID"] = pd.to_numeric(df["AppID"], errors="coerce")
df = df.dropna(subset=["AppID"]).drop_duplicates(subset=["AppID"]).copy()
df["AppID"] = df["AppID"].astype(int)
rel_dt = pd.to_datetime(df["Release date"], format="mixed", errors="coerce")
df["Release_Date"] = rel_dt.dt.strftime("%Y-%m-%d")
df["Release_Year"] = rel_dt.dt.year
for col in ("Price", "Positive", "Negative"):
    df[col] = pd.to_numeric(df[col], errors="coerce")
mask = (
    df["Release_Year"].between(2015, 2025)
    & (df["Price"] > 0.0)
    & ((df["Positive"] + df["Negative"]) >= 1)
)
df = df.loc[mask].copy()

# 3. Oran değişkeni (P: olumlu >= %80) ve 3 ayrık tabaka (Aksiyon, Macera, RPG)
total_rev = df["Positive"] + df["Negative"]
df["High_Rating"] = ((df["Positive"] / total_rev) >= 0.80).astype(int)
df["Stratum"] = df["Genres"].apply(assign_primary_stratum)
df = df.dropna(subset=["Stratum"]).sort_values(
    by=["Stratum", "Release_Date", "AppID"]
).reset_index(drop=True)'''

SCI_TOKEN_RE = re.compile(r"(_\{[^}]+\}|\^\{[^}]+\})")


def add_sci_runs(paragraph, text: str, font_name=FONT_BODY, font_size=11, bold=False, italic=False, color=DARK_TEXT):
    """`_{...}` ifadelerini gerçek Word alt indisine, `^{...}` ifadelerini üst indisine çevirir."""
    for token in SCI_TOKEN_RE.split(str(text)):
        if not token:
            continue
        if token.startswith("_{") and token.endswith("}"):
            r = paragraph.add_run(token[2:-1])
            r.font.subscript = True
        elif token.startswith("^{") and token.endswith("}"):
            r = paragraph.add_run(token[2:-1])
            r.font.superscript = True
        else:
            r = paragraph.add_run(token)
        r.font.name = font_name
        r.font.size = Pt(font_size)
        r.font.bold = bold
        r.font.italic = italic
        if color is not None:
            r.font.color.rgb = color


def fmt_int(val) -> str:
    return f"{int(round(val)):,}".replace(",", ".")


def fmt_tr(val: float, dec: int = 4) -> str:
    s = f"{float(val):,.{dec}f}"
    return s.replace(",", "_").replace(".", ",").replace("_", ".")


def fmt_pct(val: float, dec: int = 2) -> str:
    return f"%{fmt_tr(val * 100.0, dec)}"


def fmt_ci(ci, dec: int = 4) -> str:
    return f"[{fmt_tr(ci[0], dec)} ; {fmt_tr(ci[1], dec)}]"


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=65, bottom=65, left=95, right=95):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_booktabs_borders(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
        f'<w:insideH w:val="none"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def set_cell_bottom_border(cell, sz="6", color="000000"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)


def set_cell_top_border(cell, sz="6", color="000000"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(tcBorders)


def make_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))


def make_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def add_page_number_to_run(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def enable_update_fields_on_open(doc: Document):
    settings = doc.settings.element
    update_fields = OxmlElement("w:updateFields")
    update_fields.set(qn("w:val"), "true")
    settings.append(update_fields)


# --- Native Word OMML Helpers ---
def _m_el(tag: str):
    return OxmlElement(f"m:{tag}")


def m_run(text: str, italic: bool = True):
    r = _m_el("r")
    rPr = _m_el("rPr")
    if not italic:
        sty = _m_el("sty")
        sty.set(qn("m:val"), "p")
        rPr.append(sty)
    r.append(rPr)
    w_rPr = OxmlElement("w:rPr")
    w_rFonts = OxmlElement("w:rFonts")
    w_rFonts.set(qn("w:ascii"), FONT_MATH)
    w_rFonts.set(qn("w:hAnsi"), FONT_MATH)
    w_sz = OxmlElement("w:sz")
    w_sz.set(qn("w:val"), "22")
    w_rPr.append(w_rFonts)
    w_rPr.append(w_sz)
    r.append(w_rPr)
    t = _m_el("t")
    t.text = text
    r.append(t)
    return r


def m_frac(num_nodes, den_nodes):
    f = _m_el("f")
    num = _m_el("num")
    den = _m_el("den")
    for n in num_nodes:
        num.append(n)
    for d in den_nodes:
        den.append(d)
    f.append(num)
    f.append(den)
    return f


def m_sub(base_nodes, sub_nodes):
    sSub = _m_el("sSub")
    e = _m_el("e")
    sub = _m_el("sub")
    for b in base_nodes:
        e.append(b)
    for s in sub_nodes:
        sub.append(s)
    sSub.append(e)
    sSub.append(sub)
    return sSub


def m_sup(base_nodes, sup_nodes):
    sSup = _m_el("sSup")
    e = _m_el("e")
    sup = _m_el("sup")
    for b in base_nodes:
        e.append(b)
    for s in sup_nodes:
        sup.append(s)
    sSup.append(e)
    sSup.append(sup)
    return sSup


def m_subsup(base_nodes, sub_nodes, sup_nodes):
    sSubSup = _m_el("sSubSup")
    e = _m_el("e")
    sub = _m_el("sub")
    sup = _m_el("sup")
    for b in base_nodes:
        e.append(b)
    for s in sub_nodes:
        sub.append(s)
    for sp in sup_nodes:
        sup.append(sp)
    sSubSup.append(e)
    sSubSup.append(sub)
    sSubSup.append(sup)
    return sSubSup


def m_sum(sub_nodes, sup_nodes, body_nodes):
    nary = _m_el("nary")
    naryPr = _m_el("naryPr")
    chr_el = _m_el("chr")
    chr_el.set(qn("m:val"), "∑")
    naryPr.append(chr_el)
    nary.append(naryPr)
    sub = _m_el("sub")
    sup = _m_el("sup")
    e = _m_el("e")
    for s in sub_nodes:
        sub.append(s)
    for sp in sup_nodes:
        sup.append(sp)
    for b in body_nodes:
        e.append(b)
    nary.append(sub)
    nary.append(sup)
    nary.append(e)
    return nary


def add_booktabs_table(doc: Document, headers, rows, col_widths_cm=None, right_align_cols=None, bold_last_col=False):
    """Klasik LaTeX booktabs tablosu (bölünmez: keep_with_next + cantSplit)."""
    if right_align_cols is None:
        right_align_cols = set()
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_booktabs_borders(tbl)

    hdr_row = tbl.rows[0]
    make_row_header(hdr_row)
    for j, h in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths_cm:
            cell.width = Cm(col_widths_cm[j])
        set_cell_bottom_border(cell, sz="6", color="000000")
        set_cell_margins(cell, top=60, bottom=60, left=75, right=75)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.keep_with_next = True
        add_sci_runs(p, str(h), font_name=FONT_BODY, font_size=9.5, bold=True, color=BLACK)

    last_col_idx = len(headers) - 1
    total_rows = len(tbl.rows)
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        make_row_cant_split(row)
        keep_next = (i + 1) < (total_rows - 1)
        is_total = (i == len(rows) - 1) and (str(row_data[0]) in ("Toplam", "Toplam / Genel"))
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            if col_widths_cm:
                cell.width = Cm(col_widths_cm[j])
            if is_total:
                set_cell_top_border(cell, sz="4", color="000000")
            set_cell_margins(cell, top=48, bottom=48, left=75, right=75)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if j in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            if keep_next:
                p.paragraph_format.keep_with_next = True
            is_bold = is_total or (bold_last_col and j == last_col_idx)
            add_sci_runs(p, str(val), font_name=FONT_BODY, font_size=9.5, bold=is_bold, color=DARK_TEXT)

    p_after = doc.add_paragraph()
    p_after.paragraph_format.space_before = Pt(0)
    p_after.paragraph_format.space_after = Pt(5)
    return tbl


def add_latex_equation_and_steps(doc: Document, omath_nodes, eq_num: str, math_steps=None):
    """Taslak A: Kutusu/rengi olmayan saf ortalı LaTeX denklemi + sağda (num) + altında çözüm adımları."""
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Cm(14.6)
    tbl.columns[1].width = Cm(1.4)

    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="none"/><w:bottom w:val="none"/><w:left w:val="none"/>'
        f'<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)

    c0, c1 = tbl.rows[0].cells
    c0.width = Cm(14.6)
    c1.width = Cm(1.4)
    set_cell_margins(c0, top=55, bottom=55, left=40, right=40)
    set_cell_margins(c1, top=55, bottom=55, left=20, right=20)
    c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    make_row_cant_split(tbl.rows[0])

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_before = Pt(2)
    p0.paragraph_format.space_after = Pt(2)
    if math_steps:
        p0.paragraph_format.keep_with_next = True
    oMathPara = _m_el("oMathPara")
    oMath = _m_el("oMath")
    for node in omath_nodes:
        oMath.append(node)
    oMathPara.append(oMath)
    p0._p.append(oMathPara)

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(2)
    p1.paragraph_format.space_after = Pt(2)
    if math_steps:
        p1.paragraph_format.keep_with_next = True
    add_sci_runs(p1, f"({eq_num})", font_name=FONT_BODY, font_size=10.5, bold=False, color=BLACK)

    if math_steps:
        for idx, (lhs, mid, res_val) in enumerate(math_steps):
            p_st = doc.add_paragraph()
            p_st.paragraph_format.left_indent = Cm(0.85)
            p_st.paragraph_format.space_before = Pt(4 if idx == 0 else 1)
            p_st.paragraph_format.space_after = Pt(8 if idx == len(math_steps) - 1 else 2)
            p_st.paragraph_format.line_spacing = 1.32
            if idx < len(math_steps) - 1:
                p_st.paragraph_format.keep_with_next = True
            add_sci_runs(p_st, lhs + " = ", font_name=FONT_MATH, font_size=10.5, bold=False, color=BLACK)
            if mid:
                add_sci_runs(p_st, mid + " = ", font_name=FONT_MATH, font_size=10.5, bold=False, color=DARK_TEXT)
            add_sci_runs(p_st, res_val, font_name=FONT_MATH, font_size=10.5, bold=True, color=BLACK)
    else:
        p_gap = doc.add_paragraph()
        p_gap.paragraph_format.space_after = Pt(4)


def add_heading_styled(doc: Document, text: str, level: int = 1, page_break_before: bool = False):
    h = doc.add_heading("", level=level)
    h.paragraph_format.keep_with_next = True
    if page_break_before:
        h.paragraph_format.page_break_before = True
    if level == 1:
        size = 13.5
        pPr = h._p.get_or_add_pPr()
        pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="4" w:color="000000"/></w:pBdr>')
        pPr.append(pBdr)
    elif level == 2:
        size = 12
    else:
        size = 11
    add_sci_runs(h, text, font_name=FONT_BODY, font_size=size, bold=True, color=BLACK)
    return h


def add_body_p(doc: Document, text: str, bold_prefix: str = None, space_after: int = 6, keep_with_next: bool = False):
    p = doc.add_paragraph()
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_after = Pt(space_after)
    if keep_with_next:
        p.paragraph_format.keep_with_next = True
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    if bold_prefix:
        add_sci_runs(p, bold_prefix, font_name=FONT_BODY, font_size=11, bold=True, color=BLACK)
    if text:
        add_sci_runs(p, text, font_name=FONT_BODY, font_size=11, color=DARK_TEXT)
    return p


def add_academic_note(doc: Document, title: str, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.5)
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(8)
    p.paragraph_format.line_spacing = 1.25
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:left w:val="single" w:sz="12" w:space="8" w:color="000000"/></w:pBdr>')
    pPr.append(pBdr)
    add_sci_runs(p, title + " ", font_name=FONT_BODY, font_size=10.5, bold=True, color=BLACK)
    add_sci_runs(p, text, font_name=FONT_BODY, font_size=10.5, color=DARK_TEXT)


def add_figure(doc: Document, img_path: Path, caption: str, width_cm: float = 15.0):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    r_img = p_img.add_run()
    r_img.add_picture(str(img_path), width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(8)
    add_sci_runs(p_cap, caption, font_name=FONT_BODY, font_size=9.5, italic=True, color=MUTED_TEXT)


def add_code_block(doc: Document, text: str):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Cm(16.0)
    tblPr = tbl._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        f'<w:left w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="CCCCCC"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)
    cell = tbl.rows[0].cells[0]
    cell.width = Cm(16.0)
    set_cell_shading(cell, "FAFAFA")
    set_cell_margins(cell, top=85, bottom=85, left=105, right=105)
    p = cell.paragraphs[0]
    p.paragraph_format.line_spacing = 1.08
    p.paragraph_format.space_after = Pt(0)
    r = p.add_run(text)
    r.font.name = "Consolas"
    r.font.size = Pt(7.5)
    r.font.color.rgb = DARK_TEXT


def export_docx_to_pdf(docx_path: Path, pdf_path: Path):
    """Taslak A (LaTeX/Tez) stilinde DOCX XML -> MathML HTML -> Chrome headless PDF."""
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"
    R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

    with zipfile.ZipFile(docx_path, "r") as z:
        doc_xml = etree.fromstring(z.read("word/document.xml"))
        rels_xml = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        rels = {el.get("Id"): el.get("Target") for el in rels_xml}
        media = {}
        for rid, target in rels.items():
            if target.startswith("media/"):
                data = z.read("word/" + target)
                ext = target.rsplit(".", 1)[-1].lower()
                mime = "image/png" if ext == "png" else f"image/{ext}"
                media[rid] = f"data:{mime};base64,{base64.b64encode(data).decode('ascii')}"

    def is_on(el):
        if el is None:
            return False
        return el.get(f"{W}val") not in ("0", "false", "False")

    def omml_to_mathml(el):
        tag = etree.QName(el).localname
        if tag in ("oMathPara", "oMath"):
            inner = "".join(omml_to_mathml(c) for c in el)
            return f'<math display="block" xmlns="http://www.w3.org/1998/Math/MathML">{inner}</math>' if tag == "oMath" else inner
        if tag == "r":
            txt = "".join(t.text or "" for t in el.findall(f".//{M}t"))
            sty = el.find(f"{M}rPr/{M}sty")
            is_plain = sty is not None and sty.get(f"{M}val") == "p"
            esc = html.escape(txt)
            return f"<mtext>{esc}</mtext>" if is_plain else f"<mi>{esc}</mi>"
        if tag == "f":
            num = "".join(omml_to_mathml(c) for c in el.find(f"{M}num"))
            den = "".join(omml_to_mathml(c) for c in el.find(f"{M}den"))
            return f"<mfrac><mrow>{num}</mrow><mrow>{den}</mrow></mfrac>"
        if tag == "sSub":
            e = "".join(omml_to_mathml(c) for c in el.find(f"{M}e"))
            sub = "".join(omml_to_mathml(c) for c in el.find(f"{M}sub"))
            return f"<msub><mrow>{e}</mrow><mrow>{sub}</mrow></msub>"
        if tag == "sSup":
            e = "".join(omml_to_mathml(c) for c in el.find(f"{M}e"))
            sup = "".join(omml_to_mathml(c) for c in el.find(f"{M}sup"))
            return f"<msup><mrow>{e}</mrow><mrow>{sup}</mrow></msup>"
        if tag == "sSubSup":
            e = "".join(omml_to_mathml(c) for c in el.find(f"{M}e"))
            sub = "".join(omml_to_mathml(c) for c in el.find(f"{M}sub"))
            sup = "".join(omml_to_mathml(c) for c in el.find(f"{M}sup"))
            return f"<msubsup><mrow>{e}</mrow><mrow>{sub}</mrow><mrow>{sup}</mrow></msubsup>"
        if tag == "nary":
            chr_el = el.find(f"{M}naryPr/{M}chr")
            sym = html.escape(chr_el.get(f"{M}val") if chr_el is not None else "∑")
            sub = "".join(omml_to_mathml(c) for c in el.find(f"{M}sub"))
            sup = "".join(omml_to_mathml(c) for c in el.find(f"{M}sup"))
            body = "".join(omml_to_mathml(c) for c in el.find(f"{M}e"))
            return f"<mrow><munderover><mo largeop='true'>{sym}</mo><mrow>{sub}</mrow><mrow>{sup}</mrow></munderover><mrow>{body}</mrow></mrow>"
        return "".join(omml_to_mathml(c) for c in el)

    def extract_code_text(tc):
        lines_out = []
        for p in tc.findall(f"{W}p"):
            buf = []
            for r in p.findall(f"{W}r"):
                for rc in r:
                    rtag = etree.QName(rc).localname
                    if rtag == "t":
                        buf.append(rc.text or "")
                    elif rtag == "br":
                        buf.append("\n")
                    elif rtag == "tab":
                        buf.append("    ")
            lines_out.append("".join(buf))
        return "\n".join(lines_out)

    def render_p(p, in_table=False):
        pPr = p.find(f"{W}pPr")
        styles, cls = [], []
        if pPr is not None:
            pStyle = pPr.find(f"{W}pStyle")
            if pStyle is not None:
                sv = pStyle.get(f"{W}val")
                if sv == "Heading1":
                    cls.append("h1")
                elif sv == "Heading2":
                    cls.append("h2")
                elif sv == "Heading3":
                    cls.append("h3")
            if pPr.find(f"{W}pageBreakBefore") is not None:
                styles.append("break-before:page; page-break-before:always;")
            if pPr.find(f"{W}keepNext") is not None and not in_table:
                styles.append("break-after:avoid; page-break-after:avoid;")
            pBdr = pPr.find(f"{W}pBdr")
            if pBdr is not None and pBdr.find(f"{W}left") is not None:
                cls.append("note-p")
            jc = pPr.find(f"{W}jc")
            if jc is not None:
                jv = jc.get(f"{W}val")
                if jv == "center":
                    styles.append("text-align:center;")
                elif jv == "right":
                    styles.append("text-align:right;")
                elif jv == "both":
                    styles.append("text-align:justify;")
            ind = pPr.find(f"{W}ind")
            if ind is not None and ind.get(f"{W}left") and not in_table and "note-p" not in cls:
                styles.append(f"margin-left:{int(ind.get(f'{W}left'))/20:.1f}pt;")
            sp = pPr.find(f"{W}spacing")
            if sp is not None and not in_table:
                if sp.get(f"{W}before"):
                    styles.append(f"margin-top:{int(sp.get(f'{W}before'))/20:.1f}pt;")
                if sp.get(f"{W}after"):
                    styles.append(f"margin-bottom:{int(sp.get(f'{W}after'))/20:.1f}pt;")

        parts = []
        for child in p:
            ctag = etree.QName(child).localname
            if ctag == "oMathPara":
                parts.append(omml_to_mathml(child))
            elif ctag == "r":
                blip = child.find(f".//{A}blip")
                if blip is not None:
                    rid = blip.get(f"{R}embed")
                    if rid in media:
                        parts.append(f'<img src="{media[rid]}" style="max-width:96%; height:auto; display:block; margin:4pt auto;" />')
                    continue
                rPr = child.find(f"{W}rPr")
                r_styles = []
                tag_wrap = None
                if rPr is not None:
                    if is_on(rPr.find(f"{W}b")):
                        r_styles.append("font-weight:700;")
                    if is_on(rPr.find(f"{W}i")):
                        r_styles.append("font-style:italic;")
                    col = rPr.find(f"{W}color")
                    if col is not None and col.get(f"{W}val") and col.get(f"{W}val") != "auto":
                        r_styles.append(f"color:#{col.get(f'{W}val')};")
                    sz = rPr.find(f"{W}sz")
                    if sz is not None:
                        r_styles.append(f"font-size:{int(sz.get(f'{W}val'))/2:.1f}pt;")
                    rf = rPr.find(f"{W}rFonts")
                    if rf is not None:
                        fn = rf.get(f"{W}ascii")
                        if fn == "Consolas":
                            r_styles.append("font-family:Consolas,'Courier New',monospace; white-space:pre;")
                        elif fn == "Cambria Math":
                            r_styles.append("font-family:'Cambria Math','Times New Roman',serif;")
                    va = rPr.find(f"{W}vertAlign")
                    if va is not None:
                        if va.get(f"{W}val") == "subscript":
                            tag_wrap = "sub"
                        elif va.get(f"{W}val") == "superscript":
                            tag_wrap = "sup"
                txt = ""
                for rc in child:
                    rtag = etree.QName(rc).localname
                    if rtag == "t":
                        txt += html.escape(rc.text or "")
                    elif rtag == "br":
                        txt += "<br/>"
                    elif rtag == "tab":
                        txt += "&nbsp;&nbsp;&nbsp;&nbsp;"
                if not txt:
                    continue
                inner = f"<{tag_wrap}>{txt}</{tag_wrap}>" if tag_wrap else txt
                parts.append(f'<span style="{" ".join(r_styles)}">{inner}</span>' if r_styles else inner)
        content = "".join(parts)
        if not content.strip() and not in_table:
            return ""
        cls_attr = f' class="{" ".join(cls)}"' if cls else ""
        st_attr = f' style="{" ".join(styles)}"' if styles else ""
        return f"<p{cls_attr}{st_attr}>{content}</p>"

    def render_tbl(tbl):
        rows = tbl.findall(f"{W}tr")
        is_single = len(rows) == 1 and len(rows[0].findall(f"{W}tc")) == 1
        is_eq = len(rows) == 1 and len(rows[0].findall(f"{W}tc")) == 2 and tbl.find(f".//{M}oMathPara") is not None
        if is_single:
            tc = rows[0].findall(f"{W}tc")[0]
            raw_code = html.escape(extract_code_text(tc))
            return f'<div class="code-box"><pre class="code-pre">{raw_code}</pre></div>'

        has_hdr = rows[0].find(f"{W}trPr/{W}tblHeader") is not None
        tbl_cls = "eq-table" if is_eq else "booktabs"
        out = [f'<table class="{tbl_cls}">']
        for r_idx, tr in enumerate(rows):
            out.append("<tr>")
            for tc in tr.findall(f"{W}tc"):
                tcPr = tc.find(f"{W}tcPr")
                c_styles = []
                if tcPr is not None:
                    shd = tcPr.find(f"{W}shd")
                    if shd is not None and shd.get(f"{W}fill") and shd.get(f"{W}fill") != "auto":
                        c_styles.append(f"background:#{shd.get(f'{W}fill')};")
                    tcBdr = tcPr.find(f"{W}tcBorders")
                    if tcBdr is not None:
                        if tcBdr.find(f"{W}bottom") is not None:
                            c_styles.append("border-bottom:0.8pt solid #000;")
                        if tcBdr.find(f"{W}top") is not None:
                            c_styles.append("border-top:0.6pt solid #000;")
                st = f' style="{" ".join(c_styles)}"' if c_styles else ""
                cell_html = "".join(render_p(p, in_table=True) for p in tc.findall(f"{W}p"))
                tag = "th" if (tbl_cls == "booktabs" and has_hdr and r_idx == 0) else "td"
                out.append(f"<{tag}{st}>{cell_html}</{tag}>")
            out.append("</tr>")
        out.append("</table>")
        return "".join(out)

    body = doc_xml.find(f"{W}body")
    html_parts = []
    for el in body:
        tag = etree.QName(el).localname
        if tag == "p":
            h = render_p(el)
            if h:
                html_parts.append(h)
        elif tag == "tbl":
            html_parts.append(render_tbl(el))

    full_html = f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="utf-8"/>
<style>
@page {{
  size: A4;
  margin: 2.3cm 2.3cm 2.4cm 2.3cm;
  @bottom-right {{
    content: "Sayfa " counter(page);
    font-family: 'Times New Roman', Georgia, serif;
    font-size: 9.5pt;
    color: #333333;
  }}
}}
@page :first {{
  @bottom-right {{ content: none; }}
}}
body {{ font-family: 'Times New Roman', Georgia, serif; font-size: 11pt; line-height: 1.38; color: #111; margin: 0; font-weight: 400; }}
p {{ margin: 0 0 7pt 0; }}
p.h1 {{ margin: 0 0 10pt 0; border-bottom: 1pt solid #000; padding-bottom: 3pt; break-after: avoid; page-break-after: avoid; }}
p.h2 {{ margin: 10pt 0 6pt 0; break-after: avoid; page-break-after: avoid; }}
p.note-p {{ border-left: 1.5pt solid #000; padding-left: 10pt; margin: 8pt 0 10pt 8pt; }}
table {{ width: 100%; border-collapse: collapse; margin: 6pt 0 10pt 0; }}
table.booktabs {{ border-top: 1.4pt solid #000; border-bottom: 1.4pt solid #000; break-inside: avoid; page-break-inside: avoid; }}
table.booktabs th, table.booktabs td {{ padding: 4.5pt 5.5pt; vertical-align: middle; font-weight: 400; text-align: left; }}
table.booktabs tr {{ break-inside: avoid; page-break-inside: avoid; }}
table.eq-table {{ border: none; margin: 6pt 0 3pt 0; break-inside: avoid; page-break-inside: avoid; break-after: avoid; page-break-after: avoid; }}
table.eq-table td {{ padding: 4pt 2pt; vertical-align: middle; border: none; }}
table.eq-table td:last-child {{ width: 38pt; text-align: right; }}
div.code-box {{ border: 0.6pt solid #CCC; background: #FAFAFA; padding: 7pt 9pt; margin: 4pt 0 10pt 0; break-inside: avoid; page-break-inside: avoid; }}
pre.code-pre {{ font-family: Consolas, 'Courier New', monospace; font-size: 7.5pt; line-height: 1.19; margin: 0; white-space: pre; color: #111; }}
math {{ font-family: 'Cambria Math', 'Times New Roman', serif; font-size: 11.5pt; }}
sub, sup {{ font-size: 74%; line-height: 0; }}
</style>
</head>
<body>
{"".join(html_parts)}
</body>
</html>"""

    tmp_html = Path(tempfile.gettempdir()) / "ist309_latex_tmp.html"
    tmp_html.write_text(full_html, encoding="utf-8")
    chrome = r"C:\Program Files\Google\Chrome\Application\chrome.exe"
    subprocess.run([
        chrome, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
        f"--print-to-pdf={pdf_path}", tmp_html.as_uri()
    ], check=True, timeout=30)
    tmp_html.unlink(missing_ok=True)


def detect_section_pages(pdf_path: Path):
    markers = [
        ("s1", "1.SORU:"),
        ("s2", "2.SORU:"),
        ("s3", "3.SORU:"),
        ("s4", "4.SORU:"),
        ("s5", "5.SORU:"),
        ("sonuc", "GENELDEĞERLENDİRME"),
        ("kaynaklar", "KAYNAKLAR"),
        ("ekler", "EKLER"),
    ]
    found = {}
    reader = PdfReader(str(pdf_path))
    for i, pg in enumerate(reader.pages):
        if i < 2:
            continue
        txt = re.sub(r"\s+", "", (pg.extract_text() or "").upper())
        for key, m in markers:
            if key not in found and m in txt:
                found[key] = str(i + 1)
    return found


def build_docx(page_map=None):
    with open(RESULTS_JSON, "r", encoding="utf-8") as f:
        res = json.load(f)

    s1, s2, s3, s4, s5, clean = (
        res["soru1"], res["soru2"], res["soru3"], res["soru4"], res["soru5"], res["cleaning"]
    )
    pm = page_map or {}
    st0, st1, st2 = s1["strata"]

    doc = Document()
    enable_update_fields_on_open(doc)

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)
    section.different_first_page_header_footer = True

    normal_style = doc.styles["Normal"]
    normal_style.font.name = FONT_BODY
    normal_style.font.size = Pt(11)
    normal_style.font.color.rgb = DARK_TEXT

    hdr = section.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_sci_runs(
        hp,
        "Hacettepe Üniversitesi İstatistik Bölümü — İST-309-02 Örnekleme Ödevi",
        font_name=FONT_BODY, font_size=8.5, italic=True, color=MUTED_TEXT,
    )

    ftr = section.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_sci_runs(fp, "Sayfa ", font_name=FONT_BODY, font_size=9.5, color=MUTED_TEXT)
    fr_num = fp.add_run()
    fr_num.font.name = FONT_BODY
    fr_num.font.size = Pt(9.5)
    fr_num.font.color.rgb = MUTED_TEXT
    add_page_number_to_run(fr_num)

    # =========================================================================
    # KAPAK SAYFASI (Taslak A — Klasik Siyah-Beyaz Tez Kapağı)
    # =========================================================================
    for text, size, bold, sp_after in [
        ("T.C.", 14, True, 4),
        ("HACETTEPE ÜNİVERSİTESİ", 16, True, 4),
        ("FEN FAKÜLTESİ", 14, True, 4),
        ("İSTATİSTİK BÖLÜMÜ", 14, True, 36),
        ("İST-309-02 ÖRNEKLEME", 17, True, 6),
        ("DÖNEM ÖDEVİ RAPORU", 14, True, 28),
        (
            "Steam Platformundaki Aksiyon, Macera ve RPG Oyunlarının (2015–2025) Fiyat ve\n"
            "Olumlu İnceleme Oranlarının TRÖ, BRÖ ve Sistematik Örnekleme ile Analizi",
            13,
            True,
            44,
        ),
    ]:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(sp_after)
        add_sci_runs(p, text, font_name=FONT_BODY, font_size=size, bold=bold, color=BLACK)

    cover_tbl = doc.add_table(rows=4, cols=2)
    cover_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cover_tbl.autofit = False
    set_booktabs_borders(cover_tbl)
    cover_info = [
        ("Dersin Öğretim Üyesi", "Prof. Dr. Sevil Bacanlı"),
        ("Hazırlayan", "Osman Karatay"),
        ("Öğrenci Numarası", "—"),
        ("Kapsam ve Tohum", f"Aksiyon, Macera, RPG (l = {s1['l']}, N = {fmt_int(s1['N'])}) | seed = {res['seed']}"),
    ]
    for idx, (k, v) in enumerate(cover_info):
        row = cover_tbl.rows[idx]
        make_row_cant_split(row)
        c0, c1 = row.cells
        c0.width = Cm(5.5)
        c1.width = Cm(10.5)
        set_cell_margins(c0, top=80, bottom=80, left=90, right=90)
        set_cell_margins(c1, top=80, bottom=80, left=90, right=90)
        add_sci_runs(c0.paragraphs[0], k, font_name=FONT_BODY, font_size=10.5, bold=True, color=BLACK)
        add_sci_runs(c1.paragraphs[0], v, font_name=FONT_BODY, font_size=10.5, color=DARK_TEXT)

    # =========================================================================
    # İÇİNDEKİLER DİZİNİ (Özel Sayfa — Sayfa 2, Sayfa Numaralı)
    # =========================================================================
    add_heading_styled(doc, "İÇİNDEKİLER", level=1, page_break_before=True)
    toc_rows = [
        ("1. Soru: Araştırma Kurgusu ve Temel Örnekleme Tanımları",
         f"Aksiyon, Macera, RPG (l = {s1['l']}), N = {fmt_int(s1['N'])}, Y ve P", pm.get("s1", "-")),
        ("2. Soru: TRÖ Örneklem Büyüklüğü ve Neyman Dağıtımı",
         f"t = {fmt_tr(s2['t'], 2)}, d = {fmt_tr(s2['d'], 2)} USD, n = {fmt_int(s2['n'])} ve Teorem 4.5", pm.get("s2", "-")),
        ("3. Soru: TRÖ Tahminleri ve Varyans Tahminleri",
         "ȳ_{tb}, Ŷ_{tb}, p_{tb}, Â_{tb} ve RPG (h = 3) alt-kitle tahminleri", pm.get("s3", "-")),
        ("4. Soru: Tek Tabakada Basit Rastgele Örnekleme (BRÖ)",
         f"{s4['target_stratum']} (N_{{yeni}} = {fmt_int(s4['N_yeni'])}), süreklilik düzeltmeli oran GA", pm.get("s4", "-")),
        ("5. Soru: 3'te Bir Sistematik Örnekleme (k = 3)",
         "Başlangıç = 2. birim, Teorem 7.1–7.3 ile kesin sistematik varyans", pm.get("s5", "-")),
        ("Sonuç ve Genel Değerlendirme",
         "TRÖ, BRÖ ve Sistematik örneklemenin karşılaştırmalı değerlendirmesi", pm.get("sonuc", "-")),
        ("Kaynaklar",
         "Kuramsal kaynaklar ve veri seti bilgisi", pm.get("kaynaklar", "-")),
        ("Ekler (Ek A, Ek B, Ek C)",
         "Veri alma kodu, ham yazılım çıktıları ve örneklem gözlemleri", pm.get("ekler", "-")),
    ]
    add_booktabs_table(
        doc,
        ["Bölüm", "İçerik Özeti", "Sayfa"],
        toc_rows,
        col_widths_cm=[7.0, 7.4, 1.6],
        right_align_cols={2},
        bold_last_col=True,
    )

    # =========================================================================
    # SORU 1
    # =========================================================================
    add_heading_styled(doc, "1. SORU: ARAŞTIRMA KURGUSU VE TEMEL ÖRNEKLEME TANIMLARI", level=1, page_break_before=True)
    add_heading_styled(doc, "1.1 Araştırma Konusu ve Veri Kaynağı", level=2)
    add_body_p(
        doc,
        "Bu çalışmanın konusu, Steam dijital oyun platformunda 2015–2025 yılları arasında yayınlanmış, ücretli ve "
        "inceleme verisi eksiksiz olan Aksiyon (Action), Macera (Adventure) ve Rol Yapma (RPG) kategorilerindeki "
        "oyunların satış fiyatları (USD) ile olumlu inceleme başarı oranlarının (≥ %80) Tabakalı Rastgele Örnekleme "
        "(TRÖ), Basit Rastgele Örnekleme (BRÖ) ve Sistematik Örnekleme yöntemleriyle tahmin edilmesidir.",
    )
    add_body_p(
        doc,
        "Veri kaynağı olarak Hugging Face platformunda açık erişimli olarak sunulan güncel "
        f"'FronkonGames/steam-games-dataset' veri seti (games.csv, ham {fmt_int(clean['raw_count'])} kayıt) kullanılmıştır.",
        bold_prefix="Veri Kaynağı: ",
    )

    add_heading_styled(doc, "1.2 Veri Temizleme Süreci ve Ayrık Tabaka Oluşturma", level=2)
    add_body_p(
        doc,
        "Her oyunun yalnızca tek bir tabakaya atanmasını sağlamak amacıyla 'Genres' sütunundaki virgülle ayrılmış "
        "tür listesi taranmış, oyunun birincil (ilk) standart oyun türü belirlenmiştir. Araştırma kapsamı gereği "
        "birincil türü Aksiyon, Macera veya Rol Yapma (RPG) olan oyunlar kitleye dahil edilmiş; diğer türler ve "
        "oyun-dışı yazılımlar kitleden çıkarılmıştır. Soru 4 ve 5'te kullanılacak hedef tabaka (Rol Yapma (RPG)) "
        f"büyüklüğü N_{{3}} = {fmt_int(s4['N_yeni'])} (= 3 × {fmt_int(s5['n_sis'])}) doğal olarak 3'ün tam katı olduğundan "
        "ek birim çıkarılmasına gerek kalmamıştır.",
    )
    clean_rows = [
        [c["adim"].replace("N_h mod 3 = 0", "N_{h} ≡ 0 (mod 3)"), fmt_int(c["kalan"]), fmt_int(c["elenen"])]
        for c in clean["cleaning_log"]
    ]
    add_booktabs_table(
        doc,
        ["Temizleme / Filtreleme Adımı", "Kalan Kayıt", "Elenen Kayıt"],
        clean_rows,
        col_widths_cm=[10.4, 2.8, 2.8],
        right_align_cols={1, 2},
    )

    add_heading_styled(doc, "1.3 Temel Örnekleme Kavramlarının Tanımları", level=2)
    defs = [
        ("Kitle (Evren): ",
         "2015–2025 yılları arasında Steam'de yayınlanan, satış fiyatı > 0 USD olan, en az 1 kullanıcı incelemesine "
         "sahip ve birincil ana türü Aksiyon, Macera veya Rol Yapma (RPG) olan tüm oyunların oluşturduğu sonlu topluluktur."),
        ("Kitle Büyüklüğü (N): ",
         f"Filtreleme ve ayrık tabaka ataması sonrasında kesin kitle büyüklüğü N = {fmt_int(s1['N'])} oyundur."),
        ("Kitle Birimi ve Örneklem Birimi: ",
         "Steam platformunda benzersiz AppID numarası ile tanımlanan her bir ücretli oyun."),
        ("Örneklem (n): ",
         f"TRÖ'de Neyman dağıtımı ile seçilen n = {fmt_int(s2['n'])} oyun; Soru 4'te BRÖ ile n_{{yeni}} = {fmt_int(s4['n_yeni'])} "
         f"oyun; Soru 5'te k = 3 sistematik örnekleme ile n_{{sis}} = {fmt_int(s5['n_sis'])} oyun."),
        ("Tabakalar (l = 3 ve N_{h}): ",
         f"Birbirinden tamamen ayrık 3 ana kategori: Aksiyon (N_{{1}} = {fmt_int(st0['N_h'])}), "
         f"Macera (N_{{2}} = {fmt_int(st1['N_h'])}) ve Rol Yapma (RPG) (N_{{3}} = {fmt_int(st2['N_h'])})."),
        ("Tahmin Edilecek Değişken (Y): ",
         f"Oyun satış fiyatı (USD). Kitle parametreleri: Ȳ = {fmt_tr(s1['Y_bar'], 4)} USD, "
         f"S = {fmt_tr(s1['S_pop'], 4)} USD (S^{{2}} = {fmt_tr(s1['S_pop_sq'], 4)}) ve "
         f"Y = {fmt_tr(s1['Y_total'], 2)} USD'dir."),
        ("Oran Değişkeni (P): ",
         f"Olumlu inceleme oranının %80 ve üzerinde olması (1: istenen özelliğe sahip, 0: aksi hâlde). Kitlede "
         f"A = {fmt_int(s1['A_total'])} oyun bu koşulu sağlamaktadır (P = A / N = {fmt_tr(s1['P_pop'], 6)}, {fmt_pct(s1['P_pop'])})."),
    ]
    for prefix, body in defs:
        add_body_p(doc, body, bold_prefix=prefix, space_after=4)

    s1_rows = []
    for st in s1["strata"]:
        s1_rows.append([
            st["Stratum"], fmt_int(st["N_h"]), fmt_tr(st["W_h"], 6),
            fmt_tr(st["Y_bar_h"], 4), fmt_tr(st["S_h"], 4),
            fmt_int(st["A_h"]), fmt_tr(st["P_h"], 4),
        ])
    s1_rows.append([
        "Toplam / Genel", fmt_int(s1["N"]), fmt_tr(1.0, 6),
        fmt_tr(s1["Y_bar"], 4), fmt_tr(s1["S_pop"], 4),
        fmt_int(s1["A_total"]), fmt_tr(s1["P_pop"], 4),
    ])
    add_booktabs_table(
        doc,
        ["Tabaka (h)", "N_{h}", "Ağırlık (W_{h})", "Ȳ_{h} (USD)", "S_{h} (USD)", "A_{h} (≥ %80)", "P_{h}"],
        s1_rows,
        col_widths_cm=[3.4, 1.8, 2.2, 2.3, 2.3, 2.0, 2.0],
        right_align_cols={1, 2, 3, 4, 5, 6},
    )

    # =========================================================================
    # SORU 2
    # =========================================================================
    add_heading_styled(doc, "2. SORU: TABAKALI RASTGELE ÖRNEKLEME (TRÖ) ÖRNEKLEM BÜYÜKLÜĞÜ VE DAĞITIM", level=1, page_break_before=True)
    add_heading_styled(doc, "2.1 Güven Düzeyi, Hoşgörü Miktarı ve Dağıtım Yöntemi Seçimi", level=2)
    add_body_p(
        doc,
        f"Ortalama tahmin edicisinin kitle ortalaması Ȳ etrafında normal dağılım gösterdiği varsayımı altında %95 güven "
        f"düzeyi (α = {fmt_tr(0.05, 2)}) için tablo değeri t = {fmt_tr(s2['t'], 2)} alınmıştır. Kitle ortalaması "
        f"tahmini için hoşgörü miktarı d = {fmt_tr(s2['d'], 2)} USD olarak belirlenmiş; hedeflenen varyans değeri "
        f"V = (d / t)^{{2}} = ({fmt_tr(s2['d'], 2)} / {fmt_tr(s2['t'], 2)})^{{2}} = {fmt_tr(s2['V'], 8)} bulunmuştur.",
    )
    add_body_p(
        doc,
        f"Teorem 4.5 uyarınca tabaka örneklem büyüklükleri (n_{{h}}), tabaka büyüklükleri (N_{{h}}) ve tabaka birim "
        f"başına standart sapmaları (S_{{h}}) ile doğru orantılı çekilirse varyans en küçük kılınabilir. Bu çalışmada "
        f"tüm tabakalarda bir birimi inceleme gideri eşit (m_{{1}} = m_{{2}} = m_{{3}} = m) olduğundan, Sonuç 4.14 "
        f"gereği Neyman Dağıtımı seçilmiştir. Tabaka standart sapmaları Macera ({fmt_tr(st1['S_h'], 4)} USD), "
        f"RPG ({fmt_tr(st2['S_h'], 4)} USD) ve Aksiyon ({fmt_tr(st0['S_h'], 4)} USD) arasında farklılık gösterdiğinden "
        f"(Sonuç 4.15'teki Orantılı Dağıtım ancak tabaka standart sapmaları da eşit olduğunda en iyi dağıtımdır), "
        f"aynı n = {fmt_int(s2['n'])} büyüklüğü için Teorem 4.3 ile hesaplanan Neyman dağıtımı teorik varyansı "
        f"(V_{{Neyman}}(ȳ_{{tb}}) = {fmt_tr(s2['V_theory_neyman'], 6)}), Orantılı dağıtımın teorik varyansından "
        f"(V_{{Orantılı}}(ȳ_{{tb}}) = {fmt_tr(s2['V_theory_prop'], 6)}) daha küçük çıkmıştır. Dolayısıyla Neyman "
        f"dağıtımı daha duyarlı sonuç vermektedir.",
    )

    add_heading_styled(doc, "2.2 Örneklem Genişliği ve Neyman Dağıtımı Hesaplamaları", level=2)
    eq1 = [
        m_run("n = ", False),
        m_frac(
            [m_sup([m_run("(", False), m_sum([m_run("h=1", False)], [m_run("l")], [m_sub([m_run("W")], [m_run("h")]), m_sub([m_run("S")], [m_run("h")])]), m_run(")", False)], [m_run("2", False)])],
            [m_run("V + ", False), m_frac([m_run("1", False)], [m_run("N")]), m_sum([m_run("h=1", False)], [m_run("l")], [m_sub([m_run("W")], [m_run("h")]), m_subsup([m_run("S")], [m_run("h")], [m_run("2", False)])])]
        ),
        m_run(" ,    ", False),
        m_sub([m_run("k")], [m_run("h")]),
        m_run(" = ", False),
        m_frac(
            [m_sub([m_run("W")], [m_run("h")]), m_sub([m_run("S")], [m_run("h")])],
            [m_sum([m_run("h=1", False)], [m_run("l")], [m_sub([m_run("W")], [m_run("h")]), m_sub([m_run("S")], [m_run("h")])])]
        ),
    ]
    add_latex_equation_and_steps(
        doc,
        eq1,
        "1",
        math_steps=[
            ("∑ W_{h} S_{h}", "", f"{fmt_tr(s2['sum_Wh_Sh'], 4)}   ;   ∑ W_{{h}} S_{{h}}^{{2}} = {fmt_tr(s2['sum_Wh_Sh2'], 4)}"),
            ("V", f"({fmt_tr(s2['d'], 2)} / {fmt_tr(s2['t'], 2)})^{{2}}", fmt_tr(s2["V"], 8)),
            ("n_{ham}", f"({fmt_tr(s2['sum_Wh_Sh'], 4)})^{{2}} / ({fmt_tr(s2['V'], 8)} + {fmt_tr(s2['sum_Wh_Sh2'], 4)} / {fmt_int(s1['N'])})", fmt_tr(s2["n_ham"], 4)),
            ("n", f"⌈{fmt_tr(s2['n_ham'], 4)}⌉", fmt_int(s2["n"])),
        ],
    )

    eq2 = [
        m_sub([m_run("n")], [m_run("h")]),
        m_run(" = n · ", False),
        m_frac(
            [m_sub([m_run("N")], [m_run("h")]), m_sub([m_run("S")], [m_run("h")])],
            [m_sum([m_run("h=1", False)], [m_run("l")], [m_sub([m_run("N")], [m_run("h")]), m_sub([m_run("S")], [m_run("h")])])]
        ),
    ]
    add_latex_equation_and_steps(
        doc,
        eq2,
        "2",
        math_steps=[
            ("∑ N_{h} S_{h}", f"{fmt_tr(st0['N_h_S_h'], 1)} + {fmt_tr(st1['N_h_S_h'], 1)} + {fmt_tr(st2['N_h_S_h'], 1)}", fmt_tr(s2["sum_Nh_Sh"], 2)),
            ("n_{1}", f"{fmt_int(s2['n'])} × ({fmt_tr(st0['N_h_S_h'], 1)} / {fmt_tr(s2['sum_Nh_Sh'], 2)}) = {fmt_tr(st0['n_h_neyman_exact'], 2)}", fmt_int(st0["n_h_neyman"])),
            ("n_{2}", f"{fmt_int(s2['n'])} × ({fmt_tr(st1['N_h_S_h'], 1)} / {fmt_tr(s2['sum_Nh_Sh'], 2)}) = {fmt_tr(st1['n_h_neyman_exact'], 2)}", fmt_int(st1["n_h_neyman"])),
            ("n_{3}", f"{fmt_int(s2['n'])} × ({fmt_tr(st2['N_h_S_h'], 1)} / {fmt_tr(s2['sum_Nh_Sh'], 2)}) = {fmt_tr(st2['n_h_neyman_exact'], 2)}", fmt_int(st2["n_h_neyman"])),
        ],
    )

    s2_rows = []
    for st in s1["strata"]:
        s2_rows.append([
            st["Stratum"], fmt_int(st["N_h"]), fmt_tr(st["S_h"], 4), fmt_tr(st["k_h_neyman"], 4),
            fmt_tr(st["n_h_neyman_exact"], 2), fmt_int(st["n_h_neyman"]), fmt_int(st["n_h_prop"]),
        ])
    s2_rows.append([
        "Toplam", fmt_int(s1["N"]), "—", fmt_tr(1.0, 4), fmt_tr(float(s2["n"]), 2), fmt_int(s2["n"]), fmt_int(s2["n"]),
    ])
    add_booktabs_table(
        doc,
        ["Tabaka (h)", "N_{h}", "S_{h}", "k_{h} (Neyman)", "n_{h} (Kesirli)", "n_{h} (Neyman)", "n_{h} (Orantılı)"],
        s2_rows,
        col_widths_cm=[3.2, 1.8, 2.0, 2.2, 2.2, 2.3, 2.3],
        right_align_cols={1, 2, 3, 4, 5, 6},
    )

    add_figure(
        doc,
        GRAPH_DIR / "fig1_tabaka_dagilimi.png",
        "Şekil 1: 3 Kategorili Kitlede Tabaka Büyüklüğü (N_{h}) ile Neyman ve Orantılı Dağıtım Karşılaştırması",
    )
    add_figure(
        doc,
        GRAPH_DIR / "fig2_tabaka_fiyat_oran.png",
        "Şekil 2: Tabakalara Göre Ortalama Oyun Fiyatı (Ȳ_{h}, USD; hata çubukları sonlu kitle düzeltmeli ±1 standart "
        "hata, SH(ȳ_{h}) = √[(1 − f_{h}) S_{h}^{2} / n_{h}]) ve ≥ %80 Olumlu İnceleme Oranı (P_{h})",
    )

    # =========================================================================
    # SORU 3
    # =========================================================================
    add_heading_styled(doc, "3. SORU: TABAKALI RASTGELE ÖRNEKLEME TAHMİNLERİ VE VARYANSLARI", level=1, page_break_before=True)
    add_body_p(
        doc,
        f"Her bir tabakaya BRÖ uygulanarak (seed = {res['seed']}) çekilen n = {fmt_int(s2['n'])} birimlik örneklemin "
        f"tabaka bazlı istatistikleri aşağıda verilmiştir. Teorem 4.1 uyarınca TRÖ'de ortalama ve toplam tahmin edicileri yansızdır.",
    )
    s3_rows = []
    for st in s3["strata_sample"]:
        s3_rows.append([
            st["Stratum"], fmt_int(st["N_h"]), fmt_int(st["n_h"]), fmt_tr(st["f_h"], 4),
            fmt_tr(st["y_bar_h"], 4), fmt_tr(st["s_h_sq"], 4), fmt_int(st["a_h"]), fmt_tr(st["p_h"], 4),
        ])
    add_booktabs_table(
        doc,
        ["Tabaka (h)", "N_{h}", "n_{h}", "f_{h} = n_{h}/N_{h}", "ȳ_{h}", "s_{h}^{2}", "a_{h}", "p_{h}"],
        s3_rows,
        col_widths_cm=[3.0, 1.7, 1.4, 2.0, 2.0, 2.2, 1.5, 2.2],
        right_align_cols={1, 2, 3, 4, 5, 6, 7},
    )

    add_heading_styled(doc, "3.1 Kitle Ortalaması ve Toplamı Tahminleri", level=2)
    eq3 = [
        m_sub([m_run("ȳ")], [m_run("tb")]),
        m_run(" = ", False),
        m_sum([m_run("h=1", False)], [m_run("l")], [m_sub([m_run("W")], [m_run("h")]), m_sub([m_run("ȳ")], [m_run("h")])]),
        m_run(" ,    v(", False),
        m_sub([m_run("ȳ")], [m_run("tb")]),
        m_run(") = ", False),
        m_sum(
            [m_run("h=1", False)],
            [m_run("l")],
            [
                m_subsup([m_run("W")], [m_run("h")], [m_run("2", False)]),
                m_run("(1 − ", False),
                m_sub([m_run("f")], [m_run("h")]),
                m_run(")", False),
                m_frac([m_subsup([m_run("s")], [m_run("h")], [m_run("2", False)])], [m_sub([m_run("n")], [m_run("h")])]),
            ],
        ),
    ]
    add_latex_equation_and_steps(
        doc,
        eq3,
        "3",
        math_steps=[
            ("ȳ_{tb}", "∑(W_{h} · ȳ_{h})", f"{fmt_tr(s3['y_bar_tb'], 4)} USD"),
            ("v(ȳ_{tb})", "∑ W_{h}^{2}(1 − f_{h})(s_{h}^{2} / n_{h})", fmt_tr(s3["v_y_bar_tb"], 6)),
            ("sh(ȳ_{tb})", f"√{fmt_tr(s3['v_y_bar_tb'], 6)}", f"{fmt_tr(s3['sh_y_bar_tb'], 4)} USD"),
            ("%95 GA(Ȳ)", f"{fmt_tr(s3['y_bar_tb'], 4)} ± 1,96({fmt_tr(s3['sh_y_bar_tb'], 4)})", f"{fmt_ci(s3['ci_y_bar_tb'], 4)} USD"),
        ],
    )

    eq4 = [
        m_sub([m_run("Ŷ")], [m_run("tb")]),
        m_run(" = N ", False),
        m_sub([m_run("ȳ")], [m_run("tb")]),
        m_run(" ,    v(", False),
        m_sub([m_run("Ŷ")], [m_run("tb")]),
        m_run(") = ", False),
        m_sup([m_run("N")], [m_run("2", False)]),
        m_run(" v(", False),
        m_sub([m_run("ȳ")], [m_run("tb")]),
        m_run(")", False),
    ]
    add_latex_equation_and_steps(
        doc,
        eq4,
        "4",
        math_steps=[
            ("Ŷ_{tb}", f"{fmt_int(s1['N'])} × {fmt_tr(s3['y_bar_tb'], 4)}", f"{fmt_tr(s3['Y_hat_tb'], 2)} USD"),
            ("v(Ŷ_{tb})", f"({fmt_int(s1['N'])})^{{2}} × {fmt_tr(s3['v_y_bar_tb'], 6)}", fmt_tr(s3["v_Y_hat_tb"], 2)),
            ("sh(Ŷ_{tb})", "√v(Ŷ_{tb})", f"{fmt_tr(s3['sh_Y_hat_tb'], 2)} USD"),
            ("%95 GA(Y)", f"{fmt_tr(s3['Y_hat_tb'], 2)} ± 1,96({fmt_tr(s3['sh_Y_hat_tb'], 2)})", f"{fmt_ci(s3['ci_Y_hat_tb'], 2)} USD"),
        ],
    )

    add_heading_styled(doc, "3.2 Belli Özelliğe Sahip Birim Oranı ve Sayısı Tahminleri", level=2)
    eq5 = [
        m_sub([m_run("p")], [m_run("tb")]),
        m_run(" = ", False),
        m_sum([m_run("h=1", False)], [m_run("l")], [m_sub([m_run("W")], [m_run("h")]), m_sub([m_run("p")], [m_run("h")])]),
        m_run(" ,    v(", False),
        m_sub([m_run("p")], [m_run("tb")]),
        m_run(") = ", False),
        m_sum(
            [m_run("h=1", False)],
            [m_run("l")],
            [
                m_subsup([m_run("W")], [m_run("h")], [m_run("2", False)]),
                m_run("(1 − ", False),
                m_sub([m_run("f")], [m_run("h")]),
                m_run(")", False),
                m_frac([m_sub([m_run("p")], [m_run("h")]), m_sub([m_run("q")], [m_run("h")])], [m_sub([m_run("n")], [m_run("h")]), m_run(" − 1", False)]),
            ],
        ),
    ]
    add_latex_equation_and_steps(
        doc,
        eq5,
        "5",
        math_steps=[
            ("p_{tb}", "∑(W_{h} · p_{h})", f"{fmt_tr(s3['p_tb'], 6)} ({fmt_pct(s3['p_tb'])})"),
            ("v(p_{tb})", "∑ W_{h}^{2}(1 − f_{h})(p_{h}q_{h} / (n_{h} − 1))", fmt_tr(s3["v_p_tb"], 8)),
            ("sh(p_{tb})", f"√{fmt_tr(s3['v_p_tb'], 8)}", fmt_tr(s3["sh_p_tb"], 6)),
        ],
    )

    eq6 = [
        m_sub([m_run("Â")], [m_run("tb")]),
        m_run(" = N ", False),
        m_sub([m_run("p")], [m_run("tb")]),
        m_run(" ,    v(", False),
        m_sub([m_run("Â")], [m_run("tb")]),
        m_run(") = ", False),
        m_sup([m_run("N")], [m_run("2", False)]),
        m_run(" v(", False),
        m_sub([m_run("p")], [m_run("tb")]),
        m_run(")", False),
    ]
    add_latex_equation_and_steps(
        doc,
        eq6,
        "6",
        math_steps=[
            ("Â_{tb}", f"{fmt_int(s1['N'])} × {fmt_tr(s3['p_tb'], 6)}", f"{fmt_tr(s3['A_hat_tb'], 2)} oyun"),
            ("v(Â_{tb})", f"({fmt_int(s1['N'])})^{{2}} × {fmt_tr(s3['v_p_tb'], 8)}", fmt_tr(s3["v_A_hat_tb"], 2)),
            ("sh(Â_{tb})", "√v(Â_{tb})", f"{fmt_tr(s3['sh_A_hat_tb'], 2)} oyun"),
        ],
    )

    s3_summary = [
        ["Ortalama Fiyat (ȳ_{tb})", f"{fmt_tr(s3['y_bar_tb'], 4)} USD", fmt_tr(s3["v_y_bar_tb"], 6), fmt_tr(s3["sh_y_bar_tb"], 4),
         fmt_ci(s3["ci_y_bar_tb"], 4), f"{fmt_tr(s1['Y_bar'], 4)} USD (Kapsar)"],
        ["Toplam Fiyat (Ŷ_{tb})", f"{fmt_tr(s3['Y_hat_tb'], 2)} USD", fmt_tr(s3["v_Y_hat_tb"], 2), fmt_tr(s3["sh_Y_hat_tb"], 2),
         fmt_ci(s3["ci_Y_hat_tb"], 2), f"{fmt_tr(s1['Y_total'], 2)} USD (Kapsar)"],
        ["Olumlu Oran ≥ %80 (p_{tb})", fmt_tr(s3["p_tb"], 6), fmt_tr(s3["v_p_tb"], 8), fmt_tr(s3["sh_p_tb"], 6),
         "—", fmt_tr(s1["P_pop"], 6)],
        ["Birim Sayısı (Â_{tb})", fmt_tr(s3["A_hat_tb"], 2), fmt_tr(s3["v_A_hat_tb"], 2), fmt_tr(s3["sh_A_hat_tb"], 2),
         "—", fmt_int(s1["A_total"])],
    ]
    add_booktabs_table(
        doc,
        ["Parametre", "TRÖ Tahmini", "Varyans Tahmini", "sh(·)", "%95 Güven Sınırları", "Gerçek Değer"],
        s3_summary,
        col_widths_cm=[3.2, 2.5, 2.6, 1.9, 3.4, 2.4],
        right_align_cols={1, 2, 3},
    )
    add_body_p(
        doc,
        "Not: Tabloda '—' ile gösterilen p_{tb} ve Â_{tb} satırları için TRÖ'de ayrı güven sınırı formülü "
        "tanımlanmadığından yalnızca nokta tahmini, varyans ve standart hata raporlanmıştır. Sonuç 4.13 gereği "
        "s_{h}^{2} = [n_{h}/(n_{h}−1)] p_{h}q_{h} kullanıldığından v(p_{tb}) ve v(Â_{tb}) yansız varyans tahmin "
        "edicileridir; ortalama ve toplam %95 güven sınırları gerçek kitle değerlerini (Ȳ ve Y) kapsamaktadır.",
        space_after=6,
    )

    # --- 3.3 TRÖ İçinden RPG Tabakası (h = 3) Alt-Kitle Tahminleri ---
    rpg_tro = s3["rpg_stratum"]
    add_heading_styled(doc, "3.3 Rol Yapma (RPG) Tabakası İçin Alt-Kitle Tahminleri (h = 3)", level=2)
    add_body_p(
        doc,
        f"TRÖ'de her bir tabakaya BRÖ uygulandığından, Soru 4 ve Soru 5'teki yöntemlerle aynı kitle "
        f"(N_{{3}} = {fmt_int(rpg_tro['N_h'])}) üzerinde doğrudan karşılaştırma yapılabilmesi amacıyla Rol Yapma (RPG) "
        f"tabakasının (n_{{3}} = {fmt_int(rpg_tro['n_h'])}, f_{{3}} = {fmt_tr(rpg_tro['f_h'], 4)}, "
        f"1 − f_{{3}} = {fmt_tr(rpg_tro['fpc_h'], 4)}) ortalama, toplam, oran ve birim sayısı tahminleri ile varyansları "
        f"ayrıca hesaplanmıştır:",
    )
    eq7_rpg = [
        m_run("v(", False),
        m_sub([m_run("ȳ")], [m_run("3", False)]),
        m_run(") = (1 − ", False),
        m_sub([m_run("f")], [m_run("3", False)]),
        m_run(")", False),
        m_frac([m_subsup([m_run("s")], [m_run("3", False)], [m_run("2", False)])], [m_sub([m_run("n")], [m_run("3", False)])]),
        m_run(" ,  ", False),
        m_sub([m_run("Ŷ")], [m_run("3", False)]),
        m_run(" = ", False),
        m_sub([m_run("N")], [m_run("3", False)]),
        m_sub([m_run("ȳ")], [m_run("3", False)]),
        m_run(" ,  v(", False),
        m_sub([m_run("p")], [m_run("3", False)]),
        m_run(") = (1 − ", False),
        m_sub([m_run("f")], [m_run("3", False)]),
        m_run(")", False),
        m_frac([m_sub([m_run("p")], [m_run("3", False)]), m_sub([m_run("q")], [m_run("3", False)])], [m_sub([m_run("n")], [m_run("3", False)]), m_run(" − 1", False)]),
        m_run(" ,  ", False),
        m_sub([m_run("Â")], [m_run("3", False)]),
        m_run(" = ", False),
        m_sub([m_run("N")], [m_run("3", False)]),
        m_sub([m_run("p")], [m_run("3", False)]),
    ]
    add_latex_equation_and_steps(
        doc,
        eq7_rpg,
        "7",
        math_steps=[
            ("ȳ_{3}", "", f"{fmt_tr(rpg_tro['y_bar_h'], 4)} USD   ;   v(ȳ_{{3}}) = {fmt_tr(rpg_tro['fpc_h'], 4)} × ({fmt_tr(rpg_tro['s_h_sq'], 4)} / 43) = {fmt_tr(rpg_tro['v_y_bar_h'], 6)}   (sh = {fmt_tr(rpg_tro['sh_y_bar_h'], 4)} USD)"),
            ("Ŷ_{3}", f"{fmt_int(rpg_tro['N_h'])} × {fmt_tr(rpg_tro['y_bar_h'], 4)}", f"{fmt_tr(rpg_tro['Y_hat_h'], 2)} USD   (v(Ŷ_{{3}}) = {fmt_tr(rpg_tro['v_Y_hat_h'], 2)} ; sh = {fmt_tr(rpg_tro['sh_Y_hat_h'], 2)} USD)"),
            ("p_{3}", f"{fmt_int(rpg_tro['a_h'])} / {fmt_int(rpg_tro['n_h'])}", f"{fmt_tr(rpg_tro['p_h'], 6)}   (v(p_{{3}}) = {fmt_tr(rpg_tro['v_p_h'], 8)} ; sh = {fmt_tr(rpg_tro['sh_p_h'], 6)})"),
            ("Â_{3}", f"{fmt_int(rpg_tro['N_h'])} × {fmt_tr(rpg_tro['p_h'], 6)}", f"{fmt_tr(rpg_tro['A_hat_h'], 2)} oyun   (v(Â_{{3}}) = {fmt_tr(rpg_tro['v_A_hat_h'], 2)} ; sh = {fmt_tr(rpg_tro['sh_A_hat_h'], 2)} oyun)"),
        ],
    )
    rpg_tro_rows = [
        ["Ortalama Fiyat (ȳ_{3})", f"{fmt_tr(rpg_tro['y_bar_h'], 4)} USD", fmt_tr(rpg_tro["v_y_bar_h"], 6), fmt_tr(rpg_tro["sh_y_bar_h"], 4),
         fmt_ci(rpg_tro["ci_y_bar_h"], 4), f"{fmt_tr(s4['true_Y_bar_yeni'], 4)} USD (Kapsar)"],
        ["Toplam Fiyat (Ŷ_{3})", f"{fmt_tr(rpg_tro['Y_hat_h'], 2)} USD", fmt_tr(rpg_tro["v_Y_hat_h"], 2), fmt_tr(rpg_tro["sh_Y_hat_h"], 2),
         fmt_ci(rpg_tro["ci_Y_hat_h"], 2), f"{fmt_tr(s4['true_Y_yeni'], 2)} USD (Kapsar)"],
        ["Olumlu Oran ≥ %80 (p_{3})", fmt_tr(rpg_tro["p_h"], 6), fmt_tr(rpg_tro["v_p_h"], 8), fmt_tr(rpg_tro["sh_p_h"], 6),
         "—", fmt_tr(s4["true_P_yeni"], 6)],
        ["Birim Sayısı (Â_{3})", fmt_tr(rpg_tro["A_hat_h"], 2), fmt_tr(rpg_tro["v_A_hat_h"], 2), fmt_tr(rpg_tro["sh_A_hat_h"], 2),
         "—", fmt_int(s4["true_A_yeni"])],
    ]
    add_booktabs_table(
        doc,
        ["RPG Parametresi (h = 3)", "TRÖ (RPG) Tahmini", "Varyans Tahmini", "sh(·)", "%95 Güven Sınırları", "Gerçek Değer"],
        rpg_tro_rows,
        col_widths_cm=[3.2, 2.5, 2.6, 1.9, 3.4, 2.4],
        right_align_cols={1, 2, 3},
    )
    add_body_p(
        doc,
        f"Not: Tabloda '—' ile gösterilen p_{{3}} ve Â_{{3}} satırları için TRÖ'de ayrı güven sınırı formülü "
        f"tanımlanmadığından yalnızca nokta, varyans ve standart hata tahminleri verilmiştir. TRÖ'de Neyman dağıtımı "
        f"tüm 3 tabakalı kitlenin toplam varyansını en küçük kılmayı amaçladığından, ağırlığı küçük olan RPG tabakasına "
        f"(W_{{3}} = {fmt_tr(rpg_tro['W_h'], 6)}) yalnızca n_{{3}} = {fmt_int(rpg_tro['n_h'])} birim ayrılmıştır. "
        f"Bu nedenle genel TRÖ ortalamasında çok küçük olan standart hata (sh(ȳ_{{tb}}) = {fmt_tr(s3['sh_y_bar_tb'], 4)} USD), "
        f"tek başına RPG tabakasında sh(ȳ_{{3}}) = {fmt_tr(rpg_tro['sh_y_bar_h'], 4)} USD düzeyine çıkmakta; buna karşın "
        f"%95 güven sınırları gerçek RPG ortalaması ve toplamını kapsamaktadır.",
        space_after=4,
    )

    # =========================================================================
    # SORU 4
    # =========================================================================
    add_heading_styled(doc, f"4. SORU: SEÇİLEN TEK TABAKADA ({s4['target_stratum']}) BASİT RASTGELE ÖRNEKLEME (BRÖ)", level=1, page_break_before=True)
    add_heading_styled(doc, "4.1 BRÖ Örneklem Büyüklüğü Hesabı ve Hoşgörü Miktarı Seçimi", level=2)
    add_body_p(
        doc,
        f"Bu soruda '{s4['target_stratum']}' tabakası (N_{{yeni}} = {fmt_int(s4['N_yeni'])} = 3 × {fmt_int(s5['n_sis'])}) "
        f"yeni kitle olarak alınmıştır. Gerçek parametreleri Ȳ_{{yeni}} = {fmt_tr(s4['true_Y_bar_yeni'], 4)} USD, "
        f"S_{{yeni}} = {fmt_tr(s4['true_S_yeni'], 4)} USD (S_{{yeni}}^{{2}} = {fmt_tr(s4['true_S_yeni_sq'], 4)}), "
        f"Y_{{yeni}} = {fmt_tr(s4['true_Y_yeni'], 2)} USD, A_{{yeni}} = {fmt_int(s4['true_A_yeni'])} ve "
        f"P_{{yeni}} = {fmt_tr(s4['true_P_yeni'], 6)}'dır.",
    )
    add_body_p(
        doc,
        f"Soru 2'deki hoşgörü miktarı (d = {fmt_tr(s2['d'], 2)} USD) bu alt kitlede korunsaydı "
        f"n_{{0}} = {fmt_tr(s4['d050_n0'], 2)} ve sonlu kitle düzeltmesi sonrasında n_{{yeni}} = {fmt_int(s4['d050_n_yeni'])} "
        f"elde edilerek kitle büyüklüğünün yarısından fazlasının ({fmt_int(s4['d050_n_yeni'])} > {fmt_int(s4['N_yeni']//2)}) "
        f"örnekleme alınması gerekecekti. Kitle büyüklüğünün yarısından fazlasının örneklem için gerektiği durumlarda "
        f"hoşgörü miktarının artırılması kuralı doğrultusunda hoşgörü miktarı d = {fmt_tr(s4['d_bro'], 2)} USD seçilmiş "
        f"ve n_{{yeni}} = {fmt_int(s4['n_yeni'])} (f = {fmt_tr(s4['f_bro'], 4)}) birimlik örneklem büyüklüğüne ulaşılmıştır.",
        bold_prefix="Hoşgörü Miktarının d = 1,00 USD Seçilme Gerekçesi: ",
    )
    eq7 = [
        m_sub([m_run("n")], [m_run("0", False)]),
        m_run(" = ", False),
        m_frac(
            [m_sup([m_run("t")], [m_run("2", False)]), m_sup([m_run("S")], [m_run("2", False)])],
            [m_sup([m_run("d")], [m_run("2", False)])]
        ),
        m_run(" ,   ", False),
        m_sub([m_run("n")], [m_run("yeni")]),
        m_run(" = ", False),
        m_frac(
            [m_sub([m_run("n")], [m_run("0", False)])],
            [m_run("1 + ", False), m_frac([m_sub([m_run("n")], [m_run("0", False)])], [m_sub([m_run("N")], [m_run("yeni")])])]
        ),
    ]
    add_latex_equation_and_steps(
        doc,
        eq7,
        "8",
        math_steps=[
            ("n_{0}", f"(1,96^{{2}} × {fmt_tr(s4['true_S_yeni_sq'], 4)}) / 1,00^{{2}}", fmt_tr(s4["n0_bro"], 4)),
            ("n_{yeni}", f"⌈{fmt_tr(s4['n0_bro'], 4)} / (1 + {fmt_tr(s4['n0_bro'], 4)} / {fmt_int(s4['N_yeni'])})⌉", fmt_int(s4["n_yeni"])),
            ("f", f"{fmt_int(s4['n_yeni'])} / {fmt_int(s4['N_yeni'])}", f"{fmt_tr(s4['f_bro'], 4)}   (1 − f = {fmt_tr(s4['fpc_bro'], 4)})"),
        ],
    )

    add_heading_styled(doc, "4.2 BRÖ Tahminleri ve Güven Aralıkları", level=2)
    eq8 = [
        m_run("v(ȳ) = (1 − f) ", False),
        m_frac([m_sup([m_run("s")], [m_run("2", False)])], [m_sub([m_run("n")], [m_run("yeni")])]),
        m_run(" ,   Ŷ = ", False),
        m_sub([m_run("N")], [m_run("yeni")]),
        m_run(" ȳ ,   v(Ŷ) = ", False),
        m_subsup([m_run("N")], [m_run("yeni")], [m_run("2", False)]),
        m_run(" v(ȳ)", False),
    ]
    add_latex_equation_and_steps(
        doc,
        eq8,
        "9",
        math_steps=[
            ("ȳ", "", f"{fmt_tr(s4['y_bar'], 4)} USD   ;   s^{{2}} = {fmt_tr(s4['s_sq'], 4)}"),
            ("v(ȳ)", f"{fmt_tr(s4['fpc_bro'], 4)} × ({fmt_tr(s4['s_sq'], 4)} / {fmt_int(s4['n_yeni'])})", f"{fmt_tr(s4['v_y_bar'], 6)}   (sh(ȳ) = {fmt_tr(s4['sh_y_bar'], 4)} USD)"),
            ("%95 GA(Ȳ_{yeni})", f"{fmt_tr(s4['y_bar'], 4)} ± 1,96({fmt_tr(s4['sh_y_bar'], 4)})", f"{fmt_ci(s4['ci_y_bar'], 4)} USD"),
            ("Ŷ", f"{fmt_int(s4['N_yeni'])} × {fmt_tr(s4['y_bar'], 4)}", f"{fmt_tr(s4['Y_hat'], 2)} USD"),
            ("v(Ŷ)", f"({fmt_int(s4['N_yeni'])})^{{2}} × {fmt_tr(s4['v_y_bar'], 6)}", f"{fmt_tr(s4['v_Y_hat'], 2)}   (sh(Ŷ) = {fmt_tr(s4['sh_Y_hat'], 2)} USD)"),
            ("%95 GA(Y_{yeni})", f"{fmt_tr(s4['Y_hat'], 2)} ± 1,96({fmt_tr(s4['sh_Y_hat'], 2)})", f"{fmt_ci(s4['ci_Y_hat'], 2)} USD"),
        ],
    )

    eq9 = [
        m_run("p = ", False),
        m_frac([m_run("a")], [m_sub([m_run("n")], [m_run("yeni")])]),
        m_run(" ,  v(p) = (1 − f) ", False),
        m_frac([m_run("p q")], [m_sub([m_run("n")], [m_run("yeni")]), m_run(" − 1", False)]),
        m_run(" ,  GA(P): p ± (t·sh(p) + ", False),
        m_frac([m_run("1", False)], [m_run("2", False), m_sub([m_run("n")], [m_run("yeni")])]),
        m_run(")", False),
    ]
    add_latex_equation_and_steps(
        doc,
        eq9,
        "10",
        math_steps=[
            ("p", f"{fmt_int(s4['a'])} / {fmt_int(s4['n_yeni'])}", fmt_tr(s4["p"], 6)),
            ("v(p)", f"{fmt_tr(s4['fpc_bro'], 4)} × ({fmt_tr(s4['p'], 6)} × {fmt_tr(s4['q'], 6)}) / {fmt_int(s4['n_yeni'] - 1)}", f"{fmt_tr(s4['v_p'], 8)}   (sh(p) = {fmt_tr(s4['sh_p'], 6)})"),
            ("%95 GA(P_{yeni})", f"{fmt_tr(s4['p'], 6)} ± (1,96 × {fmt_tr(s4['sh_p'], 6)} + {fmt_tr(s4['cont_corr'], 6)})", fmt_ci(s4["ci_p"], 6)),
        ],
    )

    eq10 = [
        m_run("Â = ", False),
        m_sub([m_run("N")], [m_run("yeni")]),
        m_run(" p ,    v(Â) = ", False),
        m_subsup([m_run("N")], [m_run("yeni")], [m_run("2", False)]),
        m_run(" v(p) ,    sh(Â) = ", False),
        m_sub([m_run("N")], [m_run("yeni")]),
        m_run(" sh(p)", False),
    ]
    add_latex_equation_and_steps(
        doc,
        eq10,
        "11",
        math_steps=[
            ("Â", f"{fmt_int(s4['N_yeni'])} × {fmt_tr(s4['p'], 6)}", f"{fmt_tr(s4['A_hat'], 2)} oyun"),
            ("v(Â)", f"({fmt_int(s4['N_yeni'])})^{{2}} × {fmt_tr(s4['v_p'], 8)}", fmt_tr(s4["v_A_hat"], 2)),
            ("sh(Â)", "√v(Â)", f"{fmt_tr(s4['sh_A_hat'], 2)} oyun"),
        ],
    )

    s4_summary = [
        ["Ortalama Fiyat (ȳ)", f"{fmt_tr(s4['y_bar'], 4)} USD", fmt_tr(s4["v_y_bar"], 6), fmt_tr(s4["sh_y_bar"], 4),
         fmt_ci(s4["ci_y_bar"], 4), f"{fmt_tr(s4['true_Y_bar_yeni'], 4)} USD (Kapsar)"],
        ["Toplam Fiyat (Ŷ)", f"{fmt_tr(s4['Y_hat'], 2)} USD", fmt_tr(s4["v_Y_hat"], 2), fmt_tr(s4["sh_Y_hat"], 2),
         fmt_ci(s4["ci_Y_hat"], 2), f"{fmt_tr(s4['true_Y_yeni'], 2)} USD (Kapsar)"],
        ["Olumlu Oran ≥ %80 (p)", fmt_tr(s4["p"], 6), fmt_tr(s4["v_p"], 8), fmt_tr(s4["sh_p"], 6),
         fmt_ci(s4["ci_p"], 6), f"{fmt_tr(s4['true_P_yeni'], 6)} (Kapsar)"],
        ["Birim Sayısı (Â)", fmt_tr(s4["A_hat"], 2), fmt_tr(s4["v_A_hat"], 2), fmt_tr(s4["sh_A_hat"], 2),
         "—", fmt_int(s4["true_A_yeni"])],
    ]
    add_booktabs_table(
        doc,
        ["Parametre", "BRÖ Tahmini", "Varyans Tahmini", "sh(·)", "%95 Güven Aralığı", "Gerçek Değer"],
        s4_summary,
        col_widths_cm=[3.2, 2.5, 2.6, 1.9, 3.4, 2.4],
        right_align_cols={1, 2, 3},
    )
    add_body_p(
        doc,
        f"Not: Tabloda Â satırındaki '—' işareti, BRÖ'de süreklilik düzeltmeli güven aralığının yalnızca oran (P) için "
        f"tanımlanması nedeniyle Â için yalnızca nokta, varyans ve standart hata tahmini raporlandığını göstermektedir. "
        f"Oran tahmini aralığında yer alan 1 / (2n_{{yeni}}) = {fmt_tr(s4['cont_corr'], 6)} terimi süreklilik "
        f"düzeltmesidir; bu düzeltme işlemlere katılmazsa normal yaklaşım olması gerekenden daha küçük sınırlar verir. "
        f"Ortalama, toplam ve oran güven aralıklarının tamamı gerçek alt-kitle parametrelerini kapsamaktadır.",
        space_after=4,
    )

    # =========================================================================
    # SORU 5
    # =========================================================================
    add_heading_styled(doc, "5. SORU: 3'TE BİR SİSTEMATİK ÖRNEKLEME (k = 3, BAŞLANGIÇ = 2. BİRİM)", level=1, page_break_before=True)
    add_body_p(
        doc,
        f"Soru 4'teki '{s4['target_stratum']}' kitlesi (N_{{yeni}} = {fmt_int(s5['N_yeni'])}) yayın tarihi ve AppID'ye göre "
        f"sıralanmış; k = {s5['k']} tek sayı olduğundan en ortadaki (k + 1) / 2 = 2. birim başlangıç noktası alınarak "
        f"n_{{sis}} = {fmt_int(s5['n_sis'])} birimlik (i = 2, 5, 8, ..., {fmt_int(s5['N_yeni']-1)}) sistematik örneklem "
        f"oluşturulmuştur. N_{{yeni}} = n_{{sis}}·k = {fmt_int(s5['n_sis'])} × 3 = {fmt_int(s5['N_yeni'])} yazılabildiğinden "
        f"sistematik örneklemede kitle ortalaması ve toplamı tahminleri yansızdır (E(ȳ_{{i.}}) = {fmt_tr(s5['E_y_bar_sis'], 4)} = Ȳ_{{yeni}}).",
    )
    sys_sel_rows = []
    for item in s5["selected_first5"]:
        sys_sel_rows.append([
            fmt_int(item["Sira_No"]), str(item["AppID"]), str(item["Name"])[:42],
            item["Release_Date"], fmt_tr(item["Price"], 2),
        ])
    sys_sel_rows.append(["...", "...", "... (ara birimler: 17, 20, ..., 1.118) ...", "...", "..."])
    for item in s5["selected_last5"]:
        sys_sel_rows.append([
            fmt_int(item["Sira_No"]), str(item["AppID"]), str(item["Name"])[:42],
            item["Release_Date"], fmt_tr(item["Price"], 2),
        ])
    add_booktabs_table(
        doc,
        ["Sıra No (i)", "AppID", "Oyun Adı", "Yayın Tarihi", "Fiyat (USD)"],
        sys_sel_rows,
        col_widths_cm=[1.8, 2.0, 7.2, 2.6, 2.4],
        right_align_cols={0, 1, 4},
    )

    add_heading_styled(doc, "5.1 Ortalama ve Toplam Tahminleri", level=2)
    eq11 = [
        m_sub([m_run("ȳ")], [m_run("2.", False)]),
        m_run(" = ", False),
        m_sub([m_run("ȳ")], [m_run("sis")]),
        m_run(" = ", False),
        m_frac(
            [m_sum([m_run("j=1", False)], [m_sub([m_run("n")], [m_run("sis")])], [m_sub([m_run("y")], [m_run("2j")])])],
            [m_sub([m_run("n")], [m_run("sis")])]
        ),
        m_run(" ,    ", False),
        m_sub([m_run("Ŷ")], [m_run("sis")]),
        m_run(" = ", False),
        m_sub([m_run("N")], [m_run("yeni")]),
        m_sub([m_run("ȳ")], [m_run("sis")]),
    ]
    add_latex_equation_and_steps(
        doc,
        eq11,
        "12",
        math_steps=[
            ("ȳ_{sis}", f"{fmt_tr(s5['possible_sis_totals'][1], 2)} / {fmt_int(s5['n_sis'])}", f"{fmt_tr(s5['y_bar_sis'], 4)} USD"),
            ("Ŷ_{sis}", f"{fmt_int(s5['N_yeni'])} × {fmt_tr(s5['y_bar_sis'], 4)}", f"{fmt_tr(s5['Y_hat_sis'], 2)} USD"),
        ],
    )

    add_heading_styled(doc, "5.2 Sistematik Örnekleme Varyansları (Teorem 7.1, 7.2 ve 7.3)", level=2)
    add_body_p(
        doc,
        "Sistematik örneklemede tek bir sistematik örneklemden yığın ortalaması tahmin edicisinin varyansı tahmin "
        "edilemez. Bu nedenle varyans, k = 3 mümkün örneklemden oluşan örneklem uzayı üzerinden eşdeğer kesin varyans "
        "formülleriyle (varyans tanımı, Teorem 7.1 ve Teorem 7.3) hesaplanmış ve tümünün özdeş sonuç verdiği doğrulanmıştır:",
    )

    eq12 = [
        m_run("V(", False),
        m_sub([m_run("ȳ")], [m_run("sis")]),
        m_run(") = ", False),
        m_frac([m_run("1", False)], [m_run("k")]),
        m_sum([m_run("i=1", False)], [m_run("k")], [m_sup([m_run("(", False), m_sub([m_run("ȳ")], [m_run("i.")]), m_run(" − Ȳ)", False)], [m_run("2", False)])]),
        m_run(" = ", False),
        m_frac([m_run("N − 1", False)], [m_run("N")]),
        m_sup([m_run("S")], [m_run("2", False)]),
        m_run(" − ", False),
        m_frac([m_run("k(n − 1)", False)], [m_run("N")]),
        m_subsup([m_run("S")], [m_run("iç")], [m_run("2", False)]),
    ]
    add_latex_equation_and_steps(
        doc,
        eq12,
        "13",
        math_steps=[
            ("(ȳ_{1.} ; ȳ_{2.} ; ȳ_{3.})", "", f"({fmt_tr(s5['possible_sis_means'][0], 4)} ; {fmt_tr(s5['possible_sis_means'][1], 4)} ; {fmt_tr(s5['possible_sis_means'][2], 4)}) USD"),
            ("V(ȳ_{sis})", "(1 / 3) ∑(ȳ_{i.} − Ȳ_{yeni})^{2}", fmt_tr(s5["V_sis_7_6"], 6)),
            ("Teorem 7.1", f"(1.133 / 1.134)({fmt_tr(s4['true_S_yeni_sq'], 4)}) − (1.131 / 1.134)({fmt_tr(s5['S_ic_sq'], 4)})", fmt_tr(s5["V_sis_7_3"], 6)),
            ("SH(ȳ_{sis})", f"√{fmt_tr(s5['V_sis_7_6'], 6)}", f"{fmt_tr(s5['SH_y_bar_sis'], 4)} USD"),
        ],
    )

    eq13 = [
        m_run("V(", False),
        m_sub([m_run("ȳ")], [m_run("sis")]),
        m_run(") = ", False),
        m_frac([m_sup([m_run("S")], [m_run("2", False)])], [m_run("n")]),
        m_frac([m_run("N − 1", False)], [m_run("N")]),
        m_run("(1 + (n − 1)", False),
        m_sub([m_run("ρ")], [m_run("iç")]),
        m_run(") ,   V(", False),
        m_sub([m_run("Ŷ")], [m_run("sis")]),
        m_run(") = ", False),
        m_sup([m_run("N")], [m_run("2", False)]),
        m_run(" V(", False),
        m_sub([m_run("ȳ")], [m_run("sis")]),
        m_run(")", False),
    ]
    add_latex_equation_and_steps(
        doc,
        eq13,
        "14",
        math_steps=[
            ("ρ_{iç}", "", fmt_tr(s5["rho_ic"], 6)),
            ("Teorem 7.3", f"({fmt_tr(s4['true_S_yeni_sq'], 4)} / 378)(1.133 / 1.134)(1 + 377 × {fmt_tr(s5['rho_ic'], 6)})", fmt_tr(s5["V_sis_7_7"], 6)),
            ("V(Ŷ_{sis})", f"({fmt_int(s5['N_yeni'])})^{{2}} × {fmt_tr(s5['V_sis_7_6'], 6)}", fmt_tr(s5["V_Y_hat_sis"], 2)),
            ("SH(Ŷ_{sis})", "√V(Ŷ_{sis})", f"{fmt_tr(s5['SH_Y_hat_sis'], 2)} USD"),
        ],
    )

    s5_summary = [
        ["Ortalama Fiyat (ȳ_{sis})", f"{fmt_tr(s5['y_bar_sis'], 4)} USD", fmt_tr(s5["V_sis_7_6"], 6),
         f"{fmt_tr(s5['SH_y_bar_sis'], 4)} USD", f"{fmt_tr(s4['true_Y_bar_yeni'], 4)} USD"],
        ["Toplam Fiyat (Ŷ_{sis})", f"{fmt_tr(s5['Y_hat_sis'], 2)} USD", fmt_tr(s5["V_Y_hat_sis"], 2),
         f"{fmt_tr(s5['SH_Y_hat_sis'], 2)} USD", f"{fmt_tr(s4['true_Y_yeni'], 2)} USD"],
    ]
    add_booktabs_table(
        doc,
        ["Parametre", "Sistematik Tahmin", "Kesin Varyans V(·)", "Standart Hata SH(·)", "Gerçek Değer"],
        s5_summary,
        col_widths_cm=[3.6, 3.0, 3.2, 3.2, 3.0],
        right_align_cols={1, 2, 3, 4},
    )

    add_academic_note(
        doc,
        "Teorem 7.2 ve Teorem 7.3 Duyarlılık Yorumu:",
        f"Teorem 7.2'ye göre sistematik örneklem içi varyans (S_{{iç}}^{{2}}) tüm kitle varyansından (S^{{2}}) büyük "
        f"ise — bir diğer deyişle sistematik örneklem birimleri kendi içlerinde kitleye göre daha heterojen ise — "
        f"sistematik örnekleme BRÖ'den daha duyarlı sonuç verir. Bu çalışmada kitle yayın tarihine göre sıralandığında "
        f"S_{{iç}}^{{2}} = {fmt_tr(s5['S_ic_sq'], 4)} < S^{{2}} = {fmt_tr(s4['true_S_yeni_sq'], 4)} bulunduğundan "
        f"sistematik örneklemler kitleye göre bir miktar daha homojen kalmış; dolayısıyla aynı n = 378 büyüklüğündeki "
        f"BRÖ'nün teorik varyansı (V_{{BRÖ}}(ȳ) = {fmt_tr(s5['V_bro_equiv'], 6)}), kesin sistematik varyanstan "
        f"(V(ȳ_{{sis}}) = {fmt_tr(s5['V_sis_7_6'], 6)}) daha küçük elde edilmiştir. Teorem 7.3 açısından da aynı "
        f"örneklemdeki birimler arası pozitif sınıf içi korelasyon (ρ_{{iç}} = +{fmt_tr(s5['rho_ic'], 6)} > 0) "
        f"V(ȳ_{{sis}}) değerini artırmakta ve (n − 1) = 377 ile çarpıldığında bu etki daha da büyümektedir "
        f"(1 + 377·ρ_{{iç}} = {fmt_tr(s5['teorem_7_3_factor'], 4)}). Kitle, yayın tarihine göre değil araştırılan fiyat "
        f"bilgisine göre sıralansaydı örneklem içi birimler daha heterojen olacağından sistematik örneklemenin duyarlılığı artardı.",
    )

    add_figure(
        doc,
        GRAPH_DIR / "fig3_yontem_karsilastirma.png",
        f"Şekil 3: {s4['target_stratum']} Tabakasında BRÖ ve Sistematik Örneklem Uzayı Ortalama Tahminleri ile "
        f"Teorem 7.2 Varyans Karşılaştırması",
        width_cm=15.0,
    )

    # =========================================================================
    # SONUÇ VE GENEL DEĞERLENDİRME
    # =========================================================================
    add_heading_styled(doc, "SONUÇ VE GENEL DEĞERLENDİRME", level=1, page_break_before=True)
    add_body_p(
        doc,
        f"Bu çalışmada Steam platformunda 2015–2025 yılları arasında yayınlanan ücretli Aksiyon, Macera ve Rol Yapma (RPG) "
        f"oyunlarından oluşan N = {fmt_int(s1['N'])} birimlik sonlu kitle üzerinde Tabakalı Rastgele Örnekleme (TRÖ), "
        f"Basit Rastgele Örnekleme (BRÖ) ve 3'te Bir Sistematik Örnekleme yöntemleri uygulanmış ve sonuçlar kuramsal "
        f"duyarlılık, varyans yapısı ve kitle özelliklerine uygunluk bakımından değerlendirilmiştir.",
    )
    add_body_p(
        doc,
        f"Genel kitlede tabaka büyüklükleri (N_{{h}}) ile tabaka standart sapmaları (S_{{h}}) kategoriler arasında "
        f"belirgin farklılık göstermektedir (Macera: {fmt_tr(st1['S_h'], 4)} USD, RPG: {fmt_tr(st2['S_h'], 4)} USD, "
        f"Aksiyon: {fmt_tr(st0['S_h'], 4)} USD). Teorem 4.5 ve Sonuç 4.14 uyarınca eşit birim inceleme gideri altında "
        f"varyansı en küçük kılan Neyman Dağıtımı (n = {fmt_int(s2['n'])}) ile en büyük örneklem payı değişkenliği en "
        f"yüksek Aksiyon tabakasına (n_{{1}} = {fmt_int(st0['n_h_neyman'])}) ayrılmıştır. Aynı n büyüklüğü için Neyman "
        f"dağıtımının teorik varyansı (V_{{Neyman}} = {fmt_tr(s2['V_theory_neyman'], 6)}), Orantılı dağıtımın teorik "
        f"varyansından (V_{{Orantılı}} = {fmt_tr(s2['V_theory_prop'], 6)}) daha küçük olduğundan daha duyarlı bir "
        f"tasarım sağlanmıştır. Örneklemden elde edilen yansız tahminler (ȳ_{{tb}} = {fmt_tr(s3['y_bar_tb'], 4)} USD, "
        f"Ŷ_{{tb}} = {fmt_tr(s3['Y_hat_tb'], 2)} USD) için %95 güven sınırları gerçek kitle değerlerini kapsamış; "
        f"p_{{tb}} = {fmt_tr(s3['p_tb'], 6)} ve Â_{{tb}} = {fmt_tr(s3['A_hat_tb'], 2)} tahminleri de gerçek değerlere "
        f"küçük standart hatalarla yaklaşmıştır.",
        bold_prefix="1. Tabakalı Rastgele Örnekleme (TRÖ) ve Neyman Dağıtımı: ",
    )
    add_body_p(
        doc,
        f"Rol Yapma (RPG) tabakasında (N_{{yeni}} = {fmt_int(s4['N_yeni'])}) uygulanan BRÖ, en temel olasılıksal "
        f"örnekleme yöntemi olarak kitle sıralamasından bağımsız biçimde tüm parametreler için yansız tahmin ve tek "
        f"örneklemden varyans tahmini üretmiştir. d = {fmt_tr(0.50, 2)} USD alındığında kitlenin yarısından fazlasının "
        f"örnekleme girmesi gerekeceğinden hoşgörü miktarı d = {fmt_tr(s4['d_bro'], 2)} USD'ye çıkarılarak "
        f"n_{{yeni}} = {fmt_int(s4['n_yeni'])} birim seçilmiştir. Ortalama (ȳ = {fmt_tr(s4['y_bar'], 4)} USD, "
        f"v(ȳ) = {fmt_tr(s4['v_y_bar'], 6)}), toplam (Ŷ = {fmt_tr(s4['Y_hat'], 2)} USD) ve 1/(2n_{{yeni}}) süreklilik "
        f"düzeltmeli oran (p = {fmt_tr(s4['p'], 6)}) için %95 güven aralıklarının tamamı gerçek alt-kitle parametrelerini "
        f"kapsamış; birim sayısı tahmini Â = {fmt_tr(s4['A_hat'], 2)} (gerçek A_{{yeni}} = {fmt_int(s4['true_A_yeni'])}) bulunmuştur.",
        bold_prefix="2. Tek Tabakada Basit Rastgele Örnekleme (BRÖ): ",
    )
    add_body_p(
        doc,
        f"Aynı RPG tabakasında k = 3 ve başlangıç noktası (k + 1) / 2 = 2. birim seçilerek uygulanan sistematik "
        f"örnekleme (n_{{sis}} = {fmt_int(s5['n_sis'])}), seçim kolaylığı, çerçeveye ihtiyaç duymaması ve kitle üzerinde "
        f"eşit yayılım avantajı sunmuştur; N_{{yeni}} = n_{{sis}}·k sağlandığından ȳ_{{sis}} = {fmt_tr(s5['y_bar_sis'], 4)} USD "
        f"ve Ŷ_{{sis}} = {fmt_tr(s5['Y_hat_sis'], 2)} USD tahminleri yansızdır. Bununla birlikte sistematik örneklemenin "
        f"temel dezavantajı gereği tek bir örneklemden varyans tahmin edilememiş ve kesin varyans k = 3 örneklem uzayından "
        f"hesaplanmıştır. Yayın tarihine göre sıralamada S_{{iç}}^{{2}} ({fmt_tr(s5['S_ic_sq'], 4)}) < S^{{2}} "
        f"({fmt_tr(s4['true_S_yeni_sq'], 4)}) ve ρ_{{iç}} = +{fmt_tr(s5['rho_ic'], 6)} > 0 elde edildiğinden, Teorem 7.2 "
        f"ve Teorem 7.3 uyarınca kesin sistematik varyans (V(ȳ_{{sis}}) = {fmt_tr(s5['V_sis_7_6'], 6)}), aynı n = 378 "
        f"büyüklüğündeki BRÖ teorik varyansından (V_{{BRÖ}} = {fmt_tr(s5['V_bro_equiv'], 6)}) büyük çıkmıştır.",
        bold_prefix="3. Sistematik Örnekleme (k = 3) ve Duyarlılık Değerlendirmesi: ",
    )

    add_body_p(
        doc,
        f"Üç yöntemin aynı alt kitle (Rol Yapma (RPG), N = {fmt_int(s4['N_yeni'])}, gerçek Ȳ_{{3}} = "
        f"{fmt_tr(s4['true_Y_bar_yeni'], 4)} USD, Y_{{3}} = {fmt_tr(s4['true_Y_yeni'], 2)} USD, P_{{3}} = "
        f"{fmt_tr(s4['true_P_yeni'], 6)}, A_{{3}} = {fmt_int(s4['true_A_yeni'])}) üzerindeki tahminleri doğrudan "
        f"kıyaslandığında yöntemler arası fark net biçimde görülmektedir: TRÖ içinde Neyman dağıtımıyla RPG'ye ayrılan "
        f"n_{{3}} = {fmt_int(rpg_tro['n_h'])} birimden ȳ_{{3}} = {fmt_tr(rpg_tro['y_bar_h'], 4)} USD "
        f"(v(ȳ_{{3}}) = {fmt_tr(rpg_tro['v_y_bar_h'], 6)}, sh = {fmt_tr(rpg_tro['sh_y_bar_h'], 4)} USD), "
        f"Ŷ_{{3}} = {fmt_tr(rpg_tro['Y_hat_h'], 2)} USD, p_{{3}} = {fmt_tr(rpg_tro['p_h'], 6)} "
        f"(sh = {fmt_tr(rpg_tro['sh_p_h'], 6)}) ve Â_{{3}} = {fmt_tr(rpg_tro['A_hat_h'], 2)} elde edilmiştir. "
        f"RPG tabakası ayrı bir kitle olarak ele alınıp BRÖ ile n_{{yeni}} = {fmt_int(s4['n_yeni'])} birim çekildiğinde "
        f"ortalama varyansı {fmt_tr(rpg_tro['v_y_bar_h'], 6)}'den {fmt_tr(s4['v_y_bar'], 6)}'e (standart hata "
        f"{fmt_tr(rpg_tro['sh_y_bar_h'], 4)} USD'den {fmt_tr(s4['sh_y_bar'], 4)} USD'ye), oran standart hatası ise "
        f"{fmt_tr(rpg_tro['sh_p_h'], 6)}'den {fmt_tr(s4['sh_p'], 6)}'e inmiştir. Bu sonuç, alt bölümler için ayrı "
        f"duyarlılık istendiğinde her alt bölüm için ayrı örneklem büyüklüğü belirlenmesi gerektiği ilkesini doğrulamaktadır. "
        f"Sistematik örnekleme ise daha büyük örnekleme (n_{{sis}} = {fmt_int(s5['n_sis'])}) rağmen yayın tarihine göre "
        f"sıralamada S_{{iç}}^{{2}} < S^{{2}} ve ρ_{{iç}} > 0 oluştuğundan V(ȳ_{{sis}}) = {fmt_tr(s5['V_sis_7_6'], 6)} "
        f"(SH = {fmt_tr(s5['SH_y_bar_sis'], 4)} USD) ile BRÖ'den daha yüksek varyans üretmiştir.",
        bold_prefix="4. Aynı Alt Kitle (RPG, N = 1.134) Üzerinde Doğrudan Karşılaştırma: ",
    )

    comp_rows = [
        [
            "TRÖ — Genel Kitle (Neyman)", fmt_int(s1["N"]), fmt_int(s2["n"]),
            f"{fmt_tr(s3['y_bar_tb'], 4)} USD", f"{fmt_tr(s3['v_y_bar_tb'], 6)} / {fmt_tr(s3['sh_y_bar_tb'], 4)}",
            f"{fmt_tr(s1['Y_bar'], 4)} USD", "Farklı S_{h} değerli tabakalarda en duyarlı tasarım",
        ],
        [
            "TRÖ — RPG Tabakası (h = 3)", fmt_int(rpg_tro["N_h"]), fmt_int(rpg_tro["n_h"]),
            f"{fmt_tr(rpg_tro['y_bar_h'], 4)} USD", f"{fmt_tr(rpg_tro['v_y_bar_h'], 6)} / {fmt_tr(rpg_tro['sh_y_bar_h'], 4)}",
            f"{fmt_tr(s4['true_Y_bar_yeni'], 4)} USD", "Küçük W_{3} nedeniyle n_{3} = 43; alt-kitlede geniş sh",
        ],
        [
            "BRÖ — RPG Tabakası", fmt_int(s4["N_yeni"]), fmt_int(s4["n_yeni"]),
            f"{fmt_tr(s4['y_bar'], 4)} USD", f"{fmt_tr(s4['v_y_bar'], 6)} / {fmt_tr(s4['sh_y_bar'], 4)}",
            f"{fmt_tr(s4['true_Y_bar_yeni'], 4)} USD", "Ayrı n ile düşük varyans; tek-örneklem varyans tahmini",
        ],
        [
            "Sistematik k = 3 — RPG", fmt_int(s5["N_yeni"]), fmt_int(s5["n_sis"]),
            f"{fmt_tr(s5['y_bar_sis'], 4)} USD", f"{fmt_tr(s5['V_sis_7_6'], 6)} / {fmt_tr(s5['SH_y_bar_sis'], 4)}",
            f"{fmt_tr(s4['true_Y_bar_yeni'], 4)} USD", "Seçimi kolay; S_{iç}^{2} < S^{2} nedeniyle BRÖ'den yüksek V",
        ],
    ]
    add_booktabs_table(
        doc,
        ["Örnekleme Tasarımı", "N", "n", "Ortalama Tahmini", "Varyans / SH", "Gerçek Ȳ", "Temel Değerlendirme"],
        comp_rows,
        col_widths_cm=[2.8, 1.3, 1.2, 2.1, 2.6, 1.9, 4.1],
        right_align_cols={1, 2, 3, 4, 5},
    )

    add_body_p(
        doc,
        "Sonuç olarak; tabaka büyüklükleri ve standart sapmaları farklılaşan çok kategorili kitlelerde Neyman dağıtımlı "
        "TRÖ en yüksek duyarlılığı vermektedir. Tek bir alt kitlede tek örneklemden varyans tahmini gerektiğinde veya "
        "kitle incelenen özelliğe göre sıralanamadığında BRÖ tercih edilmeli; sistematik örnekleme ise kitle araştırılan "
        "bilgiye göre sıralanarak örneklem içi heterojenlik (S_{iç}^{2} > S^{2}) sağlanabildiğinde ve periyodik değişim "
        "bulunmadığında kullanılmalıdır.",
        bold_prefix="Genel Öneri: ",
    )

    # =========================================================================
    # KAYNAKLAR
    # =========================================================================
    add_heading_styled(doc, "KAYNAKLAR", level=1, page_break_before=True)
    refs = [
        "1. Bacanlı, S. İST-309-02 Örnekleme Ders Notları (BRÖ, TRÖ ve Sistematik Örnekleme). Hacettepe Üniversitesi İstatistik Bölümü.",
        "2. Çıngı, H. (2009). Örnekleme Kuramı. Hacettepe Üniversitesi Fen Fakültesi Basımevi.",
        "3. FronkonGames. (2025). Steam Games Dataset [Data set]. Hugging Face. https://huggingface.co/datasets/FronkonGames/steam-games-dataset",
    ]
    for rf in refs:
        add_body_p(doc, rf, space_after=4)

    # =========================================================================
    # EKLER
    # =========================================================================
    add_heading_styled(doc, "EKLER", level=1, page_break_before=True)
    add_heading_styled(doc, "Ek A: Veri Çekme ve Kitle Oluşturma Kodu", level=2)
    add_body_p(
        doc,
        "Programın tamamı yerine yalnızca Hugging Face üzerindeki ham veri setinin nasıl indirildiği, temizlendiği "
        "ve Aksiyon, Macera, RPG kategorilerine nasıl ayrıldığı doğrudan çalıştırılabilir Python kodu olarak aşağıda verilmiştir:",
        space_after=4,
    )
    add_code_block(doc, DATA_FETCH_SNIPPET)

    add_heading_styled(doc, "Ek B: Ham Yazılım Çıktıları (analiz_ciktisi.txt)", level=2)
    raw_out = OUTPUT_TXT.read_text(encoding="utf-8")
    add_code_block(doc, raw_out)

    add_heading_styled(doc, "Ek C: Çekilen Örneklemlerden İlk 10'ar Gözlem", level=2)
    for title, csv_path in [
        ("Ek C.1 — Soru 3 TRÖ Örnekleminden İlk 10 Gözlem (orneklem_s3_tro.csv)", S3_CSV),
        ("Ek C.2 — Soru 4 BRÖ Örnekleminden İlk 10 Gözlem (orneklem_s4_bro.csv)", S4_CSV),
        ("Ek C.3 — Soru 5 Sistematik Örnekleminden İlk 10 Gözlem (orneklem_s5_sistematik.csv)", S5_CSV),
    ]:
        add_body_p(doc, "", bold_prefix=title, space_after=3, keep_with_next=True)
        df_sub = pd.read_csv(csv_path, nrows=10)
        sub_rows = []
        for _, r in df_sub.iterrows():
            sub_rows.append([
                str(int(r["AppID"])), str(r["Name"])[:30], str(r["Release_Date"]),
                fmt_tr(float(r["Price"]), 2), str(int(r["High_Rating"])), str(r["Stratum"]),
            ])
        add_booktabs_table(
            doc,
            ["AppID", "Oyun Adı", "Tarih", "Fiyat (USD)", "Başarı (P)", "Tabaka"],
            sub_rows,
            col_widths_cm=[1.7, 4.9, 2.5, 2.0, 1.8, 3.1],
            right_align_cols={0, 3, 4},
        )

    doc.save(str(OUTPUT_DOCX))


def build_report():
    build_docx(page_map=None)
    export_docx_to_pdf(OUTPUT_DOCX, OUTPUT_PDF)
    page_map = detect_section_pages(OUTPUT_PDF)

    build_docx(page_map=page_map)
    export_docx_to_pdf(OUTPUT_DOCX, OUTPUT_PDF)
    print("Taslak A Sayfa Haritası:", page_map)
    print(f"Taslak A DOCX ve PDF oluşturuldu:\n  - {OUTPUT_DOCX}\n  - {OUTPUT_PDF}")


if __name__ == "__main__":
    build_report()
