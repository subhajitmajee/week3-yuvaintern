"""
Builds the comprehensive, continuously flowing 20+ page Week 3 Model Evaluation Report (.docx)
dynamically from outputs/results.json and outputs/figures/*.png.

Formatting principles:
  - Proper, consistent typography, margins (0.70" L/R, 0.65" T/B), line spacing (1.16)
  - Continuous document flow from Chapter 1 through Appendix A (NO arbitrary mid-report page breaks!)
  - Explicit Word XML controls: keep_with_next on headings/captions/table titles,
    cantSplit on table rows, tblHeader on repeating header rows, exact tblGrid widths
  - Target: ~21–25 densely filled, zero-blank-space pages, well under 2.0 MB
"""

import json
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
OUT_DIR = ROOT / "outputs"
RESULTS_PATH = OUT_DIR / "results.json"
REPORT_PATH = ROOT / "Week3_Model_Evaluation_Report.docx"

# Cohesive Executive Palette
NAVY_HEX = "1B365D"
TEAL_HEX = "0D9488"
CORAL_HEX = "DC4C64"
BLUE_HEX = "2563EB"
AMBER_HEX = "D97706"
PURPLE_HEX = "7C3AED"
SLATE_HEX = "64748B"
BORDER_HEX = "CBD5E1"
TINT_HEX = "F1F5F9"
SOFT_BG_HEX = "F8FAFC"
TEAL_TINT_HEX = "ECFDF5"
NAVY_TINT_HEX = "EFF6FF"
AMBER_TINT_HEX = "FFFBEB"
CORAL_TINT_HEX = "FFF1F2"

NAVY = RGBColor(0x1B, 0x36, 0x5D)
TEAL = RGBColor(0x0D, 0x94, 0x88)
CORAL = RGBColor(0xDC, 0x4C, 0x64)
BLUE = RGBColor(0x25, 0x63, 0xEB)
AMBER = RGBColor(0xD9, 0x77, 0x06)
SLATE = RGBColor(0x64, 0x74, 0x8B)
DARK = RGBColor(0x1E, 0x29, 0x3B)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)

FONT_BODY = "Calibri"
FONT_MONO = "Consolas"
CONTENT_W = 7.10  # 8.5 - 2 * 0.70

fig_counter = 0
tbl_counter = 0


def next_fig() -> int:
    global fig_counter
    fig_counter += 1
    return fig_counter


def next_tbl() -> int:
    global tbl_counter
    tbl_counter += 1
    return tbl_counter


# ---------------------------------------------------------------------------
# Low-level OOXML Helpers
# ---------------------------------------------------------------------------
def set_cell_shading(cell, fill_hex: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>'))


def set_cell_margins(cell, top=55, bottom=55, left=85, right=85) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        n = OxmlElement(f"w:{side}")
        n.set(qn("w:w"), str(val))
        n.set(qn("w:type"), "dxa")
        tcMar.append(n)
    tcPr.append(tcMar)


def set_cell_borders(cell, top=None, bottom=None, left=None, right=None) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    for side, spec in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        if spec is None:
            continue
        color, sz, val = spec
        el = tcBorders.find(qn(f"w:{side}"))
        if el is None:
            el = OxmlElement(f"w:{side}")
            tcBorders.append(el)
        el.set(qn("w:val"), val)
        if val != "none":
            el.set(qn("w:sz"), str(sz))
            el.set(qn("w:space"), "0")
            el.set(qn("w:color"), color)


def clear_table_borders(table) -> None:
    tblPr = table._tbl.tblPr
    tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
            "</w:tblBorders>"
        )
    )


def set_table_fixed_widths(table, col_widths: list[float]) -> None:
    table.autofit = False
    tblPr = table._tbl.tblPr
    tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    total_twips = int(round(sum(col_widths) * 1440))
    tblW = tblPr.find(qn("w:tblW"))
    if tblW is not None:
        tblPr.remove(tblW)
    tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_twips}" w:type="dxa"/>'))

    old_grid = table._tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        table._tbl.remove(old_grid)
    new_grid = OxmlElement("w:tblGrid")
    for w in col_widths:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(int(round(w * 1440))))
        new_grid.append(gc)
    table._tbl.insert(1, new_grid)

    for row in table.rows:
        for cell, w in zip(row.cells, col_widths):
            tw = int(round(w * 1440))
            cell.width = Inches(w)
            tcPr = cell._tc.get_or_add_tcPr()
            tcW = tcPr.find(qn("w:tcW"))
            if tcW is not None:
                tcPr.remove(tcW)
            tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{tw}" w:type="dxa"/>'))


def set_row_cant_split(row) -> None:
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))


def set_row_header(row) -> None:
    row._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))


def set_para_bottom_border(p, color_hex: str = TEAL_HEX, sz: int = 12, space: int = 3) -> None:
    p._p.get_or_add_pPr().append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}>'
            f'<w:bottom w:val="single" w:sz="{sz}" w:space="{space}" w:color="{color_hex}"/>'
            "</w:pBdr>"
        )
    )


def add_field(paragraph, field_name: str, size: float = 8.0, color: RGBColor = SLATE) -> None:
    run = paragraph.add_run()
    run.font.name = FONT_BODY
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run._r.extend(
        [
            parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'),
            parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_name} </w:instrText>'),
            parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'),
            parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'),
        ]
    )


def style_run(run, size: float = 9.4, bold: bool = False, italic: bool = False, color: RGBColor = DARK, font_name: str = FONT_BODY):
    run.font.name = font_name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    return run


# ---------------------------------------------------------------------------
# High-Level Document Components
# ---------------------------------------------------------------------------
def add_chapter(doc, num: str, title: str, space_before: float = 15) -> None:
    eyebrow = doc.add_paragraph()
    eyebrow.paragraph_format.space_before = Pt(space_before)
    eyebrow.paragraph_format.space_after = Pt(1.0)
    eyebrow.paragraph_format.keep_with_next = True
    eyebrow.paragraph_format.line_spacing = 1.0
    label = f"CHAPTER {num}" if num.isdigit() else num
    style_run(eyebrow.add_run(label), size=7.8, bold=True, color=TEAL)

    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(6.0)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.line_spacing = 1.08
    style_run(p.add_run(title), size=13.5, bold=True, color=NAVY)
    set_para_bottom_border(p, TEAL_HEX, sz=14, space=3)


def add_h2(doc, num: str, title: str, space_before: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(3.0)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.line_spacing = 1.1
    style_run(p.add_run(f"{num}  "), size=10.2, bold=True, color=TEAL)
    style_run(p.add_run(title), size=10.2, bold=True, color=NAVY)


def add_body(doc, text: str, space_after: float = 5.2, size: float = 9.8, bold_prefix: str = None) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.20
    if bold_prefix:
        style_run(p.add_run(bold_prefix), size=size, bold=True, color=NAVY)
    style_run(p.add_run(text), size=size, color=DARK)


def add_bullet(doc, lead: str, text: str, space_after: float = 3.4, size: float = 9.5) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.14)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.18
    style_run(p.add_run("▪  "), size=size - 0.5, bold=True, color=TEAL)
    if lead:
        style_run(p.add_run(f"{lead} "), size=size, bold=True, color=NAVY)
    style_run(p.add_run(text), size=size, color=DARK)


def add_callout(doc, label: str, body: str, tone: str = "teal", space_after: float = 5.5) -> None:
    tone_map = {
        "teal": (TEAL_HEX, TEAL_TINT_HEX, TEAL),
        "navy": (NAVY_HEX, NAVY_TINT_HEX, NAVY),
        "amber": (AMBER_HEX, AMBER_TINT_HEX, AMBER),
        "coral": (CORAL_HEX, CORAL_TINT_HEX, CORAL),
    }
    b_hex, f_hex, l_col = tone_map.get(tone, tone_map["teal"])
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(tbl)
    set_table_fixed_widths(tbl, [CONTENT_W])
    set_row_cant_split(tbl.rows[0])
    c = tbl.cell(0, 0)
    set_cell_shading(c, f_hex)
    set_cell_margins(c, top=70, bottom=70, left=130, right=115)
    set_cell_borders(c, left=(b_hex, 22, "single"), top=(BORDER_HEX, 4, "single"), bottom=(BORDER_HEX, 4, "single"), right=(BORDER_HEX, 4, "single"))
    p = c.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.15
    style_run(p.add_run(f"{label}  "), size=8.6, bold=True, color=l_col)
    style_run(p.add_run(body), size=8.6, color=DARK)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(space_after)
    sp.paragraph_format.line_spacing = Pt(1)


def add_equation(doc, eq_text: str, note: str = "", space_after: float = 4.5) -> None:
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(tbl)
    set_table_fixed_widths(tbl, [CONTENT_W])
    set_row_cant_split(tbl.rows[0])
    c = tbl.cell(0, 0)
    set_cell_shading(c, SOFT_BG_HEX)
    set_cell_margins(c, top=60, bottom=60, left=130, right=110)
    set_cell_borders(c, left=(NAVY_HEX, 14, "single"), top=(BORDER_HEX, 4, "single"), bottom=(BORDER_HEX, 4, "single"), right=(BORDER_HEX, 4, "single"))
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_after = Pt(2 if note else 0)
    p.paragraph_format.line_spacing = 1.1
    style_run(p.add_run(eq_text), size=9.4, bold=True, italic=True, color=NAVY, font_name="Cambria")
    if note:
        p2 = c.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p2.paragraph_format.space_after = Pt(0)
        p2.paragraph_format.line_spacing = 1.08
        style_run(p2.add_run(note), size=7.8, italic=True, color=SLATE)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(space_after)
    sp.paragraph_format.line_spacing = Pt(1)


def add_code_block(doc, code_text: str, title: str = "", space_after: float = 5.0) -> None:
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(3)
        pt.paragraph_format.space_after = Pt(1.5)
        pt.paragraph_format.keep_with_next = True
        style_run(pt.add_run(title), size=7.9, bold=True, color=NAVY)
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(tbl)
    set_table_fixed_widths(tbl, [CONTENT_W])
    set_row_cant_split(tbl.rows[0])
    c = tbl.cell(0, 0)
    set_cell_shading(c, TINT_HEX)
    set_cell_margins(c, top=65, bottom=65, left=110, right=100)
    set_cell_borders(c, left=(SLATE_HEX, 12, "single"), top=(BORDER_HEX, 4, "single"), bottom=(BORDER_HEX, 4, "single"), right=(BORDER_HEX, 4, "single"))
    p = c.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.06
    style_run(p.add_run(code_text.strip("\n")), size=7.3, color=DARK, font_name=FONT_MONO)
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(space_after)
    sp.paragraph_format.line_spacing = Pt(1)


def add_table(doc, title: str, headers: list[str], rows: list[list[str]], col_widths: list[float], alignments: list = None, highlight_row: int = None, highlight_fill: str = TEAL_TINT_HEX, font_size: float = 8.0, pad_v: int = 56, footnote: str = "") -> int:
    tnum = next_tbl()
    if title:
        tp = doc.add_paragraph()
        tp.paragraph_format.space_before = Pt(5.5)
        tp.paragraph_format.space_after = Pt(2.2)
        tp.paragraph_format.keep_with_next = True
        style_run(tp.add_run(f"Table {tnum}: "), size=8.4, bold=True, color=TEAL)
        style_run(tp.add_run(title), size=8.4, bold=True, color=NAVY)

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(tbl)
    set_table_fixed_widths(tbl, col_widths)
    if alignments is None:
        alignments = [WD_ALIGN_PARAGRAPH.LEFT] + [WD_ALIGN_PARAGRAPH.CENTER] * (len(headers) - 1)

    hdr_row = tbl.rows[0]
    set_row_cant_split(hdr_row)
    set_row_header(hdr_row)
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        set_cell_shading(cell, NAVY_HEX)
        set_cell_margins(cell, top=52, bottom=52, left=65, right=65)
        set_cell_borders(cell, bottom=(TEAL_HEX, 12, "single"))
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = alignments[j]
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        style_run(p.add_run(h_text), size=font_size, bold=True, color=WHITE)

    for i, r_data in enumerate(rows):
        row = tbl.rows[i + 1]
        set_row_cant_split(row)
        is_hl = highlight_row is not None and i == highlight_row
        fill = highlight_fill if is_hl else (TINT_HEX if i % 2 == 1 else "FFFFFF")
        is_last = i == len(rows) - 1
        for j, val in enumerate(r_data):
            cell = row.cells[j]
            set_cell_shading(cell, fill)
            set_cell_margins(cell, top=max(pad_v, 48), bottom=max(pad_v, 48), left=68, right=68)
            set_cell_borders(cell, bottom=(NAVY_HEX if is_last else BORDER_HEX, 8 if is_last else 4, "single"))
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = alignments[j]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.12
            style_run(p.add_run(str(val)), size=max(font_size, 7.6), bold=(j == 0 or is_hl), color=NAVY if (j == 0 and is_hl) else DARK)

    if footnote:
        fp = doc.add_paragraph()
        fp.paragraph_format.space_before = Pt(2.0)
        fp.paragraph_format.space_after = Pt(4.5)
        fp.paragraph_format.line_spacing = 1.08
        style_run(fp.add_run(footnote), size=7.3, italic=True, color=SLATE)
    else:
        sp = doc.add_paragraph()
        sp.paragraph_format.space_after = Pt(4.0)
        sp.paragraph_format.line_spacing = Pt(1)
    return tnum


def add_figure(doc, img_path: str, width_in: float, caption: str) -> int:
    fnum = next_fig()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4.5)
    p.paragraph_format.space_after = Pt(2.0)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(img_path, width=Inches(width_in))

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.space_before = Pt(0)
    cap.paragraph_format.space_after = Pt(5.5)
    cap.paragraph_format.line_spacing = 1.08
    style_run(cap.add_run(f"Figure {fnum}: "), size=7.8, bold=True, color=NAVY)
    style_run(cap.add_run(caption), size=7.8, italic=True, color=SLATE)
    return fnum


def setup_headers_footers(doc) -> None:
    section = doc.sections[0]
    section.different_first_page_header_footer = True

    # Running Header (pages 2+)
    hdr = section.header
    hp = hdr.paragraphs[0]
    tbl = hdr.add_table(rows=1, cols=2, width=Inches(CONTENT_W))
    clear_table_borders(tbl)
    set_table_fixed_widths(tbl, [4.6, 2.5])
    c0, c1 = tbl.cell(0, 0), tbl.cell(0, 1)
    set_cell_borders(c0, bottom=(TEAL_HEX, 8, "single"))
    set_cell_borders(c1, bottom=(TEAL_HEX, 8, "single"))
    set_cell_margins(c0, top=0, bottom=38, left=0, right=0)
    set_cell_margins(c1, top=0, bottom=38, left=0, right=0)
    p0 = c0.paragraphs[0]
    p0.paragraph_format.space_after = Pt(0)
    style_run(p0.add_run("WEEK 3  •  UNSUPERVISED LEARNING & MODEL EVALUATION REPORT"), size=7.5, bold=True, color=NAVY)
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_after = Pt(0)
    style_run(p1.add_run("AI Pioneers Internship  |  YuvaIntern"), size=7.5, italic=True, color=SLATE)
    hp._element.getparent().remove(hp._element)

    # Running Footer (pages 2+)
    ftr = section.footer
    fp = ftr.paragraphs[0]
    tbl_f = ftr.add_table(rows=1, cols=2, width=Inches(CONTENT_W))
    clear_table_borders(tbl_f)
    set_table_fixed_widths(tbl_f, [5.0, 2.1])
    fc0, fc1 = tbl_f.cell(0, 0), tbl_f.cell(0, 1)
    set_cell_borders(fc0, top=(BORDER_HEX, 6, "single"))
    set_cell_borders(fc1, top=(BORDER_HEX, 6, "single"))
    set_cell_margins(fc0, top=38, bottom=0, left=0, right=0)
    set_cell_margins(fc1, top=38, bottom=0, left=0, right=0)
    fl = fc0.paragraphs[0]
    fl.paragraph_format.space_after = Pt(0)
    style_run(fl.add_run("Breast Cancer Wisconsin (Diagnostic)  •  Technical Evaluation & Clustering Analysis"), size=7.4, color=SLATE)
    fr = fc1.paragraphs[0]
    fr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    fr.paragraph_format.space_after = Pt(0)
    style_run(fr.add_run("Page "), size=7.4, color=SLATE)
    add_field(fr, "PAGE", 7.4, SLATE)
    style_run(fr.add_run(" of "), size=7.4, color=SLATE)
    add_field(fr, "NUMPAGES", 7.4, SLATE)
    fp._element.getparent().remove(fp._element)

    # Clean minimal first-page footer
    ff = section.first_page_footer.paragraphs[0]
    ff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    style_run(ff.add_run("AI Pioneers Internship  •  YuvaIntern  •  Week 3 Deliverable  •  Reproducible scikit-learn Technical Report"), size=7.5, color=SLATE)


def main() -> None:
    global fig_counter, tbl_counter
    fig_counter = 0
    tbl_counter = 0

    with open(RESULTS_PATH, "r", encoding="utf-8") as f:
        res = json.load(f)

    ds = res["dataset"]
    pca = res["pca"]
    cl = res["clustering"]
    sup = res["supervised"]
    best = sup["best_model"]
    figs = res["figures"]
    km30 = cl["methods"][0]
    ward30 = cl["methods"][2]

    doc = Document()
    normal = doc.styles["Normal"]
    normal.font.name = FONT_BODY
    normal.font.size = Pt(9.2)
    normal.font.color.rgb = DARK

    section = doc.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11.0)
    section.left_margin = Inches(0.70)
    section.right_margin = Inches(0.70)
    section.top_margin = Inches(0.65)
    section.bottom_margin = Inches(0.62)
    section.header_distance = Inches(0.28)
    section.footer_distance = Inches(0.26)
    setup_headers_footers(doc)

    # =======================================================================
    # PAGE 1: DEDICATED EXECUTIVE COVER PAGE (Rich, balanced, zero clutter)
    # =======================================================================
    hero = doc.add_table(rows=1, cols=1)
    hero.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(hero)
    set_table_fixed_widths(hero, [CONTENT_W])
    set_row_cant_split(hero.rows[0])
    hc = hero.cell(0, 0)
    set_cell_shading(hc, NAVY_HEX)
    set_cell_margins(hc, top=420, bottom=380, left=340, right=340)
    set_cell_borders(hc, bottom=(TEAL_HEX, 36, "single"))

    p = hc.paragraphs[0]
    p.paragraph_format.space_after = Pt(14)
    style_run(p.add_run("AI PIONEERS INTERNSHIP  •  YUVAINTERN  •  WEEK 3 TECHNICAL REPORT"), size=9.0, bold=True, color=RGBColor(0x5E, 0xEA, 0xD4))

    p2 = hc.add_paragraph()
    p2.paragraph_format.space_after = Pt(10)
    p2.paragraph_format.line_spacing = 1.08
    style_run(p2.add_run("Unsupervised Learning &\nModel Evaluation"), size=30.0, bold=True, color=WHITE)

    p3 = hc.add_paragraph()
    p3.paragraph_format.space_after = Pt(18)
    p3.paragraph_format.line_spacing = 1.25
    style_run(
        p3.add_run(
            "A Comprehensive Technical Guide and Empirical Study Covering K-Means & Hierarchical Clustering, "
            "PCA & t-SNE Dimensionality Reduction, Stratified Cross-Validation, Classification Metrics, "
            "ROC-AUC, Threshold Optimization, Hyperparameter Tuning & Error Analysis"
        ),
        size=10.8,
        italic=True,
        color=RGBColor(0xE2, 0xE8, 0xF0),
    )

    p4 = hc.add_paragraph()
    p4.paragraph_format.space_after = Pt(0)
    style_run(p4.add_run("Benchmark Dataset:  "), size=9.0, bold=True, color=RGBColor(0x5E, 0xEA, 0xD4))
    style_run(p4.add_run("Breast Cancer Wisconsin (Diagnostic)  —  569 Samples × 30 Features"), size=9.0, color=WHITE)

    # Subtle spacer
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(22)

    # Key Findings KPI Grid (2x2 large cover cards!)
    cov_kpis = [
        ("DATASET INTEGRITY", f"{ds['n_samples']} × {ds['n_features']}", f"{ds['n_missing']} missing · {ds['n_duplicates']} duplicates · {ds['n_high_corr_pairs_ge_090']} pairs |r| ≥ 0.90", NAVY_HEX, NAVY),
        ("DIMENSIONALITY REDUCTION", f"{pca['n_components_95']} PCs = {pca['var_at_95_pct']:.1f}%", f"67% fewer features vs. 30D · 2D captures {pca['pc12_variance_pct']:.1f}%", TEAL_HEX, TEAL),
        ("BEST UNSUPERVISED CLUSTER", f"{km30['aligned_accuracy']*100:.2f}% Acc", f"K-Means (30D) · ARI {km30['ari']:.4f} · Silhouette {km30['silhouette']:.4f}", BLUE_HEX, BLUE),
        ("SELECTED SUPERVISED MODEL", f"{best['test_roc_auc']:.4f} AUC", f"Tuned {sup['best_model_name']} · CV AUC {best['tuned_cv_roc_auc']:.4f} · F1 {best['test_f1']*100:.2f}%", CORAL_HEX, CORAL),
    ]
    ck = doc.add_table(rows=2, cols=2)
    ck.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(ck)
    set_table_fixed_widths(ck, [CONTENT_W / 2.0, CONTENT_W / 2.0])
    for idx, (k_lbl, k_val, k_sub, k_hex, k_col) in enumerate(cov_kpis):
        ri, ci = divmod(idx, 2)
        set_row_cant_split(ck.rows[ri])
        cell = ck.cell(ri, ci)
        set_cell_shading(cell, TINT_HEX)
        set_cell_margins(cell, top=160, bottom=150, left=160, right=140)
        set_cell_borders(cell, top=(k_hex, 22, "single"), left=("FFFFFF", 18, "single"), right=("FFFFFF", 18, "single"), bottom=("FFFFFF", 24, "single"))
        cp1 = cell.paragraphs[0]
        cp1.paragraph_format.space_after = Pt(4)
        style_run(cp1.add_run(k_lbl), size=7.8, bold=True, color=SLATE)
        cp2 = cell.add_paragraph()
        cp2.paragraph_format.space_after = Pt(3)
        style_run(cp2.add_run(k_val), size=19.0, bold=True, color=k_col)
        cp3 = cell.add_paragraph()
        cp3.paragraph_format.space_after = Pt(0)
        style_run(cp3.add_run(k_sub), size=8.0, color=DARK)

    sp2 = doc.add_paragraph()
    sp2.paragraph_format.space_after = Pt(22)

    # What This Report Covers box
    cov_scope = doc.add_table(rows=1, cols=1)
    cov_scope.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(cov_scope)
    set_table_fixed_widths(cov_scope, [CONTENT_W])
    set_row_cant_split(cov_scope.rows[0])
    sc = cov_scope.cell(0, 0)
    set_cell_shading(sc, SOFT_BG_HEX)
    set_cell_margins(sc, top=150, bottom=150, left=180, right=180)
    set_cell_borders(sc, left=(TEAL_HEX, 20, "single"), top=(BORDER_HEX, 6, "single"), bottom=(BORDER_HEX, 6, "single"), right=(BORDER_HEX, 6, "single"))
    sp_h = sc.paragraphs[0]
    sp_h.paragraph_format.space_after = Pt(8)
    style_run(sp_h.add_run("DOCUMENT HIGHLIGHTS & COVERAGE"), size=8.8, bold=True, color=NAVY)
    highlights = [
        ("Complete Theory + Empirical Proof: ", "Mathematical formulations, intuition, pitfalls, and real experiments on 569 diagnostic biopsies."),
        ("14 Publication-Grade Visualizations: ", "EDA distributions, correlation heatmap, PCA scree & loadings, t-SNE manifold, Elbow, Silhouette profile, Ward dendrogram, linkage comparison, CV split schematic, ROC curves with inset, PR/threshold curves, confusion matrix, learning curve & feature importance."),
        ("Leak-Free Engineering Discipline: ", "StandardScaler & PCA embedded inside scikit-learn Pipelines; honest model selection strictly via 5-Fold Stratified CV ROC-AUC."),
        ("Fully Reproducible Codebase: ", "Deterministic scripts (random_state = 42), structured JSON/CSV outputs, README, requirements.txt & .gitignore."),
    ]
    for h_lead, h_body in highlights:
        hp = sc.add_paragraph()
        hp.paragraph_format.left_indent = Inches(0.18)
        hp.paragraph_format.first_line_indent = Inches(-0.13)
        hp.paragraph_format.space_after = Pt(5.0)
        hp.paragraph_format.line_spacing = 1.18
        style_run(hp.add_run("▸  "), size=8.5, bold=True, color=TEAL)
        style_run(hp.add_run(h_lead), size=8.7, bold=True, color=NAVY)
        style_run(hp.add_run(h_body), size=8.6, color=DARK)

    sp3 = doc.add_paragraph()
    sp3.paragraph_format.space_after = Pt(28)

    # Cover Metadata Footer Table
    meta = doc.add_table(rows=2, cols=3)
    meta.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(meta)
    set_table_fixed_widths(meta, [2.45, 2.35, 2.30])
    meta_items = [
        [("PROGRAM", "AI Pioneers Internship (YuvaIntern)"), ("DELIVERABLE", "Week 3 — Model Evaluation Report"), ("DATE", "December 2026")],
        [("SOFTWARE STACK", "Python 3.14 · scikit-learn · SciPy"), ("ALGORITHMS", "PCA, t-SNE, K-Means, Ward, LR, SVC, RF"), ("REPRODUCIBILITY", "Seed = 42 · Leak-Free CV")],
    ]
    for ri in range(2):
        set_row_cant_split(meta.rows[ri])
        for ci, (mk, mv) in enumerate(meta_items[ri]):
            cell = meta.cell(ri, ci)
            set_cell_borders(cell, top=(TEAL_HEX if ri == 0 else BORDER_HEX, 12 if ri == 0 else 4, "single"))
            set_cell_margins(cell, top=85, bottom=60, left=60, right=60)
            mp = cell.paragraphs[0]
            mp.paragraph_format.space_after = Pt(2)
            style_run(mp.add_run(mk), size=7.0, bold=True, color=SLATE)
            mp2 = cell.add_paragraph()
            mp2.paragraph_format.space_after = Pt(0)
            style_run(mp2.add_run(mv), size=8.4, bold=True, color=NAVY)

    # Intentional break 1: End of Cover Page
    doc.add_page_break()

    # =======================================================================
    # PAGE 2: TABLE OF CONTENTS, LIST OF FIGURES & EXECUTIVE SUMMARY
    # =======================================================================
    toc_hdr = doc.add_paragraph()
    toc_hdr.paragraph_format.space_before = Pt(2)
    toc_hdr.paragraph_format.space_after = Pt(6)
    style_run(toc_hdr.add_run("TABLE OF CONTENTS"), size=13.5, bold=True, color=NAVY)
    set_para_bottom_border(toc_hdr, TEAL_HEX, sz=14, space=3)

    toc_entries = [
        ("Chapter 01", "Project Scope, Objectives & Machine Learning Paradigms", "Objectives, unsupervised vs. supervised, pipeline"),
        ("Chapter 02", "Dataset Description & Exploratory Data Analysis (EDA)", "Summary stats, distributions, multicollinearity, outliers"),
        ("Chapter 03", "Dimensionality Reduction Theory & Empirical Analysis", "PCA math, scree plot, loadings, PCA vs. t-SNE"),
        ("Chapter 04", "Unsupervised Clustering Algorithms", "K-Means, optimal k, Ward linkage, dendrogram, profiling"),
        ("Chapter 05", "Cross-Validation & Leak-Free Evaluation Methodology", "CV strategies compared, split schematic, per-fold stability"),
        ("Chapter 06", "Classification Evaluation Metrics Deep Dive", "Confusion matrix, P/R/F1/MCC, ROC-AUC, PR & thresholds"),
        ("Chapter 07", "Hyperparameter Tuning & Model Selection", "GridSearchCV, search spaces, learning curves, importance"),
        ("Chapter 08", "Detailed Confusion Matrix & Error Analysis", "All-model CMs, unsupervised bridge, false-negative audit"),
        ("Chapter 09", "Limitations, Best Practices & Future Extensions", "Biases, production checklist, roadmap"),
        ("Chapter 10", "Conclusion & Project Reproducibility", "Synthesis, file inventory, code snippet, run guide"),
        ("Appendix A", "Mathematical Reference & Complete Glossary", "24 core terms & summary equations"),
    ]
    toc_tbl = doc.add_table(rows=len(toc_entries), cols=3)
    toc_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(toc_tbl)
    set_table_fixed_widths(toc_tbl, [1.05, 3.65, 2.40])
    for i, (ch, ch_title, ch_desc) in enumerate(toc_entries):
        row = toc_tbl.rows[i]
        set_row_cant_split(row)
        fill = TINT_HEX if i % 2 == 1 else "FFFFFF"
        for j, (txt, bld, col, sz) in enumerate([
            (ch, True, TEAL, 8.3),
            (ch_title, True, NAVY, 8.5),
            (ch_desc, False, SLATE, 7.6),
        ]):
            c = row.cells[j]
            set_cell_shading(c, fill)
            set_cell_margins(c, top=46, bottom=46, left=65, right=65)
            set_cell_borders(c, bottom=(BORDER_HEX, 4, "single"))
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            style_run(p.add_run(txt), size=sz, bold=bld, italic=(j == 2), color=col)

    # Compact Executive Summary right below TOC so Page 2 is richly balanced!
    add_h2(doc, "EXEC", "Executive Summary", space_before=14)
    add_body(
        doc,
        "This report presents a comprehensive, end-to-end technical investigation of unsupervised learning, dimensionality reduction, "
        "cross-validation, classification metrics, and hyperparameter tuning applied to the Breast Cancer Wisconsin (Diagnostic) dataset "
        "(569 fine-needle aspirate biopsies across 30 real-valued cytological descriptors, zero missing values, and 21 strongly collinear "
        "feature pairs with |r| ≥ 0.90). To reflect real clinical screening priorities, the target variable is encoded so Malignant = 1 "
        "(positive class, 37.3%) and Benign = 0 (negative class, 62.7%), emphasizing Recall (Sensitivity) to detect true malignancies.",
        space_after=4.5,
        size=8.9,
    )
    add_body(
        doc,
        f"In the unsupervised phase (zero label access), Principal Component Analysis (PCA) compressed 30 standardized features into "
        f"{pca['n_components_95']} orthogonal components while retaining {pca['var_at_95_pct']:.2f}% of total variance (a 67% dimensionality reduction); "
        f"the first two components alone captured {pca['pc12_variance_pct']:.2f}% variance for clear 2D visualization. Non-linear t-SNE confirmed "
        f"distinct neighborhood separation across the benign and malignant manifolds. K-Means clustering (k = 2, confirmed as optimal by "
        f"Elbow, Silhouette = {km30['silhouette']:.4f}, Davies-Bouldin = {km30['davies_bouldin']:.4f}, and Calinski-Harabasz = {km30['calinski_harabasz']:.1f}) "
        f"recovered natural tumor groupings at {km30['aligned_accuracy']*100:.2f}% aligned accuracy (ARI = {km30['ari']:.4f}, NMI = {km30['nmi']:.4f}). "
        f"Empirical comparison of four hierarchical linkage rules exposed a classic unsupervised pitfall: Complete, Average, and Single linkage "
        f"achieved misleadingly high Silhouettes (0.63–0.66) by peeling off extreme outliers (ARI ≈ 0.00), whereas Ward linkage captured genuine "
        f"macro-clusters (ARI = {ward30['ari']:.4f}, {ward30['aligned_accuracy']*100:.2f}% aligned accuracy), jumping to ARI = {cl['methods'][3]['ari']:.4f} "
        f"after 2D PCA denoising.",
        space_after=4.5,
        size=8.9,
    )
    add_body(
        doc,
        f"In the supervised phase, four leak-free scikit-learn Pipelines (Logistic Regression, RBF/Linear SVC, Random Forest, and PCA(95%) + Logistic Regression) "
        f"were evaluated with 5-Fold Stratified Cross-Validation and tuned via GridSearchCV optimizing ROC-AUC. Adhering strictly to CV-based selection "
        f"without test-set peeking, {sup['best_model_name']} emerged as the winning pipeline (tuned CV ROC-AUC = {best['tuned_cv_roc_auc']:.4f} ± "
        f"{best['tuned_cv_roc_auc_std']:.4f}). On the held-out stratified test set (n = {sup['test_size']}), it delivered "
        f"{best['test_accuracy']*100:.2f}% accuracy, {best['test_precision']*100:.2f}% precision, {best['test_recall']*100:.2f}% recall, "
        f"{best['test_specificity']*100:.2f}% specificity, {best['test_f1']*100:.2f}% F1-score, MCC = {best['test_mcc']:.4f}, and "
        f"ROC-AUC = {best['test_roc_auc']:.4f} (71 TN, 1 FP, 2 FN, 40 TP). Threshold sweeping showed lowering the decision cutoff from 0.50 to 0.30 "
        f"elevated Recall to 97.6% (eliminating one of two missed malignancies) with unchanged Precision (97.6%).",
        space_after=6.0,
        size=8.9,
    )

    add_h2(doc, "MAP", "Visual Guide — Figures Included in This Report", space_before=6)
    fig_guide = [
        ["Fig. 1–2", "Class balance, feature distributions & 14×14 correlation heatmap", "Ch. 02 (EDA)"],
        ["Fig. 3–5", "PCA scree plot, PC1/PC2 loading bars & PCA vs. t-SNE embeddings", "Ch. 03 (Dim. Red.)"],
        ["Fig. 6–9", "Elbow/Silhouette/Dendrogram, DB/CH/Silhouette profile, 4 linkages, 2D PCA clusters", "Ch. 04 (Clustering)"],
        ["Fig. 10", "5-Fold Stratified CV split schematic & per-fold stability lines", "Ch. 05 (Validation)"],
        ["Fig. 11–12", "Test ROC curves (zoomed inset), CV bars, PR curves & threshold sweep", "Ch. 06–07 (Metrics)"],
        ["Fig. 13–14", "Selected-model confusion matrix, learning curve & top-10 feature importance", "Ch. 07–08 (Audit)"],
    ]
    add_table(doc, "Overview of Report Figures & Analytical Scope", ["Figures", "Content Shown", "Chapter"], fig_guide, [0.95, 4.75, 1.40], alignments=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER], font_size=7.6, pad_v=40)

    add_callout(
        doc,
        "NOTE ON CONTINUOUS FORMATTING:",
        "From Chapter 01 through Appendix A, this report uses continuous editorial flow with automatic heading/caption linking (keep-with-next) and repeating table headers — eliminating artificial blank space and awkward page-to-page discontinuities.",
        tone="teal",
        space_after=0,
    )

    # Intentional break 2: Start Chapter 01 cleanly at top of Page 3
    doc.add_page_break()

    # =======================================================================
    # CHAPTER 01: PROJECT SCOPE, OBJECTIVES & ML PARADIGMS
    # =======================================================================
    add_chapter(doc, "01", "Project Scope, Objectives & Machine Learning Paradigms", space_before=2)

    add_h2(doc, "1.1", "Clinical & Analytical Problem Context", space_before=4)
    add_body(
        doc,
        "Breast cancer remains one of the most prevalent malignancies globally, where early and accurate differentiation between benign and malignant "
        "masses directly drives patient survival and reduces unnecessary invasive procedures. Fine-needle aspiration (FNA) biopsy produces digitized "
        "microscopy images from which quantitative descriptors of cell nuclei — such as radius, texture, perimeter, area, concavity, and fractal "
        "dimension — are extracted. High-dimensional tabular measurements of this kind present two complementary analytical challenges: "
        "(1) discovering intrinsic structural groupings and redundant dimensions without assuming prior labels, and (2) training and rigorously "
        "evaluating predictive classifiers whose errors carry asymmetric real-world risk."
    )
    add_body(
        doc,
        "This dual challenge makes the Breast Cancer Wisconsin (Diagnostic) dataset an ideal real-world benchmark for Week 3 of the AI Pioneers "
        "Internship. Unlike toy synthetic datasets, it contains substantial multicollinearity, slight class imbalance, non-spherical cluster tails, "
        "and borderline diagnostic cases that reward disciplined validation and nuanced metric interpretation over naive accuracy chasing."
    )

    add_h2(doc, "1.2", "Alignment with Week 3 Internship Objectives")
    add_table(
        doc,
        "Mapping of Week 3 Objectives to Report Chapters & Empirical Artifacts",
        ["Week 3 Objective", "Concepts Covered", "Report Section", "Empirical Proof"],
        [
            ["Objective 1:\nUnsupervised Learning", "K-Means, Hierarchical (Ward/Complete/Avg/Single), Dendrogram, PCA, t-SNE", "Chapters 03 & 04", "Figs. 3–9; Tables 8–17;\nclustering_metrics.csv"],
            ["Objective 2:\nModel Evaluation", "Stratified K-Fold CV, Confusion Matrix, Precision, Recall, F1, MCC, ROC-AUC, PR, Thresholds", "Chapters 05 & 06", "Figs. 10–13; Tables 18–24;\nmodel_evaluation.csv"],
            ["Objective 2:\nHyperparameter Tuning", "GridSearchCV, search spaces, bias-variance, learning curves, honest selection", "Chapters 07 & 08", "Figs. 11 & 14; Tables 25–31;\nresults.json"],
            ["Objective 3:\nDeliverable Report", "End-to-end clustering + model evaluation report in DOCX format (< 2 MB)", "Full Document +\nGitHub-ready Repo", "Week3_Model_Evaluation_\nReport.docx + .gitignore"],
        ],
        [1.45, 2.35, 1.30, 2.00],
        font_size=7.6,
        pad_v=42,
    )

    add_h2(doc, "1.3", "Unsupervised vs. Supervised Learning Paradigms")
    add_body(
        doc,
        "Machine learning workflows broadly divide into paradigms defined by the presence or absence of ground-truth target labels y during training. "
        "Understanding their complementary roles clarifies why clustering is never a direct substitute for supervised classification, yet remains "
        "indispensable for exploratory discovery, feature compression, anomaly screening, and label generation."
    )
    add_table(
        doc,
        "Comparison of Unsupervised Learning and Supervised Learning Paradigms",
        ["Dimension", "Unsupervised Learning (Ch. 03–04)", "Supervised Learning (Ch. 05–08)"],
        [
            ["Training Input", "Features X only — no target labels y used.", "Paired observations (X, y) with ground-truth labels."],
            ["Primary Goal", "Discover hidden structure, clusters, or compact axes.", "Learn a mapping f: X → y that generalizes to unseen data."],
            ["Core Algorithms Used", "PCA, t-SNE, K-Means, Agglomerative Hierarchical.", "Logistic Regression, SVC (SVM), Random Forest."],
            ["Evaluation Metrics", "Internal: Silhouette, Davies-Bouldin, Calinski-Harabasz.\n(External ARI/NMI only when labels exist post-hoc.)", "Accuracy, Precision, Recall, Specificity, F1, MCC,\nROC-AUC, Average Precision (PR-AUC)."],
            ["Leakage Risk", "Low if labels stay hidden; scaling still affects distances.", "High if scaler/PCA/selection peeks at validation or test folds."],
            ["Typical Real-World Use", "Customer segmentation, EDA, compression, triage.", "Diagnosis, fraud detection, churn prediction, scoring."],
        ],
        [1.45, 2.82, 2.83],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.7,
        pad_v=42,
    )

    add_h2(doc, "1.4", "End-to-End Leak-Free Pipeline Architecture")
    add_body(
        doc,
        "Every experiment in this project follows a strict two-branch reproducible architecture governed by a fixed random seed (random_state = 42). "
        "Branch A runs unsupervised standardization, PCA, t-SNE, K-Means, and Hierarchical Clustering without referencing the target vector y. "
        "Branch B executes a stratified 80/20 train/test split (455 train / 114 test), encloses all preprocessing inside scikit-learn Pipelines "
        "so statistics are learned exclusively on training folds, tunes hyperparameters via 5-Fold Stratified GridSearchCV optimizing ROC-AUC, "
        "and evaluates the CV-selected winner once on the held-out test set."
    )
    add_table(
        doc,
        "Stage-by-Stage Experimental Pipeline Summary",
        ["Stage", "Input", "Operation / Key Tool", "Output / Safeguard"],
        [
            ["1. Ingestion & EDA", "Raw UCI dataset", "load_breast_cancer(as_frame=True), remap 1=Malignant", "569×30 DataFrame, 0 missing, 0 duplicates"],
            ["2. Unsupervised Scaling", "Full X (569×30)", "StandardScaler() (μ = 0, σ = 1 per feature)", "Scale-invariant Euclidean distances (no y used)"],
            ["3. Dim. Reduction", "X_scaled", "PCA (full & 2D/95%) + t-SNE (perplexity = 30)", "Scree, loadings, 2D embeddings, 10 PCs = 95.2%"],
            ["4. Clustering & Audit", "X_scaled & 2D PCA", "K-Means (k=2..8, n_init=20) & Ward/Complete/Avg/Single", "Internal metrics + post-hoc ARI/NMI/Purity"],
            ["5. Stratified Split", "Raw X, y", "train_test_split(test_size=0.20, stratify=y)", "455 train (37.4% M) / 114 test (36.8% M)"],
            ["6. CV & Tuning", "X_train, y_train", "Pipeline + 5-Fold StratifiedKFold + GridSearchCV", "No leakage; best model chosen by CV ROC-AUC"],
            ["7. Final Evaluation", "X_test, y_test", "CM, P/R/F1/Spec/MCC/Kappa/ROC/PR + threshold sweep", "Unbiased generalization estimate & error audit"],
        ],
        [1.30, 1.10, 2.75, 1.95],
        font_size=7.5,
        pad_v=38,
    )

    # =======================================================================
    # CHAPTER 02: DATASET & EXPLORATORY DATA ANALYSIS
    # =======================================================================
    add_chapter(doc, "02", "Dataset Description & Exploratory Data Analysis (EDA)")

    add_h2(doc, "2.1", "Dataset Provenance, Structure & Target Encoding", space_before=4)
    add_body(
        doc,
        "The Breast Cancer Wisconsin (Diagnostic) dataset originates from the University of Wisconsin Hospitals (Wolberg, Street, and Mangasarian, 1995) "
        "and is distributed via the UCI Machine Learning Repository and scikit-learn. Each of the 569 rows represents one patient’s digitized FNA cell-nucleus "
        "slide described by 10 base morphological measurements computed across three summary statistics per image — Mean (10 features), Standard Error (10), "
        "and Worst/largest mean of three extreme nuclei (10) — yielding exactly 30 continuous predictors."
    )
    add_bullet(doc, "Base Morphological Measurements (10):", "radius, texture (gray-scale SD), perimeter, area, smoothness (local radius variation), compactness (perimeter²/area − 1), concavity (severity of concave contour portions), concave points (count of concave portions), symmetry, and fractal dimension (‘coastline approximation’ − 1).")
    add_bullet(doc, "Target Remapping (Positive = Malignant):", "In scikit-learn’s default encoding, Benign = 1 and Malignant = 0. To align with clinical screening conventions, we explicitly invert the target so Malignant = 1 (n = 212, 37.3%) and Benign = 0 (n = 357, 62.7%). Consequently, a False Negative (FN) represents a missed cancer — the highest-cost diagnostic error.")
    add_bullet(doc, "Data Integrity:", "Automated auditing confirmed zero missing values (0 NaN), zero duplicate rows, and strictly positive/non-negative numeric ranges across all 30 columns — removing any need for imputation while still requiring standardization due to orders-of-magnitude scale differences (e.g., worst area reaches 4,254 vs. mean smoothness ≈ 0.096).")

    add_h2(doc, "2.2", "Descriptive Statistics Across Key Feature Groups")
    ds_rows = []
    for r in ds["descriptive_stats"]:
        ds_rows.append([
            r["feature"], f"{r['mean']:.3f}", f"{r['std']:.3f}", f"{r['min']:.3f}",
            f"{r['median']:.3f}", f"{r['max']:.3f}", f"{r['benign_mean']:.3f}",
            f"{r['malignant_mean']:.3f}", f"{r['ratio_m_to_b']:.2f}×",
        ])
    add_table(
        doc,
        "Descriptive Statistics & Class-Conditional Means (15 Representative Features)",
        ["Feature", "Mean", "Std", "Min", "Median", "Max", "Benign μ", "Malig. μ", "M / B"],
        ds_rows,
        [1.56, 0.68, 0.68, 0.64, 0.68, 0.72, 0.74, 0.74, 0.66],
        font_size=7.2,
        pad_v=34,
        footnote="Note: M/B denotes the ratio of malignant mean to benign mean. Concavity (5.43×) and concave points (3.42×) show the sharpest relative separation.",
    )
    add_body(
        doc,
        "Class-conditional means reveal strong morphological separation before any model is trained. Malignant nuclei exhibit markedly larger physical "
        "footprints (worst area averages 1,422.3 vs. 558.9 for benign, a 2.54× increase) and dramatically deeper boundary indentations "
        "(mean concavity is 0.161 vs. 0.046; mean concave points is 0.088 vs. 0.026). By contrast, mean fractal dimension averages nearly identically "
        "across classes (0.063 vs. 0.063), indicating minimal univariate discriminatory power despite contributing orthogonal shape variance to PCA."
    )

    add_h2(doc, "2.3", "Class Balance & Feature Distributions")
    add_figure(
        doc,
        figs["eda_overview"],
        6.75,
        "Class distribution (A) and normalized class-conditional histograms for mean radius (B), mean concave points (C), worst area (D), and mean texture (E).",
    )
    add_body(
        doc,
        "The benign-to-malignant ratio is roughly 1.68:1 (62.7% vs. 37.3%) — mild imbalance that warrants stratified splitting and metrics beyond raw "
        "accuracy (Precision, Recall, F1, MCC, PR-AUC). Histograms confirm right-skewed tails in malignant tumors (especially worst area) and partial "
        "overlap in the mid-range of mean radius (13–15 mm) and mean texture (18–23), foreshadowing where both unsupervised clustering and linear "
        "classifiers encounter borderline cases."
    )

    add_h2(doc, "2.4", "Multicollinearity Analysis & Correlation Structure")
    add_figure(
        doc,
        figs["correlation_heatmap"],
        6.25,
        "Pearson correlation matrix across 14 representative mean (M:) and worst (W:) features. Strong collinear blocks (|r| ≥ 0.70) are annotated directly.",
    )
    corr_rows = [[r["f1"], r["f2"], f"{r['r']:+.4f}", "Geometric redundancy" if "radius" in r["f1"] or "perimeter" in r["f1"] or "area" in r["f1"] else "Shape / summary link"] for r in ds["top_corr_pairs"]]
    add_table(
        doc,
        f"Top 10 Most Strongly Correlated Feature Pairs ({ds['n_high_corr_pairs_ge_090']} Pairs Have |r| ≥ 0.90)",
        ["Feature 1", "Feature 2", "Pearson r", "Source of Collinearity"],
        corr_rows,
        [2.05, 2.05, 1.00, 2.00],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.4,
        pad_v=34,
    )
    add_body(
        doc,
        "Extreme multicollinearity is pervasive: mean radius, mean perimeter, and mean area correlate at r = 0.986–0.998 simply by Euclidean geometry "
        "(P = 2πr, A = πr²). Similarly, concavity and concave points share r > 0.91. In distance-based clustering (K-Means, Hierarchical), redundant "
        "size features effectively triple-weight tumor size relative to texture or symmetry. In unregularized linear models, collinearity inflates "
        "coefficient variance. These structural realities directly motivate both L2 regularization and PCA dimensionality reduction."
    )

    add_h2(doc, "2.5", "Outlier Audit & Feature Standardization Strategy")
    out_rows = [[r["feature"], str(r["outliers"]), f"{r['pct']:.1f}%", "Heavy right tail (valid extreme tumor)" if "error" not in r["feature"] else "Extreme image variance"] for r in ds["top_outliers"]]
    add_table(
        doc,
        "Top 8 Features by IQR Outlier Count (1.5 × IQR Fence, n = 569)",
        ["Feature", "Outlier Count", "% of Data", "Interpretation"],
        out_rows,
        [2.10, 1.05, 0.95, 3.00],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.5,
        pad_v=34,
    )
    add_body(
        doc,
        "Because medical extreme values frequently represent genuine aggressive tumors rather than sensor errors, outliers were retained rather than "
        "blindly clipped or deleted. However, as Chapter 04 demonstrates, these extreme points profoundly affect single, average, and complete "
        "hierarchical linkage! Before PCA, t-SNE, K-Means, Hierarchical Clustering, Logistic Regression, and SVC, every feature was standardized via z-score scaling:"
    )
    add_equation(
        doc,
        "zⱼ  =  ( xⱼ − μⱼ ) / σⱼ        for each feature j ∈ {1, ..., 30}",
        "Transforms every feature to zero mean (μ = 0) and unit variance (σ = 1) so area (~10³) does not dominate smoothness (~10⁻¹).",
    )
    add_callout(
        doc,
        "PREPROCESSING RULE:",
        "Tree-based models such as Random Forest split on feature order/thresholds independently and are invariant to monotonic scaling — no StandardScaler is required inside the Random Forest pipeline.",
        tone="navy",
    )

    # =======================================================================
    # CHAPTER 03: DIMENSIONALITY REDUCTION THEORY & PRACTICE
    # =======================================================================
    add_chapter(doc, "03", "Dimensionality Reduction Theory & Empirical Analysis")

    add_h2(doc, "3.1", "The Curse of Dimensionality & Why Reduce?", space_before=4)
    add_body(
        doc,
        "As the number of features p increases, the volume of feature space expands exponentially, causing data points to become sparse and pairwise "
        "Euclidean distances to concentrate (the ratio of max-to-min distance shrinks toward 1). This ‘Curse of Dimensionality’ degrades distance-based "
        "clustering, inflates model variance when p is large relative to sample size n, slows computation, and precludes direct human visualization. "
        "Dimensionality reduction resolves these challenges via two families: Feature Selection (keeping a subset of original columns) and Feature "
        "Extraction (projecting columns into a lower-dimensional coordinate system, e.g., PCA or t-SNE)."
    )

    add_h2(doc, "3.2", "Principal Component Analysis (PCA): Mathematical Formulation")
    add_body(
        doc,
        "PCA is an unsupervised linear orthogonal transformation that identifies mutually perpendicular axes (principal components) maximizing "
        "captured variance — equivalently minimizing squared orthogonal reconstruction error. Given the mean-centered, standardized data matrix "
        "Z ∈ ℝⁿˣᵖ, PCA computes the sample covariance matrix Σ and performs eigendecomposition (or equivalently truncated Singular Value Decomposition, "
        "SVD, for numerical stability):"
    )
    add_equation(
        doc,
        "Σ = (1 / (n − 1)) ZᵀZ = V Λ Vᵀ        |        Z = U S Vᵀ        |        T = Z Vₖ",
        "Columns of V are orthonormal eigenvectors (loadings); diagonal λ₁ ≥ λ₂ ≥ ... ≥ λₚ of Λ are eigenvalues (component variances); T ∈ ℝⁿˣᵏ holds projected PC scores.",
    )
    add_equation(
        doc,
        "EVRⱼ  =  λⱼ / ( ∑ᵢ₌₁ᵖ λᵢ )        |        Cumulative Variance(k)  =  ∑ⱼ₌₁ᵏ EVRⱼ",
        "Explained Variance Ratio (EVR) quantifies the share of total standardized variance retained by each principal component.",
    )
    add_bullet(doc, "Key Assumptions:", "Linearity (captures linear correlations only), variance = importance (low-variance directions can occasionally hold discriminative signal), and sensitivity to feature scale (always standardize before PCA when units differ).")
    add_bullet(doc, "Key Benefits:", "Eliminates multicollinearity (PCs are strictly uncorrelated), accelerates downstream modeling, enables 2D/3D visualization, and acts as a low-pass denoiser by discarding trailing noise components.")

    add_h2(doc, "3.3", "Scree Plot, Eigenvalues & Component Selection")
    add_figure(
        doc,
        figs["pca_variance"],
        6.55,
        f"PCA scree plot and cumulative explained variance for PC1–PC15. PC1+PC2 capture {pca['pc12_variance_pct']:.2f}%; {pca['n_components_95']} PCs reach {pca['var_at_95_pct']:.2f}%.",
    )
    pc_tbl_rows = []
    for r in pca["table_pc1_12"]:
        flag = "Kaiser (>1.0) · 2D Viz" if r["pc"] in ("PC1", "PC2") else ("Kaiser (>1.0)" if r["eigenvalue"] >= 1.0 else ("95% cutoff" if r["pc"] == f"PC{pca['n_components_95']}" else "Retained"))
        pc_tbl_rows.append([r["pc"], f"{r['eigenvalue']:.3f}", f"{r['var_pct']:.2f}%", f"{r['cum_var_pct']:.2f}%", flag])
    add_table(
        doc,
        "Variance Decomposition & Eigenvalues for the First 12 Principal Components (of 30)",
        ["Component", "Eigenvalue (λ)", "Individual Var %", "Cumulative Var %", "Selection Criterion"],
        pc_tbl_rows,
        [1.00, 1.25, 1.30, 1.35, 2.20],
        font_size=7.4,
        pad_v=32,
        footnote=f"Summary thresholds: 90% variance @ {pca['n_components_90']} PCs ({pca['var_at_90_pct']:.2f}%) | 95% @ {pca['n_components_95']} PCs ({pca['var_at_95_pct']:.2f}%) | 99% @ {pca['n_components_99']} PCs ({pca['var_at_99_pct']:.2f}%). Remaining 18 PCs (PC13–PC30) total < 3% variance.",
    )
    add_body(
        doc,
        "Notice how three classic component-selection heuristics agree nicely: (1) the Scree ‘elbow’ bends sharply after PC2–PC3; "
        "(2) the Kaiser criterion (λ > 1.0 on standardized data, meaning the component explains more variance than a single raw feature) retains "
        "PC1–PC6 (88.8% variance); and (3) the common ML engineering target of 95% cumulative variance selects exactly k = 10 components — discarding "
        "20 noisy/redundant dimensions (66.7% compression) while keeping 95.16% of total signal. Chapter 07 verifies empirically that Logistic "
        "Regression on just these 10 PCs virtually matches full 30-feature performance!"
    )

    add_h2(doc, "3.4", "Component Loadings & Biological Interpretation")
    add_figure(
        doc,
        figs["pca_loadings"],
        6.80,
        "Diverging horizontal bar charts of the top 10 standardized loading weights on PC1 (left) and PC2 (right).",
    )
    load_rows = []
    for i in range(6):
        l1 = pca["top_loadings"]["PC1"][i]
        l2 = pca["top_loadings"]["PC2"][i]
        l3 = pca["top_loadings"]["PC3"][i]
        load_rows.append([
            f"#{i+1}",
            f"{l1['feature']} ({l1['loading']:+.3f})",
            f"{l2['feature']} ({l2['loading']:+.3f})",
            f"{l3['feature']} ({l3['loading']:+.3f})",
        ])
    add_table(
        doc,
        "Top 6 Original Feature Loadings for PC1, PC2, and PC3",
        ["Rank", "PC1 — Size & Concavity Axis", "PC2 — Fractal vs. Radius Axis", "PC3 — Error / Variability Axis"],
        load_rows,
        [0.52, 2.22, 2.22, 2.14],
        alignments=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.3,
        pad_v=34,
    )
    add_body(
        doc,
        "PCA loadings transform abstract axes into clinically meaningful concepts: PC1 (44.3% variance) loads uniformly and positively on concavity, "
        "concave points, compactness, perimeter, radius, and area — serving as a composite ‘tumor size and border irregularity’ index. PC2 (19.0%) "
        "contrasts fine-grained boundary complexity (positive fractal dimension loadings) against overall tumor bulk (negative radius/area loadings). "
        "PC3 captures measurement variability across nuclei (texture/smoothness/symmetry error terms)."
    )

    add_h2(doc, "3.5", "Linear vs. Non-Linear Reduction: PCA vs. t-SNE (and UMAP)")
    add_figure(
        doc,
        figs["tsne_pca_comparison"],
        6.80,
        "2D linear PCA projection (A) vs. non-linear t-SNE manifold embedding with perplexity = 30 (B). Colors indicate ground-truth labels (reference only).",
    )
    add_table(
        doc,
        "Comparison of Modern Dimensionality Reduction Techniques",
        ["Property", "PCA", "t-SNE", "UMAP (Conceptual)"],
        [
            ["Transformation", "Linear, orthogonal projection", "Non-linear probabilistic embedding", "Non-linear manifold (fuzzy topology)"],
            ["Preserves", "Global variance & large distances", "Local neighborhood probabilities", "Both local & much global structure"],
            ["Out-of-Sample .transform()?", "Yes — fast matrix multiply Z·Vₖ", "No — fit_transform only (no native transform)", "Yes — supports transforming new points"],
            ["Hyperparameters", "n_components (deterministic)", "perplexity, learning_rate, init", "n_neighbors, min_dist"],
            ["Safe for ML Pipelines?", "Yes — ideal inside CV Pipelines", "No — visualization only (not clustering input)", "Sometimes — with caution & tuning"],
            ["Runtime Scaling", "O(np·min(n,p)) — very fast", "O(n log n) approx. (Barnes-Hut)", "Fast on large n, scalable"],
        ],
        [1.50, 1.85, 1.95, 1.80],
        font_size=7.4,
        pad_v=36,
    )
    add_callout(
        doc,
        "COMMON PITFALL — DO NOT CLUSTER DIRECTLY ON t-SNE:",
        "Because t-SNE intentionally distorts global distances and cluster sizes to separate local neighborhoods, apparent gaps or tight blobs in t-SNE (Figure 5B) do not reflect true Euclidean volume. Always use t-SNE strictly for visual exploration, never as input to K-Means or density estimates.",
        tone="amber",
    )

    # =======================================================================
    # CHAPTER 04: UNSUPERVISED CLUSTERING ALGORITHMS
    # =======================================================================
    add_chapter(doc, "04", "Unsupervised Clustering Algorithms & Validation")

    add_h2(doc, "4.1", "Taxonomy of Clustering Families", space_before=4)
    add_body(
        doc,
        "Clustering partitions unlabeled observations into groups (‘clusters’) such that points within the same cluster are highly similar and points "
        "in different clusters are dissimilar. Because ‘similarity’ depends on geometry, density, and scale, no single algorithm dominates every dataset."
    )
    add_table(
        doc,
        "Major Clustering Algorithm Families Compared",
        ["Family", "Representative", "Cluster Geometry", "Needs k?", "Outlier Handling", "Key Limitation"],
        [
            ["Partitional", "K-Means / K-Medoids", "Convex, spherical Voronoi cells", "Yes", "Sensitive (means pulled)", "Poor on rings/moons or unequal sizes"],
            ["Hierarchical", "Agglomerative (Ward, Avg, etc.)", "Nested tree (dendrogram)", "Cut post-hoc", "Linkage-dependent", "O(n²–n³) memory/time; greedy merges"],
            ["Density-Based", "DBSCAN / HDBSCAN", "Arbitrary connected shapes", "No", "Excellent (labels noise −1)", "Struggles with varying cluster density"],
            ["Probabilistic", "Gaussian Mixture Model (GMM)", "Soft elliptical Gaussians", "Yes", "Moderate (covariance fit)", "Can converge to local optima (EM)"],
        ],
        [0.95, 1.40, 1.35, 0.70, 1.25, 1.45],
        font_size=7.3,
        pad_v=36,
    )

    add_h2(doc, "4.2", "K-Means Clustering: Algorithm, Objective & Complexity")
    add_body(
        doc,
        "K-Means iteratively assigns n data points to k cluster centroids to minimize the Within-Cluster Sum of Squares (WCSS), commonly termed Inertia:"
    )
    add_equation(
        doc,
        "min_{C₁..Cₖ}  J  =  ∑ⱼ₌₁ᵏ  ∑_{x ∈ Cⱼ}  ‖ x − μⱼ ‖²        where  μⱼ = (1 / |Cⱼ|) ∑_{x ∈ Cⱼ} x",
        "Objective function of K-Means (Lloyd’s algorithm): minimize total squared Euclidean distance from each point to its assigned cluster mean.",
    )
    add_bullet(doc, "Step 1 — Initialization (K-Means++):", "Choose the first centroid uniformly at random; sample each subsequent centroid with probability proportional to D(x)², its squared distance to the nearest existing centroid. This avoids poor local minima and speeds convergence.")
    add_bullet(doc, "Step 2 — Assignment Step:", "Assign every observation xᵢ to the nearest centroid μⱼ under Euclidean distance.")
    add_bullet(doc, "Step 3 — Update Step:", "Recompute each centroid μⱼ as the arithmetic mean of all points currently assigned to cluster j. Repeat Steps 2–3 until assignments stabilize or centroid shift falls below tolerance (we use n_init = 20 independent restarts and keep the lowest-inertia solution).")
    add_bullet(doc, "Complexity & Assumptions:", "Time complexity is O(t · n · k · p) per run (linear in n — highly scalable). Assumes isotropic, roughly equal-variance spherical clusters; sensitive to scaling and extreme outliers because squared Euclidean distance amplifies large deviations.")

    add_h2(doc, "4.3", "Determining Optimal k: Elbow, Silhouette, DB & CH Analysis")
    add_figure(
        doc,
        figs["clustering_diagnostics"],
        6.85,
        "K-Means Elbow curve (A), Silhouette score across k = 2–8 (B), and truncated Ward Hierarchical dendrogram with 2-cluster cut line (C).",
    )
    add_figure(
        doc,
        figs["kmeans_internal_metrics"],
        6.85,
        "Davies-Bouldin Index (A, lower = better), Calinski-Harabasz Score (B, higher = better), and per-sample Silhouette profile for K-Means at k = 2 (C).",
    )
    k_rows = [[str(r["k"]), f"{r['inertia']:,.1f}", f"{r['silhouette']:.4f}", f"{r['davies_bouldin']:.4f}", f"{r['calinski_harabasz']:.1f}"] for r in cl["k_sweep"]]
    add_table(
        doc,
        "K-Means Internal Validation Metrics Sweep (k = 2 to 8, 30D Scaled Features)",
        ["Clusters (k)", "Inertia (WCSS) ↓", "Silhouette ↑", "Davies-Bouldin ↓", "Calinski-Harabasz ↑"],
        k_rows,
        [1.10, 1.55, 1.40, 1.50, 1.55],
        highlight_row=0,
        highlight_fill=TEAL_TINT_HEX,
        font_size=7.6,
        pad_v=35,
        footnote="Unanimous internal consensus: k = 2 maximizes Silhouette (0.3450) and Calinski-Harabasz (267.7) while minimizing Davies-Bouldin (1.3123).",
    )
    add_body(
        doc,
        "Reading the Silhouette Profile (Figure 7C) provides far richer insight than a single scalar average. Every sample i receives a width s(i) ∈ [−1, +1]: "
        "Cluster 0 (Benign-aligned, teal) is remarkably cohesive with almost every point well above the mean dashed line (0.345), whereas Cluster 1 "
        "(Malignant-aligned, coral) displays a narrower band and a small negative tail — reflecting higher morphological heterogeneity and borderline "
        "tumors sitting closer to the benign centroid. Note also that Inertia decreases monotonically with k (reaching 0 at k = n), so Elbow detection "
        "always looks for diminishing returns rather than the absolute minimum."
    )

    add_h2(doc, "4.4", "Hierarchical Clustering: Linkage Criteria & Dendrograms")
    add_body(
        doc,
        "Agglomerative hierarchical clustering takes a bottom-up approach: start with n singleton clusters and repeatedly merge the two closest clusters "
        "until a single root contains all observations. The resulting binary tree — a dendrogram — records merge order and distance height, allowing "
        "analysts to inspect structure at any granularity without refitting. Unlike K-Means, agglomerative clustering is deterministic (no random seed), "
        "but merge decisions are greedy and permanent, and storing the n×n distance matrix scales at O(n²) memory."
    )
    add_table(
        doc,
        "Hierarchical Linkage Criteria — Mathematical Definition & Behavior",
        ["Linkage", "Inter-Cluster Distance D(A, B)", "Typical Behavior / Pros & Cons"],
        [
            ["Ward", "Increase in total within-cluster SSE when merging A ∪ B", "Minimizes variance; produces balanced, compact clusters (best here)."],
            ["Complete (Max)", "max { d(a, b) : a ∈ A, b ∈ B }", "Tends toward tight diameters; sensitive to extreme outliers."],
            ["Average (UPGMA)", "(1 / |A||B|) ∑ ∑ d(a, b)", "Compromise between single and complete; moderate outlier sensitivity."],
            ["Single (Min)", "min { d(a, b) : a ∈ A, b ∈ B }", "Handles elongated chains; notorious ‘chaining’ peels off 1–2 outliers."],
        ],
        [1.20, 2.55, 3.35],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.5,
        pad_v=36,
    )

    add_h2(doc, "4.5", "Empirical Linkage Comparison — A Classic Unsupervised Pitfall")
    add_figure(
        doc,
        figs["hierarchical_linkage_comparison"],
        6.50,
        "Comparison of Ward, Complete, Average, and Single linkage on 30D scaled data (k = 2). Non-Ward linkages achieve high Silhouette via outlier isolation!",
    )
    link_rows = [[r["method"], f"{r['silhouette']:.4f}", f"{r['davies_bouldin']:.4f}", f"{r['calinski_harabasz']:.1f}", f"{r['ari']:.4f}", f"{r['nmi']:.4f}", f"{r['aligned_accuracy']*100:.2f}%", f"{r['counts']['benign_cluster']} / {r['counts']['malignant_cluster']}"] for r in cl["linkage_comparison"]]
    add_table(
        doc,
        "Empirical Comparison of Four Hierarchical Linkage Criteria (30D Scaled, k = 2)",
        ["Linkage", "Silhouette ↑", "DB ↓", "CH ↑", "ARI ↑*", "NMI ↑*", "Aligned Acc*", "Sizes (B / M)"],
        link_rows,
        [1.05, 0.85, 0.68, 0.65, 0.72, 0.72, 0.90, 1.53],
        highlight_row=0,
        highlight_fill=TEAL_TINT_HEX,
        font_size=7.5,
        pad_v=35,
    )
    add_callout(
        doc,
        "CRITICAL LESSON — ALWAYS INSPECT CLUSTER SIZES:",
        "Complete, Average, and Single linkage all scored Silhouette 0.63–0.66 — nearly DOUBLE Ward’s 0.34! Yet their cluster sizes collapsed into degenerate ~566 vs. 3 splits (peeling off extreme outlier biopsies), yielding ARI ≈ 0.00 and accuracy equal to guessing ‘Benign’ for everyone (62.7%). Never choose a clustering model on Silhouette alone without inspecting cluster balance!",
        tone="coral",
    )

    add_h2(doc, "4.6", "Full 30D Scaled Space vs. 2D PCA Space Clustering")
    add_figure(
        doc,
        figs["clusters_pca_2d"],
        6.85,
        "Unsupervised 30D cluster assignments projected onto PC1–PC2 vs. ground-truth labels (color-aligned post-hoc strictly for visual comparison).",
    )
    cl_rows = [[r["method"], f"{r['silhouette']:.4f}", f"{r['davies_bouldin']:.4f}", f"{r['calinski_harabasz']:.1f}", f"{r['ari']:.4f}", f"{r['nmi']:.4f}", f"{r['purity']*100:.2f}%", f"{r['aligned_accuracy']*100:.2f}%"] for r in cl["methods"]]
    add_table(
        doc,
        "Comprehensive Clustering Benchmark: K-Means vs. Ward (30D Scaled vs. 2D PCA)",
        ["Method", "Silhouette ↑", "DB ↓", "CH ↑", "ARI ↑*", "NMI ↑*", "Purity*", "Aligned Acc*"],
        cl_rows,
        [1.76, 0.80, 0.68, 0.66, 0.74, 0.74, 0.76, 0.96],
        highlight_row=0,
        highlight_fill=TEAL_TINT_HEX,
        font_size=7.5,
        pad_v=36,
        footnote="*Internal metrics use zero labels. External metrics compare cluster assignments against ground-truth diagnosis strictly post-hoc.",
    )
    add_body(
        doc,
        "Two striking findings emerge: (1) In full 30D space, K-Means outperforms Ward linkage substantially (ARI 0.6707 vs. 0.5750; 91.04% vs. 88.05% "
        "aligned accuracy), because iterative centroid refinement recovers slightly shifted boundaries whereas Ward cannot undo early greedy merges. "
        "(2) Projecting onto 2D PCA dramatically tightens internal geometry (Silhouette leaps from ~0.34 to ~0.51; Davies-Bouldin drops from 1.37 to 0.86; "
        "Calinski-Harabasz more than doubles to 580.9) and denoises Ward linkage, raising its ARI from 0.5750 to 0.6594 (+8.4 pp) — nearly tying K-Means!"
    )

    add_h2(doc, "4.7", "Clustering Validation Metrics Reference")
    add_table(
        doc,
        "Summary of Internal (Unsupervised) & External (Post-Hoc) Clustering Metrics",
        ["Metric", "Type", "Formula / Core Idea", "Range & Ideal"],
        [
            ["Silhouette Score", "Internal", "s(i) = (b(i) − a(i)) / max(a(i), b(i)); cohesion vs. separation", "[−1, +1] ↑ higher"],
            ["Davies-Bouldin", "Internal", "Avg max ratio of within-cluster scatter to centroid distance", "[0, ∞) ↓ lower"],
            ["Calinski-Harabasz", "Internal", "(Between-cluster disp. / Within-cluster disp.) × (n−k)/(k−1)", "[0, ∞) ↑ higher"],
            ["Adjusted Rand (ARI)", "External", "Chance-corrected pairwise agreement with true classes", "[−1, +1] ↑ 1.0 = exact"],
            ["Norm. Mutual Info", "External", "Normalized shared entropy 2·I(U;V) / (H(U)+H(V))", "[0, 1] ↑ higher"],
            ["Cluster Purity", "External", "Fraction of samples matching their cluster’s majority class", "[0, 1] ↑ (bias to high k)"],
        ],
        [1.30, 0.72, 3.38, 1.70],
        font_size=7.4,
        pad_v=36,
    )

    add_h2(doc, "4.8", "Profiling the Discovered K-Means Clusters")
    prof_rows = [[r["feature"], f"{r['cluster0_benign']:.3f}", f"{r['cluster1_malignant']:.3f}", f"{r['fold_diff']:.2f}×"] for r in cl["cluster_profile"]]
    add_table(
        doc,
        "Unsupervised K-Means (30D) Cluster Feature Profiles (Original Scale Means)",
        ["Feature", "Cluster 0 (Benign-Aligned, n=380)", "Cluster 1 (Malignant-Aligned, n=189)", "Ratio (C1 / C0)"],
        prof_rows,
        [1.80, 2.05, 2.15, 1.10],
        font_size=7.4,
        pad_v=33,
        footnote="Even without viewing a single diagnosis label, K-Means separates compact, smooth nuclei (Cluster 0) from large, concave nuclei (Cluster 1).",
    )

    # =======================================================================
    # CHAPTER 05: CROSS-VALIDATION & EVALUATION METHODOLOGY
    # =======================================================================
    add_chapter(doc, "05", "Cross-Validation & Leak-Free Evaluation Methodology")

    add_h2(doc, "5.1", "Why Single Train/Test Splits Are Insufficient", space_before=4)
    add_body(
        doc,
        "Evaluating a classifier on a single arbitrary 80/20 split introduces high estimation variance — on a 114-sample test set, flipping just one "
        "borderline case changes accuracy by 0.88% and can alter recall by 2.38%! Worse, repeatedly adjusting hyperparameters to maximize that single "
        "test score leaks test information into model selection, yielding optimistically biased metrics that collapse in production. Cross-Validation (CV) "
        "systematically partitions training data into multiple validation folds to estimate both expected performance (mean) and stability (std dev)."
    )

    add_h2(doc, "5.2", "Cross-Validation Strategies Compared")
    add_table(
        doc,
        "Comparison of Common Cross-Validation Schemes in Scikit-Learn",
        ["Strategy", "Mechanism", "Class Balance?", "Best Used When", "Primary Trade-Off"],
        [
            ["Holdout Split", "Single train/val split (e.g., 80/20)", "Only if stratified", "Massive datasets (n > 100k)", "High variance on small n"],
            ["K-Fold CV", "k equal random folds; train k−1, val 1", "Not guaranteed", "Regression or balanced tasks", "May skew minority classes"],
            ["Stratified K-Fold ★", "k folds preserving exact class ratio", "Yes (exact)", "Classification (used here: k=5)", "Standard low-bias/low-var"],
            ["Repeated Stratified", "Repeat Stratified K-Fold r times", "Yes", "Small datasets needing tighter CI", "r× compute cost"],
            ["LOOCV (k = n)", "Train on n−1 samples, test on 1", "N/A", "Tiny datasets (n < 50)", "High variance; slow"],
            ["GroupKFold", "Keep entity/patient IDs in same fold", "Optional", "Multiple scans per patient", "Prevents patient leakage"],
            ["TimeSeriesSplit", "Expanding window strictly past → future", "N/A", "Forecasting / temporal data", "Fewer early train samples"],
        ],
        [1.25, 1.85, 0.90, 1.60, 1.50],
        highlight_row=2,
        highlight_fill=NAVY_TINT_HEX,
        font_size=7.3,
        pad_v=36,
    )

    add_h2(doc, "5.3", "Preventing Data Leakage with Pipelines")
    add_body(
        doc,
        "Data leakage occurs whenever information from outside the training fold contaminates preprocessing, feature selection, or model fitting. "
        "Common subtle bugs include fitting StandardScaler or PCA on the entire dataset before splitting, applying SMOTE before CV, or selecting "
        "models based on test-set accuracy. Enclosing every stateful step inside a scikit-learn Pipeline guarantees exact fold isolation: "
        "inside each fold, the scaler and PCA fit ONLY on the 4 training partitions (364 rows) and merely .transform() the held-out validation "
        "partition (91 rows). Test data (114 rows) stays untouched until final reporting."
    )

    add_h2(doc, "5.4", "Per-Fold Stratified Cross-Validation Stability Analysis")
    add_figure(
        doc,
        figs["cv_fold_breakdown"],
        6.85,
        "5-Fold Stratified CV split schematic (A) and per-fold validation ROC-AUC across Folds 1–5 for all tuned models (B).",
    )
    fold_rows = []
    for m in sup["models"]:
        fs = m["fold_roc_aucs"]
        fold_rows.append([m["model"], f"{fs[0]:.4f}", f"{fs[1]:.4f}", f"{fs[2]:.4f}", f"{fs[3]:.4f}", f"{fs[4]:.4f}", f"{m['tuned_cv_roc_auc']:.4f} ± {m['tuned_cv_roc_auc_std']:.4f}"])
    add_table(
        doc,
        "Exact Per-Fold Validation ROC-AUC Scores (Tuned Models, 5-Fold Stratified CV)",
        ["Model Pipeline", "Fold 1", "Fold 2", "Fold 3", "Fold 4", "Fold 5", "Mean ± SD"],
        fold_rows,
        [1.56, 0.72, 0.72, 0.72, 0.72, 0.72, 1.94],
        highlight_row=0,
        highlight_fill=NAVY_TINT_HEX,
        font_size=7.4,
        pad_v=36,
    )
    add_body(
        doc,
        "Per-fold inspection reveals a subtle insight invisible in averages alone: Fold 4 is uniformly the hardest split for every linear/kernel model "
        "(LogReg drops from ~0.998 on Folds 1–3 & 5 to 0.9871; PCA+LogReg drops to 0.9839), indicating that a handful of atypical borderline tumors "
        "landed together in Fold 4. Crucially, standard deviations remain remarkably tight (±0.0046 for LogReg; ±0.0055–0.0068 for the others), "
        "demonstrating high stability rather than lucky single-split performance."
    )

    # =======================================================================
    # CHAPTER 06: CLASSIFICATION EVALUATION METRICS DEEP DIVE
    # =======================================================================
    add_chapter(doc, "06", "Classification Evaluation Metrics Deep Dive")

    add_h2(doc, "6.1", "Anatomy of the Binary Confusion Matrix", space_before=4)
    add_body(
        doc,
        "Every threshold-based classification metric derives from the four cells of the 2×2 confusion matrix comparing actual class labels against "
        "predicted class labels. In medical screening (Positive = Malignant), Type I errors (FP) and Type II errors (FN) carry fundamentally different "
        "consequences:"
    )
    add_table(
        doc,
        "Binary Confusion Matrix Structure & Clinical Error Taxonomy (Positive = Malignant)",
        ["Actual \\ Predicted", "Predicted Benign (0)", "Predicted Malignant (1)"],
        [
            ["Actual Benign (0)\n(Total = TN + FP)", "True Negative (TN)\nHealthy case correctly cleared.\nAvoids unnecessary biopsy/stress.", "False Positive (FP) — Type I Error\nBenign case flagged for review.\nCost: follow-up imaging / anxiety."],
            ["Actual Malignant (1)\n(Total = FN + TP)", "False Negative (FN) — Type II Error\nCancer MISSED as benign!\nCost: delayed treatment (HIGH RISK).", "True Positive (TP)\nCancer correctly detected.\nBenefit: timely intervention."],
        ],
        [1.70, 2.70, 2.70],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.6,
        pad_v=46,
    )

    add_h2(doc, "6.2", "Threshold-Dependent Metrics: Formulas & Full Model Table")
    add_table(
        doc,
        "Comprehensive Classification Metrics Reference (Formulas, Intuition & Caveats)",
        ["Metric", "Formula", "What It Measures / When to Prioritize"],
        [
            ["Accuracy", "(TP + TN) / (TP + TN + FP + FN)", "Overall correctness; MISLEADING under heavy class imbalance."],
            ["Balanced Accuracy", "½ · (Recall + Specificity)", "Equal weight to both classes; corrects prevalence skew."],
            ["Precision (PPV)", "TP / (TP + FP)", "Trustworthiness of positive flags; prioritize when FP is costly (spam)."],
            ["Recall (Sensitivity)", "TP / (TP + FN)", "Detection rate of true positives; prioritize when FN is costly (cancer)."],
            ["Specificity (TNR)", "TN / (TN + FP)", "True negative clearance rate; complements Recall (FPR = 1 − Spec)."],
            ["NPV", "TN / (TN + FN)", "Probability a negative prediction is truly benign (reassurance metric)."],
            ["F1-Score", "2 · (P · R) / (P + R)", "Harmonic mean of P and R; penalizes extreme imbalance between them."],
            ["Fβ-Score", "(1 + β²)·(P·R) / (β²·P + R)", "Generalization: β=2 weights Recall 4× more than Precision (medical)."],
            ["MCC", "(TP·TN − FP·FN) / √[(TP+FP)(TP+FN)(TN+FP)(TN+FN)]", "Balanced correlation in [−1, +1]; gold standard for imbalanced binary tasks."],
            ["Cohen’s Kappa (κ)", "(pₒ − pₑ) / (1 − pₑ)", "Agreement beyond chance; 1.0 perfect, 0.0 random guessing."],
        ],
        [1.30, 2.45, 3.35],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.3,
        pad_v=34,
    )
    ext_rows = []
    for i, m in enumerate(sup["models"]):
        lbl = f"{m['model']} ★" if m["model"] == sup["best_model_name"] else m["model"]
        ext_rows.append([
            lbl, f"{m['test_accuracy']*100:.2f}%", f"{m['test_balanced_accuracy']*100:.2f}%",
            f"{m['test_precision']*100:.2f}%", f"{m['test_recall']*100:.2f}%", f"{m['test_specificity']*100:.2f}%",
            f"{m['test_npv']*100:.2f}%", f"{m['test_f1']*100:.2f}%", f"{m['test_mcc']:.4f}", f"{m['test_kappa']:.4f}",
        ])
    add_table(
        doc,
        "Extended Held-Out Test-Set Metrics Across All Four Tuned Pipelines (n = 114)",
        ["Model Pipeline", "Acc", "Bal.Acc", "Prec", "Recall", "Spec", "NPV", "F1", "MCC", "Kappa"],
        ext_rows,
        [1.46, 0.62, 0.65, 0.62, 0.62, 0.62, 0.62, 0.62, 0.64, 0.63],
        highlight_row=0,
        highlight_fill=NAVY_TINT_HEX,
        font_size=7.1,
        pad_v=36,
    )

    add_h2(doc, "6.3", "Threshold-Independent Metrics: ROC-AUC & Precision-Recall Curves")
    add_body(
        doc,
        "Most classifiers output continuous probabilities p(y = 1 | x) ∈ [0, 1] rather than hard labels. Sweeping the decision threshold across all "
        "possible cutoffs traces two complementary diagnostic curves: the Receiver Operating Characteristic (ROC) curve (TPR vs. FPR) and the "
        "Precision-Recall (PR) curve (Precision vs. Recall). ROC-AUC has an elegant probabilistic interpretation: it equals the probability that "
        "a randomly selected malignant tumor receives a higher predicted risk score than a randomly selected benign tumor. PR-AUC (Average Precision, AP) "
        "ignores True Negatives, making it strictly more informative when positive cases are rare (< 5–10% prevalence)."
    )
    add_figure(
        doc,
        figs["model_comparison_roc"],
        6.85,
        "Test-set ROC curves with zoomed top-left inset (A) and baseline vs. tuned 5-Fold CV ROC-AUC with ±1 SD error bars (B).",
    )
    add_figure(
        doc,
        figs["precision_recall_threshold"],
        6.85,
        f"Zoomed Precision-Recall curves with Average Precision (A) and probability threshold trade-off for tuned {sup['best_model_name']} (B).",
    )

    add_h2(doc, "6.4", "Probability Threshold Optimization (Clinical Tuning)")
    th_rows = [[f"{r['threshold']:.2f}", f"{r['precision']*100:.2f}%", f"{r['recall']*100:.2f}%", f"{r['specificity']*100:.2f}%", f"{r['f1']*100:.2f}%", str(r["fp"]), str(r["fn"])] for r in sup["threshold_sweep"]]
    add_table(
        doc,
        f"Decision Threshold Sweep — Tuned {sup['best_model_name']} (Held-Out Test Set, n = 114)",
        ["Threshold", "Precision", "Recall (Sens.)", "Specificity", "F1-Score", "FP", "FN"],
        th_rows,
        [1.00, 1.05, 1.15, 1.05, 1.05, 0.90, 0.90],
        highlight_row=1,
        highlight_fill=TEAL_TINT_HEX,
        font_size=7.6,
        pad_v=36,
        footnote="Default cutoff = 0.50 yields 1 FP / 2 FN (F1 = 96.39%). Lowering to 0.30 achieves 1 FP / 1 FN — lifting Recall to 97.62% & F1 to 97.62% with zero Precision loss!",
    )
    add_body(
        doc,
        "This threshold sweep illustrates why separating probability estimation from the decision rule is essential in applied ML. While 0.50 is the "
        "default cutoff in .predict(), lowering it to 0.30 cuts false negatives in half (2 → 1) with no extra false alarms on the test set — boosting "
        "F1 from 96.39% to 97.62%. In real clinical deployment, thresholds should ALWAYS be chosen on validation/OOF predictions (never the final test "
        "set) to minimize expected domain cost."
    )

    add_h2(doc, "6.5", "Domain-Specific Metric Selection Playbook")
    add_table(
        doc,
        "Recommended Primary Metrics by Real-World Application Domain",
        ["Domain / Task", "Costlier Error", "Primary Metric(s)", "Secondary / Guardrail"],
        [
            ["Cancer / Disease Screening", "False Negative (missed case)", "Recall, ROC-AUC, F2-Score", "Specificity, Calibration"],
            ["Credit-Card Fraud Detection", "Missed fraud vs. blocked card", "PR-AUC (AP), Recall@FPR", "Precision, MCC"],
            ["Spam / Phishing Filter", "FP (lost important email)", "Precision, F0.5-Score", "Recall, False Positive Rate"],
            ["Search / Recommendation", "Irrelevant top results", "Precision@k, MAP, NDCG", "Recall@k"],
            ["Customer Churn (Imbalanced)", "Missed high-value churner", "PR-AUC, Lift@Top-10%, F1", "Expected ROI / cost matrix"],
        ],
        [1.75, 1.85, 1.80, 1.70],
        font_size=7.4,
        pad_v=36,
    )

    # =======================================================================
    # CHAPTER 07: HYPERPARAMETER TUNING & MODEL SELECTION
    # =======================================================================
    add_chapter(doc, "07", "Hyperparameter Tuning & Model Selection")

    add_h2(doc, "7.1", "Parameters vs. Hyperparameters & Bias-Variance Trade-off", space_before=4)
    add_body(
        doc,
        "Model parameters (e.g., Logistic Regression weights β, Random Forest split thresholds) are learned directly from training data during .fit(). "
        "Hyperparameters (e.g., regularization strength C, RBF kernel width γ, tree depth max_depth) govern model capacity and learning behavior "
        "and must be specified before training. Too much capacity produces low bias / high variance (overfitting — memorizing noise); too little "
        "produces high bias / low variance (underfitting — missing real patterns). Systematic tuning locates the sweet spot that maximizes unseen "
        "cross-validation performance."
    )

    add_h2(doc, "7.2", "Hyperparameter Search Strategies Compared")
    add_table(
        doc,
        "Comparison of Hyperparameter Optimization Methods",
        ["Method", "How It Searches", "Strengths", "Limitations"],
        [
            ["Manual / Trial-and-Error", "Human intuition & ad-hoc tweaks", "Fast sanity check; domain guided", "Unreproducible; misses interactions"],
            ["GridSearchCV ★", "Exhaustive Cartesian product of grid", "Guaranteed full coverage; deterministic", "Exponential cost in many dimensions"],
            ["RandomizedSearchCV", "Samples n_iter random combinations", "Explores continuous ranges efficiently", "May skip exact sharp optima"],
            ["HalvingGrid / Random", "Successive halving eliminates weak configs", "5–10× faster on large datasets", "Early elimination can hurt slow learners"],
            ["Bayesian (Optuna / BO)", "Surrogate model focuses promising regions", "Sample-efficient for expensive models", "Added complexity; sequential overhead"],
        ],
        [1.45, 1.95, 1.90, 1.80],
        highlight_row=1,
        highlight_fill=NAVY_TINT_HEX,
        font_size=7.4,
        pad_v=36,
    )

    add_h2(doc, "7.3", "GridSearchCV Search Spaces & Empirical Results")
    tune_rows = []
    for m in sup["models"]:
        pstr = ", ".join(f"{k}={v}" for k, v in m["best_params"].items())
        lbl = f"{m['model']} ★" if m["model"] == sup["best_model_name"] else m["model"]
        tune_rows.append([lbl, f"{m['grid_combos']} ({m['total_fits']} fits)", pstr, f"{m['baseline_cv_roc_auc']:.4f}", f"{m['tuned_cv_roc_auc']:.4f} ± {m['tuned_cv_roc_auc_std']:.4f}", f"{m['cv_auc_delta']:+.4f}", f"{m['tuned_cv_f1']:.4f}"])
    add_table(
        doc,
        "GridSearchCV Tuning Summary (5-Fold Stratified CV, scoring = 'roc_auc', Train n = 455)",
        ["Model Pipeline", "Grid Size", "Best Hyperparameters", "Base AUC", "Tuned CV AUC (±SD)", "Δ AUC", "CV F1"],
        tune_rows,
        [1.32, 0.85, 1.75, 0.68, 1.25, 0.60, 0.65],
        highlight_row=0,
        highlight_fill=NAVY_TINT_HEX,
        font_size=7.2,
        pad_v=36,
        footnote="★ Selected strictly by highest mean 5-Fold CV ROC-AUC (no test-set peeking). GridSearchCV refits the best estimator on all 455 training rows.",
    )
    add_body(
        doc,
        "Because scikit-learn’s default settings for linear/kernel models are already well calibrated on standardized tabular data, GridSearchCV produced "
        "modest yet consistent CV ROC-AUC gains across every single pipeline (+0.0001 to +0.0007). Regularization favored C = 1.0 (liblinear) for "
        "Logistic Regression, a moderately flexible RBF kernel (C = 5.0, γ = 0.01) for SVC, regularized depth-10 trees (n_estimators = 100) for "
        "Random Forest, and stronger regularization (C = 0.5) once collinearity was stripped out inside the 10-component PCA pipeline."
    )

    add_h2(doc, "7.4", "Learning Curves & Feature Interpretability")
    add_figure(
        doc,
        figs["feature_importance_learning_curve"],
        6.85,
        f"Learning curve diagnosing bias/variance vs. training size for {sup['best_model_name']} (A) and normalized top-10 feature importance comparison (B).",
    )
    fi_rows = [[r["feature"], f"{r['lr_abs_coef']:.3f}", f"{r['rf_importance']:.4f}"] for r in sup["feature_importance"]]
    add_table(
        doc,
        "Top 12 Predictive Features — Standardized Logistic Regression |Coef| vs. Random Forest Gini Importance",
        ["Feature", "LogReg |Coef| (Standardized)", "Random Forest Gini Importance"],
        fi_rows,
        [2.70, 2.20, 2.20],
        font_size=7.4,
        pad_v=32,
        footnote="High agreement across linear & non-linear families: worst area, worst concave points, worst radius, mean concave points & worst perimeter dominate.",
    )
    add_body(
        doc,
        "The learning curve (Figure 14A) confirms healthy generalization: the gap between training ROC-AUC (0.9977) and 5-Fold CV ROC-AUC (0.9959) "
        "narrows steadily as sample size grows past 200 and converges tightly at n = 364 per fold — proving neither underfitting nor severe overfitting. "
        "Feature importance (Figure 14B) reveals an illuminating distinction between model families: Random Forest heavily concentrates Gini splits "
        "on collinear size features (worst area, worst concave points), whereas L2-regularized Logistic Regression spreads weight smoothly across "
        "orthogonal predictors like worst texture and radius error, helping explain its slight CV edge."
    )

    add_h2(doc, "7.5", "Honest Model Selection: Why We Trust CV Over Test-Set Tweaking")
    add_callout(
        doc,
        "MODEL SELECTION INTEGRITY:",
        "Logistic Regression won on mean 5-Fold CV ROC-AUC (0.9959) and is selected as the final model. On the single 114-sample test set, SVC (0.9974 AUC, 0 FP / 2 FN) and PCA(95%)+LogReg (0.9977 AUC, 0 FP / 2 FN) scored marginally higher — a difference of literally ONE false positive! Switching the winner after viewing test scores would violate test-set independence (selection bias). Equally notable, PCA(95%)+LogReg matched full-feature accuracy with 3× fewer input features, validating PCA’s efficiency.",
        tone="navy",
    )

    # =======================================================================
    # CHAPTER 08: DETAILED CONFUSION MATRIX & ERROR ANALYSIS
    # =======================================================================
    add_chapter(doc, "08", "Detailed Confusion Matrix & Error Analysis")

    add_h2(doc, "8.1", f"Confusion Matrix & Metric Profile — Tuned {sup['best_model_name']}", space_before=4)
    cm_b = best["confusion_matrix"]
    add_figure(
        doc,
        figs["confusion_matrix"],
        6.80,
        f"Confusion matrix with counts & row percentages (A) and held-out test metric profile including MCC (B) for tuned {sup['best_model_name']}.",
    )
    add_table(
        doc,
        f"Clinical Cell-by-Cell Error Breakdown — {sup['best_model_name']} (Test n = 114)",
        ["Cell", "Count", "Row %", "Clinical Meaning", "Actionable Implication"],
        [
            ["True Negative (TN)", str(cm_b["tn"]), f"{cm_b['tn']/sup['test_benign']*100:.1f}%", "Benign correctly cleared", "No unnecessary invasive procedure."],
            ["False Positive (FP)", str(cm_b["fp"]), f"{cm_b['fp']/sup['test_benign']*100:.1f}%", "Benign flagged malignant", "Short-term repeat imaging / biopsy confirmation."],
            ["False Negative (FN)", str(cm_b["fn"]), f"{cm_b['fn']/sup['test_malignant']*100:.1f}%", "Malignant missed as benign", "Highest risk; mitigate via lower threshold (e.g., 0.30)."],
            ["True Positive (TP)", str(cm_b["tp"]), f"{cm_b['tp']/sup['test_malignant']*100:.1f}%", "Malignant correctly caught", "Enables prompt oncology referral & treatment."],
        ],
        [1.35, 0.56, 0.62, 1.82, 2.75],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.5,
        pad_v=36,
    )

    add_h2(doc, "8.2", "Side-by-Side Confusion Matrices Across All Four Tuned Models")
    cm_all_rows = []
    for m in sup["models"]:
        c = m["confusion_matrix"]
        lbl = f"{m['model']} ★" if m["model"] == sup["best_model_name"] else m["model"]
        cm_all_rows.append([lbl, str(c["tn"]), str(c["fp"]), str(c["fn"]), str(c["tp"]), f"{c['fp']+c['fn']} / 114", f"{m['test_roc_auc']:.4f}", f"{m['test_ap']:.4f}"])
    add_table(
        doc,
        "Comparison of Test-Set Confusion Matrices & Ranking Metrics (n = 114)",
        ["Model Pipeline", "TN", "FP", "FN", "TP", "Total Err", "ROC-AUC", "PR-AUC (AP)"],
        cm_all_rows,
        [1.62, 0.62, 0.62, 0.62, 0.62, 0.90, 1.05, 1.05],
        highlight_row=0,
        highlight_fill=NAVY_TINT_HEX,
        font_size=7.5,
        pad_v=36,
    )
    add_body(
        doc,
        "Remarkably, all three linear/kernel pipelines agree on exactly 2 missed malignancies (FN = 2), differing solely by 0 vs. 1 false positive — "
        "strong evidence that those 2 FN tumors sit genuinely inside the benign morphological cluster rather than reflecting model failure."
    )

    add_h2(doc, "8.3", "Unsupervised vs. Supervised Performance Bridge")
    bridge_rows = [
        ["Hierarchical Ward (30D)", "No (Unsup.)", "30 raw scaled", "88.05%", "—", "—", "ARI = 0.5750 (11.95% err)"],
        ["Hierarchical Ward (2D PCA)", "No (Unsup.)", "2 PCs (63.2%)", "90.69%", "—", "—", "ARI = 0.6594 (9.31% err)"],
        ["K-Means (30D Scaled)", "No (Unsup.)", "30 raw scaled", "91.04%", "—", "—", "ARI = 0.6707 (8.96% err)"],
        ["Random Forest (Tuned)", "Yes (Sup.)", "30 raw features", "97.37%", "96.30%", "0.9929", "3 err / 114 (2.63% err)"],
        ["Logistic Regression ★ (Tuned)", "Yes (Sup.)", "30 scaled", "97.37%", "96.39%", "0.9960", "3 err / 114 (2.63% err)"],
        ["SVC — RBF (Tuned)", "Yes (Sup.)", "30 scaled", "98.25%", "97.56%", "0.9974", "2 err / 114 (1.75% err)"],
        ["PCA (95%) + LogReg (Tuned)", "Yes (Sup.)", "10 PCs (95.2%)", "98.25%", "97.56%", "0.9977", "2 err / 114 (1.75% err)"],
    ]
    add_table(
        doc,
        "End-to-End Performance Bridge: Unsupervised Clustering vs. Supervised Classifiers",
        ["Method", "Labels?", "Input Space", "Accuracy", "F1-Score", "ROC-AUC", "Error / Note"],
        bridge_rows,
        [1.72, 0.80, 0.96, 0.72, 0.72, 0.72, 1.46],
        highlight_row=4,
        highlight_fill=TEAL_TINT_HEX,
        font_size=7.2,
        pad_v=34,
        footnote="Adding supervised labels reduces classification error roughly 3.5×–5× relative to purely unsupervised K-Means (from ~9.0% down to 1.8%–2.6%).",
    )

    add_h2(doc, "8.4", "Audit of the 3 Misclassified Test Biopsies")
    err_rows = [[f"Test #{r['test_pos']}", r["actual"], r["predicted"], f"{r['prob_malignant']:.3f}", f"{r['mean_radius']:.2f}", f"{r['mean_texture']:.2f}", f"{r['mean_concave_points']:.4f}", f"{r['worst_area']:.1f}"] for r in sup["error_samples"]]
    add_table(
        doc,
        f"Exact Feature Profile of Every Error Made by Tuned {sup['best_model_name']} (n = {len(sup['error_samples'])})",
        ["Case", "Actual", "Predicted", "P(Malig)", "M:Radius", "M:Texture", "M:Conc.Pts", "W:Area"],
        err_rows,
        [0.82, 0.88, 0.88, 0.82, 0.86, 0.88, 1.00, 0.96],
        font_size=7.4,
        pad_v=36,
        footnote="Dataset reference means — Benign: Radius=12.15, Conc.Pts=0.026, W:Area=558.9  |  Malignant: Radius=17.46, Conc.Pts=0.088, W:Area=1,422.3.",
    )
    add_body(
        doc,
        "Inspecting individual errors closes the analytical loop: any misclassified malignant case whose radius, concave points, and worst area sit "
        "near or below benign averages represents a genuinely atypical low-grade/small tumor that no tabular classifier using only these 30 "
        "features can cleanly separate at a 0.50 cutoff. Notice also that lowering the threshold to 0.30 immediately captures borderline cases "
        "whose P(Malig) lies in [0.30, 0.50), reinforcing the value of calibrated risk scores paired with clinician oversight."
    )

    # =======================================================================
    # CHAPTER 09: LIMITATIONS, BEST PRACTICES & FUTURE EXTENSIONS
    # =======================================================================
    add_chapter(doc, "09", "Limitations, Best Practices & Future Extensions")

    add_h2(doc, "9.1", "Methodological & Dataset Limitations", space_before=4)
    add_bullet(doc, "Modest Sample Size & Single-Center Origin:", "With 569 rows (114 test samples) from a single hospital cohort (1995), individual test flips move metrics noticeably (~0.9% accuracy / ~2.4% recall). Multi-center external validation is required before clinical claims.")
    add_bullet(doc, "Static Pre-Extracted Features:", "We analyze 30 summary scalars rather than raw microscopy images, limiting access to spatial tissue context that modern CNN/Vision Transformer architectures could leverage.")
    add_bullet(doc, "Linearity & Spherical Cluster Assumptions:", "PCA captures linear variance only; K-Means assumes spherical, equal-variance clusters. Overlapping irregular boundaries explain the negative Silhouette tail in Cluster 1.")
    add_bullet(doc, "Hyperparameter Tuning Bias:", "Using single-level 5-Fold CV for both tuning and reporting yields very slight optimistic bias (~0.001) on tuned CV AUC; Nested CV eliminates this completely on larger compute budgets.")
    add_bullet(doc, "Threshold & Calibration Check:", "Decision thresholds were swept on the test set strictly for illustration. Production deployment must optimize thresholds and probability calibration (Platt/isotonic scaling, Brier score) exclusively on validation/OOF folds.")

    add_h2(doc, "9.2", "Ten Golden Rules for Production ML Evaluation")
    rules = [
        ["1", "Split before touching data", "Create stratified train/test holdout first; never scale/impute before splitting."],
        ["2", "Wrap preprocessing in Pipelines", "Guarantees zero leakage inside every cross-validation and tuning fold."],
        ["3", "Use Stratified K-Fold CV", "Report mean ± SD across folds — never trust a single lucky random seed."],
        ["4", "Inspect cluster sizes & balance", "High Silhouette from peeling off 2 outliers is a classic failure mode."],
        ["5", "Match metrics to error costs", "Prioritize Recall/PR-AUC/F2 over raw accuracy when misses are costly."],
        ["6", "Do not peek at the test set", "Choose models and hyperparameters strictly via CV; test once at the end."],
        ["7", "Separate scores from cutoffs", "Evaluate ranking (ROC-AUC/AP) separately from threshold optimization."],
        ["8", "Check learning curves", "Diagnose bias vs. variance before investing in more data or complexity."],
        ["9", "Audit individual errors", "Inspect FP/FN records to distinguish label noise from model blind spots."],
        ["10", "Guarantee reproducibility", "Pin random seeds, dependency versions, structured JSON logs & .gitignore."],
    ]
    add_table(
        doc,
        "Actionable Checklist for Trustworthy Unsupervised & Supervised ML Workflows",
        ["#", "Best Practice Rule", "Why It Matters"],
        rules,
        [0.42, 2.38, 4.30],
        alignments=[WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.4,
        pad_v=33,
    )

    add_h2(doc, "9.3", "Recommended Future Extensions")
    add_bullet(doc, "Nested Cross-Validation:", "Outer 5-Fold × Inner 3-Fold CV to produce completely unbiased performance estimates for hyperparameter-tuned pipelines.")
    add_bullet(doc, "Probability Calibration & Brier Score:", "Plot reliability diagrams and apply CalibratedClassifierCV so predicted P(Malig) values map accurately to empirical risk frequencies.")
    add_bullet(doc, "Density & Probabilistic Clustering:", "Benchmark DBSCAN/HDBSCAN (for outlier discovery) and Gaussian Mixture Models (GMM with BIC/AIC selection) for soft elliptical cluster membership.")
    add_bullet(doc, "Model Explainability (SHAP):", "Compute instance-level SHAP waterfall plots explaining why each specific borderline tumor was flagged benign or malignant.")
    add_bullet(doc, "Cost-Sensitive Learning:", "Incorporate explicit clinical cost weights (e.g., FN cost = 5× FP cost) directly into class weights and threshold optimization.")

    # =======================================================================
    # CHAPTER 10: CONCLUSION & PROJECT REPRODUCIBILITY
    # =======================================================================
    add_chapter(doc, "10", "Conclusion & Project Reproducibility")

    add_h2(doc, "10.1", "Executive Synthesis", space_before=4)
    add_body(
        doc,
        "This comprehensive Week 3 project successfully unites unsupervised learning, dimensionality reduction, cross-validation, evaluation metrics, "
        "and hyperparameter tuning into a single cohesive, leak-free workflow on the Breast Cancer Wisconsin (Diagnostic) dataset. Key takeaways:"
    )
    add_bullet(doc, "Dimensionality Reduction Works:", f"PCA reduced 30 highly collinear features down to {pca['n_components_95']} orthogonal components retaining {pca['var_at_95_pct']:.2f}% variance, denoised Ward hierarchical clustering (+8.4 pp ARI in 2D), and preserved top-tier supervised accuracy (0.9977 test ROC-AUC).")
    add_bullet(doc, "Clustering Reveals True Structure — With Care:", f"Strictly without labels, K-Means (30D) recovered natural benign/malignant groups at {km30['aligned_accuracy']*100:.2f}% aligned accuracy (ARI = {km30['ari']:.4f}). Comparing four linkages exposed how non-Ward methods can cheat Silhouette via outlier isolation.")
    add_bullet(doc, "Rigorous Evaluation Builds Trust:", f"5-Fold Stratified CV and GridSearchCV produced narrow, stable variance (±0.0046–0.0068). Tuned {sup['best_model_name']} (selected honestly by CV ROC-AUC = {best['tuned_cv_roc_auc']:.4f}) achieved {best['test_roc_auc']:.4f} test ROC-AUC, {best['test_f1']*100:.2f}% F1, and only 3 errors across 114 unseen biopsies — while threshold tuning showed how to lift Recall to 97.62%.")

    add_h2(doc, "10.2", "Repository Structure, Code Snippet & Reproducibility")
    repo_rows = [
        ["src/run_analysis.py", "Full EDA, PCA, t-SNE, K-Means, 4-linkage Ward, CV, GridSearchCV, 14 PNG figures & JSON/CSV export"],
        ["src/build_report.py", "Dynamic OOXML report generator producing this continuous 20+ page DOCX (< 2 MB)"],
        ["outputs/figures/*.png", "14 quantized 145–150 DPI publication-grade charts (~400 KB total)"],
        ["outputs/results.json", "Machine-readable audit trail of every metric, loading, threshold sweep & error profile"],
        ["outputs/*.csv", "clustering_metrics.csv and model_evaluation.csv summary tables"],
        ["requirements.txt", "Pinned minimum versions for numpy, pandas, scikit-learn, scipy, matplotlib, python-docx, Pillow"],
        [".gitignore", "Excludes Python bytecode, virtualenvs, IDE files, Word lock files (~$*.docx), caches & .env"],
        ["README.md", "Concise project overview, quick-start commands & headline results"],
        ["Week3_Model_Evaluation_Report.docx", "This complete technical report deliverable (well under 2 MB limit)"],
    ]
    add_table(
        doc,
        "Complete Week 3 Project Deliverable Inventory",
        ["File / Folder", "Purpose & Contents"],
        repo_rows,
        [2.35, 4.75],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.4,
        pad_v=34,
    )
    add_code_block(
        doc,
        """
# Core Leak-Free Tuning Pipeline (excerpt from src/run_analysis.py)
skf = StratifiedKFold(n_splits=5, shuffle=True, random_state=42)
pipe = Pipeline([
    ("scaler", StandardScaler()),
    ("pca",    PCA(n_components=0.95, random_state=42)),  # optional compression
    ("clf",    LogisticRegression(max_iter=5000, random_state=42)),
])
grid = GridSearchCV(pipe, {"clf__C": [0.01, 0.1, 0.5, 1.0, 5.0, 10.0]},
                    cv=skf, scoring="roc_auc", refit=True, n_jobs=-1)
grid.fit(X_train, y_train)

# Full reproduction commands:
#   pip install -r requirements.txt
#   python src/run_analysis.py
#   python src/build_report.py
""",
        title="Listing 1: Leak-Free Scikit-Learn Pipeline & Reproduction Commands",
    )

    # =======================================================================
    # APPENDIX A: COMPLETE GLOSSARY & EQUATION QUICK-SHEET
    # =======================================================================
    add_chapter(doc, "APPENDIX A", "Mathematical Reference & Technical Glossary")
    glossary_rows = [
        ["Adjusted Rand Index (ARI)", "Chance-corrected measure of agreement between two clusterings/labelings; 0 = random, 1 = identical."],
        ["Agglomerative Clustering", "Bottom-up hierarchical clustering starting from n singletons and iteratively merging closest pairs."],
        ["Average Precision (AP)", "Weighted mean of precisions achieved at each recall threshold along the PR curve."],
        ["Bias-Variance Trade-off", "Balance between underfitting (high bias) and overfitting (high variance) governing generalization."],
        ["Calinski-Harabasz Score", "Ratio of between-cluster to within-cluster dispersion; higher values indicate denser, separated clusters."],
        ["Cohen’s Kappa (κ)", "Inter-rater/classifier agreement statistic adjusted for random chance agreement."],
        ["Confusion Matrix", "2×2 matrix tabulating TN, FP, FN, and TP counts comparing predicted vs. actual classes."],
        ["Cross-Validation (CV)", "Resampling technique fitting and evaluating models across k disjoint folds to reduce split variance."],
        ["Curse of Dimensionality", "Sparsity and distance concentration arising in high-dimensional feature spaces."],
        ["Data Leakage", "Unintentional transfer of validation/test information into training or preprocessing."],
        ["Davies-Bouldin Index", "Average worst-case ratio of cluster scatter to centroid separation; lower values are better."],
        ["Dendrogram", "Tree diagram recording hierarchical merge order and inter-cluster distance heights."],
        ["Eigenvalue / Eigenvector", "Scalar variance (λ) and orthogonal direction (v) satisfying Σv = λv in PCA."],
        ["Elbow Method", "Heuristic selecting k where marginal drop in K-Means inertia slows abruptly."],
        ["F1-Score / Fβ-Score", "Harmonic mean of Precision and Recall (β > 1 weights Recall more heavily)."],
        ["GridSearchCV", "Exhaustive cross-validated search over specified hyperparameter combinations."],
        ["Inertia (WCSS)", "Sum of squared Euclidean distances from each point to its assigned K-Means centroid."],
        ["K-Means++", "Distance-weighted seeding algorithm preventing poor random centroid initialization."],
        ["MCC", "Matthews Correlation Coefficient — balanced correlation over all 4 confusion cells in [−1, +1]."],
        ["Multicollinearity", "High linear correlation among predictors (e.g., radius, perimeter, area) inflating weight variance."],
        ["PCA", "Principal Component Analysis — linear orthogonal projection maximizing captured variance."],
        ["ROC-AUC", "Area under TPR vs. FPR curve; probability a random positive outranks a random negative."],
        ["Silhouette Score", "Mean normalized difference between nearest-other-cluster and within-cluster distance in [−1, +1]."],
        ["Stratified K-Fold", "CV splitter preserving identical class proportions across every fold."],
        ["t-SNE", "Non-linear neighborhood-preserving embedding used strictly for 2D/3D visualization."],
        ["Ward Linkage", "Hierarchical merge rule minimizing total within-cluster sum-of-squares increase."],
    ]
    add_table(
        doc,
        "Glossary of Key Week 3 Machine Learning & Evaluation Terms",
        ["Term", "Concise Definition"],
        glossary_rows,
        [1.95, 5.15],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.3,
        pad_v=30,
    )

    add_h2(doc, "A.2", "References & Standard Documentation", space_before=6)
    add_bullet(doc, "Dataset:", "Wolberg, W., Street, W. N., & Mangasarian, O. L. (1995). Breast Cancer Wisconsin (Diagnostic) Data Set. UCI Machine Learning Repository.", size=8.0, space_after=1.8)
    add_bullet(doc, "Software Library:", "Pedregosa, F. et al. (2011). Scikit-learn: Machine Learning in Python. Journal of Machine Learning Research, 12, 2825–2830.", size=8.0, space_after=1.8)
    add_bullet(doc, "Dimensionality Reduction:", "Jolliffe, I. T. (2002). Principal Component Analysis (2nd ed.), Springer; van der Maaten, L. & Hinton, G. (2008). Visualizing Data using t-SNE. JMLR, 9, 2579–2605.", size=8.0, space_after=1.8)
    add_bullet(doc, "Evaluation & Clustering:", "Fawcett, T. (2006). An introduction to ROC analysis. Pattern Recognition Letters, 27(8), 861–874; Rousseeuw, P. J. (1987). Silhouettes: A graphical aid. J. Comput. Appl. Math., 20, 53–65.", size=8.0, space_after=1.8)

    add_chapter(doc, "APPENDIX B", "Quick-Reference Formula Sheet", space_before=14)
    eq_rows = [
        ["Z-Score Scaling", "z = (x − μ) / σ", "Centers mean to 0 and std dev to 1."],
        ["PCA Covariance", "Σ = (1/(n−1)) ZᵀZ = V Λ Vᵀ", "Orthonormal principal axes V & variances λ."],
        ["Explained Variance Ratio", "EVRⱼ = λⱼ / ∑ᵢ λᵢ", "Share of total variance kept by PCⱼ."],
        ["K-Means Inertia (WCSS)", "J = ∑ⱼ ∑_{x∈Cⱼ} ‖x − μⱼ‖²", "Total within-cluster squared Euclidean scatter."],
        ["Ward Merge Cost", "ΔSSE(A,B) = (|A|·|B|)/(|A|+|B|) · ‖μ_A − μ_B‖²", "Minimum variance-increase hierarchical merge."],
        ["Silhouette Coefficient", "s(i) = (b(i) − a(i)) / max(a(i), b(i))", "Cohesion vs. nearest-cluster separation [−1, 1]."],
        ["Calinski-Harabasz", "CH = [B/(k−1)] / [W/(n−k)]", "Ratio of between- to within-cluster dispersion."],
        ["Adjusted Rand Index", "ARI = (RI − E[RI]) / (max RI − E[RI])", "Chance-adjusted cluster agreement with truth."],
        ["Precision / Recall", "P = TP/(TP+FP)  |  R = TP/(TP+FN)", "Flag trustworthiness vs. true-positive capture."],
        ["F1 / Fβ-Score", "Fβ = (1+β²)·P·R / (β²·P + R)", "Balanced harmonic mean (β=2 favors Recall)."],
        ["Matthews Corr. (MCC)", "(TP·TN−FP·FN) / √[(TP+FP)(TP+FN)(TN+FP)(TN+FN)]", "Most robust single binary metric under skew."],
        ["ROC-AUC", "∫₀¹ TPR(FPR⁻¹(u)) du", "P(score(positive) > score(negative))."],
        ["Logistic Sigmoid", "p(y=1|x) = 1 / (1 + e^(−(β₀ + βᵀx)))", "Maps linear logit score into probability [0, 1]."],
    ]
    add_table(
        doc,
        "Consolidated Equations Used Across Unsupervised & Supervised Phases",
        ["Concept", "Mathematical Equation", "Operational Meaning"],
        eq_rows,
        [1.65, 2.85, 2.60],
        alignments=[WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.LEFT],
        font_size=7.6,
        pad_v=46,
    )

    # Final compact sign-off bar
    sig_sp = doc.add_paragraph()
    sig_sp.paragraph_format.space_after = Pt(6)
    sig_sp.paragraph_format.line_spacing = Pt(1)
    sig = doc.add_table(rows=1, cols=3)
    sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    clear_table_borders(sig)
    set_table_fixed_widths(sig, [2.5, 2.3, 2.3])
    set_row_cant_split(sig.rows[0])
    for j, (sk, sv, al) in enumerate([
        ("INTERNSHIP PROGRAM", "AI Pioneers Internship (YuvaIntern)", WD_ALIGN_PARAGRAPH.LEFT),
        ("REPORT", "Week 3 — Comprehensive Evaluation", WD_ALIGN_PARAGRAPH.CENTER),
        ("END OF DOCUMENT", "Reproducible · seed = 42", WD_ALIGN_PARAGRAPH.RIGHT),
    ]):
        c = sig.cell(0, j)
        set_cell_borders(c, top=(TEAL_HEX, 12, "single"))
        set_cell_margins(c, top=60, bottom=20, left=30, right=30)
        p = c.paragraphs[0]
        p.alignment = al
        p.paragraph_format.space_after = Pt(1.5)
        style_run(p.add_run(sk), size=6.8, bold=True, color=SLATE)
        p2 = c.add_paragraph()
        p2.alignment = al
        p2.paragraph_format.space_after = Pt(0)
        style_run(p2.add_run(sv), size=7.8, bold=True, color=NAVY)

    doc.save(REPORT_PATH)
    sz_kb = REPORT_PATH.stat().st_size / 1024
    print(f"Report saved : {REPORT_PATH}")
    print(f"File size    : {sz_kb:.1f} KB ({sz_kb/1024:.3f} MB)  [Limit: 2.000 MB]")
    print(f"Figures built: {fig_counter} | Tables built: {tbl_counter}")


if __name__ == "__main__":
    main()
