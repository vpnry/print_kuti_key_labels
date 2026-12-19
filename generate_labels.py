#!/usr/bin/env python3
"""Generate ready-to-print A4 and A5 2-sided Word (.docx) and PDF (.pdf) key-tag labels.

Reads label names from labels.txt (UTF-8, one label per non-empty line).
Designed for 50 x 20 mm plastic key ID tags:
  - Paper insert cut size: 33 x 20 mm
  - Visible window area:   30 x 14 mm

Outputs:
  - A4_nhan_chia_khoa_coc.docx / A4_nhan_chia_khoa_coc.pdf (5 x 10 = 50 cells/sheet)
  - A5_nhan_chia_khoa_coc.docx / A5_nhan_chia_khoa_coc.pdf (3 x 7  = 21 cells/sheet)

Run with:
    uv run --with python-docx --with reportlab python3 generate_labels.py
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Mm, Pt, RGBColor
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen import canvas

# ---------------------------------------------------------------------------
# Shared label settings
# ---------------------------------------------------------------------------
OUTPUT_DIR = Path(__file__).resolve().parent
LABELS_FILE = OUTPUT_DIR / "labels.txt"

TAG_SIZE_TEXT = "50 × 20 mm"
LABEL_WIDTH_MM = 33.0
LABEL_HEIGHT_MM = 20.0
WINDOW_WIDTH_MM = 30.0
WINDOW_HEIGHT_MM = 14.0
DOUBLE_SIDED = True  # Emit mirrored back page for long-edge duplex printing

FONT_REGULAR_PATH = "/System/Library/Fonts/Supplemental/Arial.ttf"
FONT_BOLD_PATH = "/System/Library/Fonts/Supplemental/Arial Bold.ttf"
FONT_NAME = "Arial"

DEFAULT_FONT_PT = 16.0
MIN_FONT_PT = 8.0


@dataclass(frozen=True)
class PaperProfile:
    name: str
    width_mm: float
    height_mm: float
    cols: int
    rows: int
    copies: int
    # DOCX layout
    docx_margins_mm: tuple[float, float, float, float]  # top, bottom, left, right
    docx_title_pt: float
    docx_subtitle_pt: float
    docx_cal_label_pt: float
    docx_cal_height_mm: float
    docx_gap_after_pt: float
    docx_footer_pt: float
    docx_front_title: str
    docx_back_title: str
    docx_front_subtitle: str
    docx_back_subtitle: str
    docx_cal_label: str
    # PDF layout
    pdf_margin_x_mm: float
    pdf_title_y_mm: float
    pdf_title_pt: float
    pdf_sub1_y_mm: float
    pdf_sub2_y_mm: float
    pdf_sub_pt: float
    pdf_ruler_y_mm: float
    pdf_ruler_title_offset_mm: float
    pdf_badge_y_mm: float
    pdf_badge_h_mm: float
    pdf_divider_y_mm: float
    pdf_crosshair_x_mm: float
    pdf_crosshair_y_mm: float
    pdf_grid_y_top_mm: float
    pdf_footer_y_mm: float
    pdf_footer_pt: float
    pdf_pagenum_y_mm: float
    pdf_pagenum_pt: float
    pdf_front_title: str
    pdf_back_title: str
    pdf_front_sub1: str
    pdf_front_sub2: str
    pdf_back_sub1: str
    pdf_back_sub2: str


A4_PROFILE = PaperProfile(
    name="A4",
    width_mm=210.0,
    height_mm=297.0,
    cols=5,
    rows=10,  # 165 x 200 mm grid (22.5 mm symmetric side margins)
    copies=3,  # 10 x 3 = 30 labels + 20 blank cells
    docx_margins_mm=(12.0, 12.0, 15.0, 15.0),
    docx_title_pt=11.0,
    docx_subtitle_pt=7.8,
    docx_cal_label_pt=7.5,
    docx_cal_height_mm=4.0,
    docx_gap_after_pt=4.0,
    docx_footer_pt=7.6,
    docx_front_title="NHÃN TÊN CHÌA KHÓA CỐC (33 × 20 mm) — MẶT TRƯỚC",
    docx_back_title="NHÃN TÊN CHÌA KHÓA CỐC (33 × 20 mm) — MẶT SAU",
    docx_front_subtitle=(
        "Thẻ 50×20 mm • Giấy cắt: 33×20 mm • Hiển thị: 30×14 mm • In 2 mặt (Lật cạnh dài) tỷ lệ 100%"
    ),
    docx_back_subtitle=(
        "Đã đảo cột (trái ↔ phải) khớp Mặt trước • In 2 mặt (Lật cạnh dài / Long Edge) • Cắt từ Mặt trước"
    ),
    docx_cal_label="Thước kiểm chuẩn 50 mm (5 ô × 10 mm = 5 cm — dùng thước thật kiểm tra tỷ lệ in 100%)",
    pdf_margin_x_mm=20.0,
    pdf_title_y_mm=280.0,
    pdf_title_pt=11.0,
    pdf_sub1_y_mm=274.5,
    pdf_sub2_y_mm=270.3,
    pdf_sub_pt=7.8,
    pdf_ruler_y_mm=272.0,
    pdf_ruler_title_offset_mm=9.6,
    pdf_badge_y_mm=270.0,
    pdf_badge_h_mm=12.0,
    pdf_divider_y_mm=264.0,
    pdf_crosshair_x_mm=14.0,
    pdf_crosshair_y_mm=255.0,
    pdf_grid_y_top_mm=248.0,  # bottom at 48.0 mm
    pdf_footer_y_mm=24.0,
    pdf_footer_pt=7.8,
    pdf_pagenum_y_mm=17.0,
    pdf_pagenum_pt=7.0,
    pdf_front_title="NHÃN CHÌA KHÓA CỐC (33 × 20 mm) — MẶT TRƯỚC",
    pdf_back_title="NHÃN CHÌA KHÓA CỐC (33 × 20 mm) — MẶT SAU",
    pdf_front_sub1="Thẻ 50 × 20 mm • Giấy cắt: 33 × 20 mm • Vùng hiển thị: 30 × 14 mm",
    pdf_front_sub2="In 2 mặt (Lật cạnh dài / Long-Edge) tỷ lệ 100% • Cắt từ Mặt trước theo nét đứt",
    pdf_back_sub1="Đã tự động đảo cột (trái ↔ phải) để khớp chính xác với Mặt trước khi in 2 mặt",
    pdf_back_sub2="Không in đường cắt để tránh vết lệch • Soi 2 dấu căn góc trên lên đèn để kiểm tra độ trùng khít",
)

A5_PROFILE = PaperProfile(
    name="A5",
    width_mm=148.0,
    height_mm=210.0,
    cols=3,
    rows=7,  # 99 x 140 mm grid (24.5 mm symmetric side margins)
    copies=2,  # 10 x 2 = 20 labels + 1 blank cell
    docx_margins_mm=(8.0, 8.0, 10.0, 10.0),
    docx_title_pt=9.5,
    docx_subtitle_pt=6.8,
    docx_cal_label_pt=6.8,
    docx_cal_height_mm=3.5,
    docx_gap_after_pt=3.0,
    docx_footer_pt=6.8,
    docx_front_title="NHÃN CHÌA KHÓA CỐC (33 × 20 mm) — MẶT TRƯỚC",
    docx_back_title="NHÃN CHÌA KHÓA CỐC (33 × 20 mm) — MẶT SAU",
    docx_front_subtitle="Thẻ 50×20 • Giấy cắt: 33×20 • Hiển thị: 30×14 mm • In 2 mặt (Lật cạnh dài) 100%",
    docx_back_subtitle="Đã đảo cột khớp Mặt trước • In 2 mặt (Lật cạnh dài) • Cắt từ Mặt trước",
    docx_cal_label="Thước kiểm chuẩn 50 mm (5 ô × 10 mm = 5 cm — kiểm tra tỷ lệ in 100%)",
    pdf_margin_x_mm=12.0,
    pdf_title_y_mm=196.0,
    pdf_title_pt=9.2,
    pdf_sub1_y_mm=191.2,
    pdf_sub2_y_mm=187.5,
    pdf_sub_pt=6.5,
    pdf_ruler_y_mm=188.5,
    pdf_ruler_title_offset_mm=9.0,
    pdf_badge_y_mm=187.0,
    pdf_badge_h_mm=11.0,
    pdf_divider_y_mm=181.5,
    pdf_crosshair_x_mm=11.0,
    pdf_crosshair_y_mm=174.0,
    pdf_grid_y_top_mm=166.0,  # bottom at 26.0 mm
    pdf_footer_y_mm=13.5,
    pdf_footer_pt=6.8,
    pdf_pagenum_y_mm=8.5,
    pdf_pagenum_pt=6.5,
    pdf_front_title="NHÃN CỐC (33×20 mm) — MẶT TRƯỚC",
    pdf_back_title="NHÃN CỐC (33×20 mm) — MẶT SAU",
    pdf_front_sub1="Thẻ 50×20 • Cắt: 33×20 • Hiển thị: 30×14 mm",
    pdf_front_sub2="In 2 mặt (Lật cạnh dài) 100% • Cắt mặt trước",
    pdf_back_sub1="Đã đảo cột khớp Mặt trước khi in 2 mặt",
    pdf_back_sub2="Không in nét cắt • Soi 2 dấu góc lên đèn",
)

PROFILES: tuple[PaperProfile, ...] = (A4_PROFILE, A5_PROFILE)

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------


def mm_to_dxa(val_mm: float) -> int:
    """Convert millimetres to OOXML twips (dxa)."""
    return round(val_mm / 25.4 * 1440)


def fmt_mm(val: float) -> str:
    return str(int(val)) if val == int(val) else f"{val:.1f}"


def load_labels(path: Path) -> list[str]:
    """Read non-empty UTF-8 label lines from labels.txt."""
    if not path.is_file():
        raise FileNotFoundError(f"Không tìm thấy file danh sách nhãn: {path}")
    labels = [line.strip() for line in path.read_text(encoding="utf-8").splitlines() if line.strip()]
    if not labels:
        raise ValueError(f"File {path} đang trống — hãy thêm ít nhất 1 tên nhãn.")
    return labels


def paginate_labels(raw_labels: list[str], copies: int, per_page: int) -> tuple[list[list[str]], int, int]:
    """Repeat raw_labels by copies and split into full grid pages."""
    all_cells = raw_labels * copies
    total_filled = len(all_cells)
    pages: list[list[str]] = []
    for start in range(0, total_filled, per_page):
        chunk = all_cells[start : start + per_page]
        if len(chunk) < per_page:
            chunk = chunk + [""] * (per_page - len(chunk))
        pages.append(chunk)
    total_blank = len(pages) * per_page - total_filled
    return pages, total_filled, total_blank


def mirror_page_rows(page_labels: list[str], cols: int, rows: int) -> list[str]:
    """Reverse each row left-to-right for long-edge (vertical axis) duplex printing."""
    mirrored: list[str] = []
    for r_idx in range(rows):
        row = page_labels[r_idx * cols : (r_idx + 1) * cols]
        mirrored.extend(row[::-1])
    return mirrored


def choose_docx_font_pt(text: str) -> float:
    n = len(text)
    if n <= 6:
        return 16.0
    if n <= 10:
        return 12.0
    return 10.0


def choose_pdf_font_pt(text: str, safe_w_pt: float) -> float:
    size = DEFAULT_FONT_PT
    width = pdfmetrics.stringWidth(text, "ArialBold", size)
    if width > safe_w_pt and width > 0:
        size = max(MIN_FONT_PT, size * safe_w_pt / width)
    return size


def set_run_font(
    run,
    size_pt: float,
    bold: bool = False,
    color_rgb: tuple[int, int, int] = (0x11, 0x11, 0x11),
    font_name: str = FONT_NAME,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.font.color.rgb = RGBColor(*color_rgb)
    r_pr = run._r.get_or_add_rPr()
    r_fonts = r_pr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        r_pr.insert(0, r_fonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        r_fonts.set(qn(attr), font_name)


def configure_fixed_table(
    table,
    col_widths_mm: list[float],
    row_height_mm: float,
    border_val: str = "dashed",
    border_sz: int = 4,
    border_color: str = "AAAAAA",
    cell_margins_mm: tuple[float, float, float, float] = (3.0, 3.0, 2.0, 2.0),
) -> None:
    """Lock a python-docx table to exact mm dimensions (tblLayout=fixed)."""
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    col_dxa = [mm_to_dxa(w) for w in col_widths_mm]
    total_dxa = sum(col_dxa)
    row_dxa = mm_to_dxa(row_height_mm)
    m_top, m_bottom, m_left, m_right = (mm_to_dxa(m) for m in cell_margins_mm)

    tbl = table._tbl
    tbl_pr = tbl.tblPr

    for tag in ("w:tblW", "w:tblLayout", "w:tblBorders", "w:tblCellMar"):
        existing = tbl_pr.find(qn(tag))
        if existing is not None:
            tbl_pr.remove(existing)

    tbl_w = OxmlElement("w:tblW")
    tbl_w.set(qn("w:w"), str(total_dxa))
    tbl_w.set(qn("w:type"), "dxa")
    tbl_pr.append(tbl_w)

    tbl_layout = OxmlElement("w:tblLayout")
    tbl_layout.set(qn("w:type"), "fixed")
    tbl_pr.append(tbl_layout)

    color_attr = "auto" if border_val == "none" else border_color
    borders_xml = f"""
    <w:tblBorders {nsdecls("w")}>
      <w:top w:val="{border_val}" w:sz="{border_sz}" w:space="0" w:color="{color_attr}"/>
      <w:left w:val="{border_val}" w:sz="{border_sz}" w:space="0" w:color="{color_attr}"/>
      <w:bottom w:val="{border_val}" w:sz="{border_sz}" w:space="0" w:color="{color_attr}"/>
      <w:right w:val="{border_val}" w:sz="{border_sz}" w:space="0" w:color="{color_attr}"/>
      <w:insideH w:val="{border_val}" w:sz="{border_sz}" w:space="0" w:color="{color_attr}"/>
      <w:insideV w:val="{border_val}" w:sz="{border_sz}" w:space="0" w:color="{color_attr}"/>
    </w:tblBorders>
    """
    tbl_pr.append(parse_xml(borders_xml))

    cell_mar_xml = f"""
    <w:tblCellMar {nsdecls("w")}>
      <w:top w:w="{m_top}" w:type="dxa"/>
      <w:left w:w="{m_left}" w:type="dxa"/>
      <w:bottom w:w="{m_bottom}" w:type="dxa"/>
      <w:right w:w="{m_right}" w:type="dxa"/>
    </w:tblCellMar>
    """
    tbl_pr.append(parse_xml(cell_mar_xml))

    old_grid = tbl.find(qn("w:tblGrid"))
    if old_grid is not None:
        tbl.remove(old_grid)
    new_grid = OxmlElement("w:tblGrid")
    for w in col_dxa:
        gc = OxmlElement("w:gridCol")
        gc.set(qn("w:w"), str(w))
        new_grid.append(gc)
    tbl_pr.addnext(new_grid)

    for row in table.rows:
        tr_pr = row._tr.get_or_add_trPr()
        for tag in ("w:trHeight", "w:cantSplit"):
            existing = tr_pr.find(qn(tag))
            if existing is not None:
                tr_pr.remove(existing)
        tr_h = OxmlElement("w:trHeight")
        tr_h.set(qn("w:val"), str(row_dxa))
        tr_h.set(qn("w:hRule"), "exact")
        tr_pr.append(tr_h)
        tr_pr.append(OxmlElement("w:cantSplit"))

        for c_idx, cell in enumerate(row.cells):
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            tc_pr = cell._tc.get_or_add_tcPr()
            for tag in ("w:tcW", "w:tcMar"):
                existing = tc_pr.find(qn(tag))
                if existing is not None:
                    tc_pr.remove(existing)
            tc_w = OxmlElement("w:tcW")
            tc_w.set(qn("w:w"), str(col_dxa[c_idx]))
            tc_w.set(qn("w:type"), "dxa")
            tc_pr.append(tc_w)
            tc_mar = parse_xml(
                f"""
                <w:tcMar {nsdecls("w")}>
                  <w:top w:w="{m_top}" w:type="dxa"/>
                  <w:left w:w="{m_left}" w:type="dxa"/>
                  <w:bottom w:w="{m_bottom}" w:type="dxa"/>
                  <w:right w:w="{m_right}" w:type="dxa"/>
                </w:tcMar>
                """
            )
            tc_pr.append(tc_mar)


def set_cell_shading(cell, fill_hex: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    existing = tc_pr.find(qn("w:shd"))
    if existing is not None:
        tc_pr.remove(existing)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{fill_hex}"/>')
    tc_pr.append(shd)


def add_calibration_table(
    doc: Document,
    segments: int,
    height_mm: float,
    label_text: str,
    label_pt: float,
) -> None:
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1.5)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(label_text)
    set_run_font(r, label_pt, bold=False, color_rgb=(0x55, 0x55, 0x55))

    tbl = doc.add_table(rows=1, cols=segments)
    configure_fixed_table(
        tbl,
        col_widths_mm=[10.0] * segments,
        row_height_mm=height_mm,
        border_val="single",
        border_sz=4,
        border_color="444444",
        cell_margins_mm=(0.0, 0.0, 0.2, 0.2),
    )
    for idx, cell in enumerate(tbl.rows[0].cells):
        fill = "D9D9D9" if idx % 2 == 0 else "FFFFFF"
        set_cell_shading(cell, fill)
        cp = cell.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(0)
        cp.paragraph_format.space_after = Pt(0)
        cp.paragraph_format.line_spacing = 1.0
        cr = cp.add_run(f"{(idx + 1) * 10}")
        set_run_font(cr, 5.8, bold=False, color_rgb=(0x33, 0x33, 0x33))


# ---------------------------------------------------------------------------
# DOCX Builder
# ---------------------------------------------------------------------------


def build_docx(
    output_path: Path,
    profile: PaperProfile,
    pages: list[list[str]],
    raw_count: int,
    total_filled: int,
    total_blank: int,
) -> None:
    doc = Document()

    m_top, m_bottom, m_left, m_right = profile.docx_margins_mm
    section = doc.sections[0]
    section.page_width = Mm(profile.width_mm)
    section.page_height = Mm(profile.height_mm)
    section.top_margin = Mm(m_top)
    section.bottom_margin = Mm(m_bottom)
    section.left_margin = Mm(m_left)
    section.right_margin = Mm(m_right)
    section.header_distance = Mm(4)
    section.footer_distance = Mm(4)

    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(9)

    summary_text = (
        f"labels.txt ({raw_count} tên × {profile.copies} bộ = {total_filled} nhãn + {total_blank} ô trống)"
    )

    page_specs: list[tuple[list[str], bool, int]] = []
    for sheet_idx, page_labels in enumerate(pages):
        page_specs.append((page_labels, True, sheet_idx))
        if DOUBLE_SIDED:
            page_specs.append((mirror_page_rows(page_labels, profile.cols, profile.rows), False, sheet_idx))

    for out_idx, (grid_labels, is_front, sheet_idx) in enumerate(page_specs):
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if out_idx > 0:
            p_title.paragraph_format.page_break_before = True
        p_title.paragraph_format.space_before = Pt(0)
        p_title.paragraph_format.space_after = Pt(1.5)
        p_title.paragraph_format.line_spacing = 1.05
        r_title = p_title.add_run(profile.docx_front_title if is_front else profile.docx_back_title)
        set_run_font(r_title, profile.docx_title_pt, bold=True, color_rgb=(0x11, 0x11, 0x11))

        p_inst = doc.add_paragraph()
        p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_inst.paragraph_format.space_before = Pt(0)
        p_inst.paragraph_format.space_after = Pt(2.5)
        p_inst.paragraph_format.line_spacing = 1.05
        r_inst = p_inst.add_run(profile.docx_front_subtitle if is_front else profile.docx_back_subtitle)
        set_run_font(r_inst, profile.docx_subtitle_pt, bold=False, color_rgb=(0x55, 0x55, 0x55))

        add_calibration_table(
            doc,
            segments=5,
            height_mm=profile.docx_cal_height_mm,
            label_text=profile.docx_cal_label,
            label_pt=profile.docx_cal_label_pt,
        )

        p_gap = doc.add_paragraph()
        p_gap.paragraph_format.space_before = Pt(0)
        p_gap.paragraph_format.space_after = Pt(profile.docx_gap_after_pt)
        p_gap.paragraph_format.line_spacing = 1.0
        rg = p_gap.add_run("")
        set_run_font(rg, 3.5)

        main_table = doc.add_table(rows=profile.rows, cols=profile.cols)
        configure_fixed_table(
            main_table,
            col_widths_mm=[LABEL_WIDTH_MM] * profile.cols,
            row_height_mm=LABEL_HEIGHT_MM,
            border_val="dashed" if is_front else "none",
            border_sz=4 if is_front else 0,
            border_color="AAAAAA" if is_front else "FFFFFF",
            cell_margins_mm=(3.0, 3.0, 2.0, 2.0),
        )

        for r_idx in range(profile.rows):
            for c_idx in range(profile.cols):
                label_idx = r_idx * profile.cols + c_idx
                text = grid_labels[label_idx]
                cell = main_table.cell(r_idx, c_idx)
                cp = cell.paragraphs[0]
                cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
                cp.paragraph_format.space_before = Pt(0)
                cp.paragraph_format.space_after = Pt(0)
                cp.paragraph_format.line_spacing = 1.0
                font_pt = choose_docx_font_pt(text) if text else DEFAULT_FONT_PT
                cr = cp.add_run(text)
                set_run_font(cr, font_pt, bold=True, color_rgb=(0x11, 0x11, 0x11))

        p_foot = doc.add_paragraph()
        p_foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_foot.paragraph_format.space_before = Pt(5)
        p_foot.paragraph_format.space_after = Pt(0)
        p_foot.paragraph_format.line_spacing = 1.0
        if is_front:
            foot_str = f"Mặt trước — Cắt từ mặt này • {summary_text}"
        else:
            foot_str = "Mặt sau — Đã đảo cột khớp Mặt trước (không in đường cắt)"
        if len(pages) > 1:
            foot_str += f" • Tờ {sheet_idx + 1}/{len(pages)}"
        r_foot = p_foot.add_run(foot_str)
        set_run_font(r_foot, profile.docx_footer_pt, bold=False, color_rgb=(0x66, 0x66, 0x66))

    doc.save(output_path)


# ---------------------------------------------------------------------------
# PDF Builder
# ---------------------------------------------------------------------------


def draw_vector_ruler(
    c: canvas.Canvas,
    x_start: float,
    y_base: float,
    length_mm: int,
    title_offset_mm: float = 9.6,
    tick_up: bool = True,
    font_size: float = 6.2,
    title: str | None = None,
) -> None:
    """Draw a crisp exact-mm vector calibration ruler."""
    c.saveState()
    length_pt = length_mm * mm
    direction = 1 if tick_up else -1

    c.setStrokeColor(colors.HexColor("#222222"))
    c.setFillColor(colors.HexColor("#222222"))

    c.setLineWidth(0.7)
    c.line(x_start, y_base, x_start + length_pt, y_base)

    for i in range(length_mm + 1):
        x = x_start + i * mm
        if i % 10 == 0:
            tick_h = 4.0 * mm
            c.setLineWidth(0.7)
        elif i % 5 == 0:
            tick_h = 2.7 * mm
            c.setLineWidth(0.5)
        else:
            tick_h = 1.5 * mm
            c.setLineWidth(0.35)
        c.line(x, y_base, x, y_base + direction * tick_h)

        if i % 10 == 0:
            c.setFont("Arial", font_size)
            label = f"{length_mm} mm" if i == length_mm else f"{i}"
            y_text = (
                y_base + tick_h + 1.1 * mm
                if tick_up
                else y_base - tick_h - font_size * 0.95 - 0.8 * mm
            )
            c.drawCentredString(x, y_text, label)

    if title:
        c.setFont("ArialBold", 7.0)
        c.setFillColor(colors.HexColor("#444444"))
        title_y = y_base + title_offset_mm * mm if tick_up else y_base + 2.2 * mm
        c.drawCentredString(x_start + length_pt / 2.0, title_y, title)

    c.restoreState()


def draw_alignment_crosshair(c: canvas.Canvas, x: float, y: float) -> None:
    """Draw a subtle symmetric registration mark to verify duplex alignment against light."""
    r = 1.8 * mm
    arm = 2.8 * mm
    c.saveState()
    c.setStrokeColor(colors.HexColor("#777777"))
    c.setLineWidth(0.45)
    c.circle(x, y, r, stroke=1, fill=0)
    c.line(x - arm, y, x + arm, y)
    c.line(x, y - arm, x, y + arm)
    c.restoreState()


def draw_grid_with_crops(
    c: canvas.Canvas,
    x0: float,
    y_top: float,
    cols: int,
    rows: int,
    cell_w_mm: float,
    cell_h_mm: float,
    cell_texts: list[str],
    safe_w_mm: float,
    border_hex: str = "#999999",
    crop_hex: str = "#555555",
    draw_grid_lines: bool = True,
    draw_crop_marks: bool = True,
) -> None:
    """Draw a label grid with optional dashed cut lines, crop ticks, and centered text."""
    cw = cell_w_mm * mm
    ch = cell_h_mm * mm
    total_w = cols * cw
    total_h = rows * ch
    y0 = y_top - total_h
    safe_w_pt = safe_w_mm * mm

    c.saveState()

    if draw_crop_marks:
        crop_gap = 1.5 * mm
        crop_len = 4.0 * mm
        c.setStrokeColor(colors.HexColor(crop_hex))
        c.setLineWidth(0.45)
        c.setDash([])
        for col_i in range(cols + 1):
            cx = x0 + col_i * cw
            c.line(cx, y_top + crop_gap, cx, y_top + crop_gap + crop_len)
            c.line(cx, y0 - crop_gap, cx, y0 - crop_gap - crop_len)
        for row_i in range(rows + 1):
            ry = y_top - row_i * ch
            c.line(x0 - crop_gap, ry, x0 - crop_gap - crop_len, ry)
            c.line(x0 + total_w + crop_gap, ry, x0 + total_w + crop_gap + crop_len, ry)

    if draw_grid_lines:
        c.setStrokeColor(colors.HexColor(border_hex))
        c.setLineWidth(0.45)
        c.setDash([2.2, 2.0])
        for col_i in range(cols + 1):
            cx = x0 + col_i * cw
            c.line(cx, y0, cx, y_top)
        for row_i in range(rows + 1):
            ry = y_top - row_i * ch
            c.line(x0, ry, x0 + total_w, ry)
        c.setDash([])

    for r_idx in range(rows):
        for c_idx in range(cols):
            idx = r_idx * cols + c_idx
            text = cell_texts[idx] if idx < len(cell_texts) else ""
            if not text:
                continue

            font_size = choose_pdf_font_pt(text, safe_w_pt)
            ascent_m, descent_m = pdfmetrics.getAscentDescent("ArialBold", font_size)

            cx_mid = x0 + (c_idx + 0.5) * cw
            cy_mid = y_top - (r_idx + 0.5) * ch
            y_base = cy_mid - (ascent_m + descent_m) / 2.0 - 0.6

            c.setFillColor(colors.HexColor("#111111"))
            c.setFont("ArialBold", font_size)
            c.drawCentredString(cx_mid, y_base, text)

    c.restoreState()


def build_pdf(
    output_path: Path,
    profile: PaperProfile,
    pages: list[list[str]],
    raw_count: int,
    total_filled: int,
    total_blank: int,
) -> None:
    if "Arial" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("Arial", FONT_REGULAR_PATH))
    if "ArialBold" not in pdfmetrics.getRegisteredFontNames():
        pdfmetrics.registerFont(TTFont("ArialBold", FONT_BOLD_PATH))

    page_w = profile.width_mm * mm
    page_h = profile.height_mm * mm
    c = canvas.Canvas(str(output_path), pagesize=(page_w, page_h))
    c.setTitle(
        f"{profile.name} - Nhãn chìa khóa Cốc ({fmt_mm(LABEL_WIDTH_MM)} x {fmt_mm(LABEL_HEIGHT_MM)} mm)"
    )
    c.setSubject(f"Mẫu in 2 mặt nhãn chìa khóa Cốc khổ {profile.name} - tỷ lệ 100%")

    margin_x = profile.pdf_margin_x_mm * mm
    grid_w = profile.cols * LABEL_WIDTH_MM * mm
    grid_x0 = (page_w - grid_w) / 2.0
    grid_y_top = profile.pdf_grid_y_top_mm * mm
    safe_w_mm = WINDOW_WIDTH_MM - 4.0  # 26 mm safe text width inside 30 mm window

    summary_text = (
        f"labels.txt ({raw_count} tên × {profile.copies} bộ = {total_filled} nhãn + {total_blank} ô trống)"
    )

    page_specs: list[tuple[list[str], bool, int]] = []
    for sheet_idx, page_labels in enumerate(pages):
        page_specs.append((page_labels, True, sheet_idx))
        if DOUBLE_SIDED:
            page_specs.append((mirror_page_rows(page_labels, profile.cols, profile.rows), False, sheet_idx))

    total_pdf_pages = len(page_specs)
    for out_idx, (grid_labels, is_front, sheet_idx) in enumerate(page_specs):
        c.setFillColor(colors.HexColor("#111111"))
        c.setFont("ArialBold", profile.pdf_title_pt)
        c.drawString(
            margin_x,
            profile.pdf_title_y_mm * mm,
            profile.pdf_front_title if is_front else profile.pdf_back_title,
        )

        c.setFillColor(colors.HexColor("#555555"))
        c.setFont("Arial", profile.pdf_sub_pt)
        if is_front:
            c.drawString(margin_x, profile.pdf_sub1_y_mm * mm, profile.pdf_front_sub1)
            c.drawString(margin_x, profile.pdf_sub2_y_mm * mm, profile.pdf_front_sub2)
            draw_vector_ruler(
                c,
                x_start=page_w - margin_x - 50 * mm,
                y_base=profile.pdf_ruler_y_mm * mm,
                length_mm=50,
                title_offset_mm=profile.pdf_ruler_title_offset_mm,
                tick_up=True,
                font_size=6.2,
                title="Kiểm chuẩn 50 mm",
            )
        else:
            c.drawString(margin_x, profile.pdf_sub1_y_mm * mm, profile.pdf_back_sub1)
            c.drawString(margin_x, profile.pdf_sub2_y_mm * mm, profile.pdf_back_sub2)
            bx = page_w - margin_x - 50 * mm
            by = profile.pdf_badge_y_mm * mm
            bw = 50 * mm
            bh = profile.pdf_badge_h_mm * mm
            c.saveState()
            c.setStrokeColor(colors.HexColor("#005599"))
            c.setFillColor(colors.HexColor("#F0F6FC"))
            c.setLineWidth(0.7)
            c.roundRect(bx, by, bw, bh, 1.5 * mm, stroke=1, fill=1)
            c.setFillColor(colors.HexColor("#005599"))
            c.setFont("ArialBold", 7.2)
            c.drawCentredString(bx + bw / 2.0, by + bh * 0.60, "IN 2 MẶT: LẬT CẠNH DÀI")
            c.setFont("Arial", 6.3)
            c.drawCentredString(bx + bw / 2.0, by + bh * 0.24, "(Flip on Long Edge • Scale 100%)")
            c.restoreState()

        c.setStrokeColor(colors.HexColor("#DDDDDD"))
        c.setLineWidth(0.6)
        c.line(
            margin_x,
            profile.pdf_divider_y_mm * mm,
            page_w - margin_x,
            profile.pdf_divider_y_mm * mm,
        )

        if DOUBLE_SIDED:
            draw_alignment_crosshair(
                c, profile.pdf_crosshair_x_mm * mm, profile.pdf_crosshair_y_mm * mm
            )
            draw_alignment_crosshair(
                c,
                (profile.width_mm - profile.pdf_crosshair_x_mm) * mm,
                profile.pdf_crosshair_y_mm * mm,
            )

        draw_grid_with_crops(
            c,
            x0=grid_x0,
            y_top=grid_y_top,
            cols=profile.cols,
            rows=profile.rows,
            cell_w_mm=LABEL_WIDTH_MM,
            cell_h_mm=LABEL_HEIGHT_MM,
            cell_texts=grid_labels,
            safe_w_mm=safe_w_mm,
            border_hex="#999999",
            crop_hex="#555555",
            draw_grid_lines=is_front,
            draw_crop_marks=is_front,
        )

        c.setFillColor(colors.HexColor("#666666"))
        c.setFont("Arial", profile.pdf_footer_pt)
        if is_front:
            foot_str = f"Mặt trước — Cắt từ mặt này • {summary_text}"
        else:
            foot_str = "Mặt sau — Đã đảo cột khớp Mặt trước (không in đường cắt)"
        c.drawCentredString(page_w / 2.0, profile.pdf_footer_y_mm * mm, foot_str)

        c.setFont("Arial", profile.pdf_pagenum_pt)
        c.setFillColor(colors.HexColor("#888888"))
        sheet_info = f" (Tờ {sheet_idx + 1}/{len(pages)})" if len(pages) > 1 else ""
        c.drawCentredString(
            page_w / 2.0,
            profile.pdf_pagenum_y_mm * mm,
            f"Trang {out_idx + 1} / {total_pdf_pages}{sheet_info} — {'Mặt trước' if is_front else 'Mặt sau'}",
        )

        c.showPage()

    c.save()


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    raw_labels = load_labels(LABELS_FILE)
    print(f"Loaded {len(raw_labels)} labels from {LABELS_FILE}: {raw_labels}")

    for profile in PROFILES:
        pages, total_filled, total_blank = paginate_labels(
            raw_labels, profile.copies, profile.cols * profile.rows
        )
        docx_path = OUTPUT_DIR / f"{profile.name}_nhan_chia_khoa_coc.docx"
        pdf_path = OUTPUT_DIR / f"{profile.name}_nhan_chia_khoa_coc.pdf"

        build_docx(docx_path, profile, pages, len(raw_labels), total_filled, total_blank)
        build_pdf(pdf_path, profile, pages, len(raw_labels), total_filled, total_blank)

        print(
            f"[{profile.name}] {profile.cols}x{profile.rows}/trang, {profile.copies} bộ "
            f"({total_filled} nhãn + {total_blank} ô trống, {len(pages)} tờ in 2 mặt) -> "
            f"{docx_path.name}, {pdf_path.name}"
        )


if __name__ == "__main__":
    main()
