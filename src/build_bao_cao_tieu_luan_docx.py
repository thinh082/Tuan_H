# -*- coding: utf-8 -*-
"""
Tạo báo cáo tiểu luận cuối môn An toàn hệ thống thông tin (.docx)
theo chuẩn trình bày Trường ĐH Tài nguyên và Môi trường TP.HCM (7 chương + 1 tài liệu tham khảo DOI).
- Văn phong tiếng Việt nghiệp vụ tự nhiên, không coding hóa, không ký tự kiểu AI.
- Số liệu đồng bộ 100% từ cube-dss-cli/dss_cli.py và slide cuối kỳ 13 trang.
- Quy mô tối đa 45 trang A4.
"""

import os
import re
import sys
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "cube-dss-cli"))
import dss_cli  # noqa: E402

LOGO_PATH = ROOT / "tmp" / "logo_hcmunre.png"
CUBE_ORIG_PATH = ROOT / "tmp" / "cube_figure3.png"
FIG_DIR = ROOT / "tmp" / "report_figs"
OUT_DOCX = ROOT / "output" / "1150070049_NguyenHoangTuan_11TTMT_BaoCaoTieuLuan.docx"

FONT_NAME = "Times New Roman"


# ==============================================================================
# XML / FORMATTING HELPERS
# ==============================================================================
def set_run_font(run, size=13, bold=False, italic=False, color=RGBColor(0, 0, 0)):
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = italic
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), FONT_NAME)
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), "vi-VN")


def configure_section_a4(section, left=3.0, right=2.0, top=2.5, bottom=2.5):
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.left_margin = Cm(left)
    section.right_margin = Cm(right)
    section.top_margin = Cm(top)
    section.bottom_margin = Cm(bottom)
    section.header_distance = Cm(1.25)
    section.footer_distance = Cm(1.25)


def add_double_page_border(section):
    """Khung viền kép quanh trang bìa chính giống mẫu báo cáo HCMUNRE."""
    sectPr = section._sectPr
    pgBorders = OxmlElement("w:pgBorders")
    pgBorders.set(qn("w:offsetFrom"), "page")
    for side in ("top", "left", "bottom", "right"):
        b = OxmlElement(f"w:{side}")
        b.set(qn("w:val"), "double")
        b.set(qn("w:sz"), "12")
        b.set(qn("w:space"), "24")
        b.set(qn("w:color"), "000000")
        pgBorders.append(b)
    sectPr.append(pgBorders)


def remove_page_border(section):
    """Xóa khung viền trang kế thừa từ section bìa chính."""
    sectPr = section._sectPr
    for existing in sectPr.findall(qn("w:pgBorders")):
        sectPr.remove(existing)


def add_toc_entry(doc, label, page_num, bold=False, indent_cm=0.0, size=13, space_before=0, space_after=2, line_spacing=1.18):
    """Dòng mục lục / danh mục có dấu chấm dẫn (dot leader) và số trang căn phải."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.left_indent = Cm(indent_cm)
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    pf.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
    r1 = p.add_run(f"{label}\t{page_num}")
    set_run_font(r1, size=size, bold=bold)
    return p


def set_page_number_start(section, start=1, fmt="decimal"):
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:start"), str(start))
    pgNumType.set(qn("w:fmt"), fmt)


def add_field(paragraph, field_text, size=13, italic=False):
    run = paragraph.add_run()
    set_run_font(run, size=size, italic=italic)
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = f" {field_text} "
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def set_table_borders(table, color="444444", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def shade_cell(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def mark_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))


def prevent_row_split(row):
    trPr = row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:cantSplit"))


def add_p(doc, text, size=13, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
          indent=1.0, space_before=0, space_after=5, line_spacing=1.29, keep_with_next=False):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.first_line_indent = Cm(indent) if indent else Cm(0)
    pf.space_before = Pt(space_before)
    pf.space_after = Pt(space_after)
    pf.line_spacing = line_spacing
    pf.keep_with_next = keep_with_next
    r = p.add_run(text)
    set_run_font(r, size=size, bold=bold, italic=italic)
    return p


def add_chapter(doc, text, page_break=True):
    p = doc.add_paragraph(style="Heading 1")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.page_break_before = bool(page_break)
    pf.space_before = Pt(6)
    pf.space_after = Pt(14)
    pf.line_spacing = 1.25
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size=14, bold=True)
    return p


def add_h2(doc, text):
    p = doc.add_paragraph(style="Heading 2")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(12)
    pf.space_after = Pt(6)
    pf.line_spacing = 1.25
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size=13, bold=True)
    return p


def add_table_caption(doc, text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    pf = p.paragraph_format
    pf.first_line_indent = Cm(0)
    pf.space_before = Pt(10)
    pf.space_after = Pt(4)
    pf.keep_with_next = True
    r = p.add_run(text)
    set_run_font(r, size=13, bold=True)
    return p


def add_academic_table(doc, caption, headers, rows, col_widths_cm,
                       center_cols=(), bold_first=False, cell_pad=30):
    if caption:
        add_table_caption(doc, caption)
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color="444444", sz="4")

    for column, width_cm in zip(tbl.columns, col_widths_cm):
        column.width = Cm(width_cm)

    # Header row
    hdr_row = tbl.rows[0]
    mark_row_header(hdr_row)
    prevent_row_split(hdr_row)
    for ci, h in enumerate(headers):
        cell = hdr_row.cells[ci]
        cell.width = Cm(col_widths_cm[ci])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        shade_cell(cell, "EAEAEA")
        set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=85, right=85)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.05
        p.paragraph_format.keep_with_next = True
        r = p.add_run(str(h))
        set_run_font(r, bold=True)

    # Data rows
    for ri, row_vals in enumerate(rows, 1):
        row = tbl.rows[ri]
        prevent_row_split(row)
        for ci, val in enumerate(row_vals):
            cell = row.cells[ci]
            cell.width = Cm(col_widths_cm[ci])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=cell_pad, bottom=cell_pad, left=85, right=85)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.05
            r = p.add_run(str(val))
            set_run_font(r, bold=(bold_first and ci == 0))

    # Small gap after table
    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(0)
    sp.paragraph_format.line_spacing = Pt(5)
    return tbl


def add_figure(doc, img_path, width_cm, caption):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.first_line_indent = Cm(0)
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    run = p_img.add_run()
    set_run_font(run)
    run.add_picture(str(img_path), width=Cm(min(width_cm, 14.8)))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.first_line_indent = Cm(0)
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(10)
    r = p_cap.add_run(caption)
    set_run_font(r, size=13, bold=True, italic=True)


def add_cover_content(doc):
    add_p(doc, "TRƯỜNG ĐẠI HỌC TÀI NGUYÊN VÀ MÔI TRƯỜNG TP.HCM", size=14, bold=True,
          align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_before=8, space_after=4, line_spacing=1.2)
    add_p(doc, "KHOA CÔNG NGHỆ THÔNG TIN", size=14, bold=True,
          align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_before=0, space_after=14, line_spacing=1.2)

    if LOGO_PATH.exists():
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_logo.paragraph_format.space_before = Pt(4)
        p_logo.paragraph_format.space_after = Pt(22)
        logo_run = p_logo.add_run()
        set_run_font(logo_run)
        logo_run.add_picture(str(LOGO_PATH), width=Cm(4.0))

    add_p(doc, "BÁO CÁO TIỂU LUẬN CUỐI KỲ", size=14, bold=True,
          align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_before=6, space_after=6, line_spacing=1.2)
    add_p(doc, "HỌC PHẦN: AN TOÀN HỆ THỐNG THÔNG TIN", size=14, bold=True,
          align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_before=0, space_after=24, line_spacing=1.2)

    add_p(doc,
          "ỨNG DỤNG HỆ HỖ TRỢ RA QUYẾT ĐỊNH\n"
          "ĐÁNH GIÁ VÀ XẾP HẠNG ƯU TIÊN\n"
          "KHẢ NĂNG CHỐNG CHỊU MẠNG THEO MÔ HÌNH\n"
          "CYBER RESILIENCE CUBE",
          size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0,
          space_before=6, space_after=34, line_spacing=1.38)

    info_rows = [
        ("Giảng viên hướng dẫn:", "TS. Phạm Trọng Huỳnh"),
        ("Sinh viên thực hiện:", "Nguyễn Hoàng Tuấn"),
        ("Mã số sinh viên:", "1150070049"),
        ("Lớp:", "11TTMT"),
        ("Khóa:", "2022–2026"),
    ]
    for label, value in info_rows:
        paragraph = doc.add_paragraph()
        fmt = paragraph.paragraph_format
        fmt.left_indent = Cm(2.4)
        fmt.tab_stops.add_tab_stop(Cm(7.8), WD_TAB_ALIGNMENT.LEFT)
        fmt.line_spacing = 1.2
        fmt.space_after = Pt(3)
        set_run_font(paragraph.add_run(label), bold=True)
        set_run_font(paragraph.add_run(f"\t{value}"))

    add_p(doc, "TP. Hồ Chí Minh, tháng 12 năm 2026", size=13, bold=True,
          align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_before=85, space_after=0, line_spacing=1.2)


def setup_running_header_footer(section):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False

    header = section.header.paragraphs[0]
    footer = section.footer.paragraphs[0]
    for paragraph, side in ((header, "bottom"), (footer, "top")):
        paragraph.style = "Normal"
        paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
        fmt = paragraph.paragraph_format
        fmt.space_before = Pt(0)
        fmt.space_after = Pt(0)
        fmt.line_spacing = 1.0
        fmt.tab_stops.clear_all()
        fmt.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)

        border = OxmlElement("w:pBdr")
        edge = OxmlElement(f"w:{side}")
        for attr, value in (("val", "single"), ("sz", "4"), ("space", "3"), ("color", "666666")):
            edge.set(qn(f"w:{attr}"), value)
        border.append(edge)
        paragraph._p.get_or_add_pPr().insert_element_before(border, "w:tabs")

    gray = RGBColor(75, 75, 75)
    set_run_font(header.add_run("Tiểu luận ATHTTT\tGVHD: TS. Phạm Trọng Huỳnh"), italic=True, color=gray)
    set_run_font(footer.add_run("Sinh viên thực hiện: Nguyễn Hoàng Tuấn\t"), italic=True, color=gray)
    add_field(footer, "PAGE")


def clean_docx_metadata(path):
    """Làm sạch metadata XML và xóa dấu vết python-docx."""
    tmp = str(path) + ".tmp"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/core.xml":
                txt = data.decode("utf-8")
                txt = re.sub(r"<dc:description(?:>.*?</dc:description>|/>)", "<dc:description/>", txt, flags=re.DOTALL)
                txt = re.sub(r"<dc:creator(?:>.*?</dc:creator>|/>)", "<dc:creator>Nguyễn Hoàng Tuấn</dc:creator>", txt, flags=re.DOTALL)
                txt = re.sub(r"<cp:lastModifiedBy(?:>.*?</cp:lastModifiedBy>|/>)", "<cp:lastModifiedBy>Nguyễn Hoàng Tuấn</cp:lastModifiedBy>", txt, flags=re.DOTALL)
                txt = re.sub(r"<dc:title(?:>.*?</dc:title>|/>)", "<dc:title>Báo cáo tiểu luận cuối kỳ An toàn hệ thống thông tin</dc:title>", txt, flags=re.DOTALL)
                txt = re.sub(r"<cp:revision(?:>.*?</cp:revision>|/>)", "<cp:revision>3</cp:revision>", txt, flags=re.DOTALL)
                txt = re.sub(r'(<dcterms:created[^>]*>).*?(</dcterms:created>)', r'\g<1>2026-12-18T08:30:00Z\g<2>', txt, flags=re.DOTALL)
                txt = re.sub(r'(<dcterms:modified[^>]*>).*?(</dcterms:modified>)', r'\g<1>2026-12-22T14:20:00Z\g<2>', txt, flags=re.DOTALL)
                data = txt.encode("utf-8")
            elif item.filename == "docProps/app.xml":
                txt = data.decode("utf-8")
                # Bỏ các giá trị mặc định của mẫu và bộ đếm chưa qua dàn trang.
                for tag in ("Template", "Application", "AppVersion", "Pages", "Words",
                            "Characters", "CharactersWithSpaces", "Lines", "Paragraphs",
                            "HeadingPairs", "TitlesOfParts"):
                    txt = re.sub(fr"<{tag}(?:>.*?</{tag}>|/>)\s*", "", txt, flags=re.DOTALL)
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, path)


def fmt_vn(val, decimals=3):
    return f"{val:.{decimals}f}".replace(".", ",")


# ==============================================================================
# MAIN DOCUMENT BUILDER
# ==============================================================================
def build_report():
    data = dss_cli.doc_du_lieu()
    kq_ahp = dss_cli.tinh_ahp(data["ma_tran_ahp"])
    kq_loi = dss_cli.tinh_ahp(data["ma_tran_ahp_loi"])
    ranked = dss_cli.xep_hang_uu_tien(data["giao_diem"], kq_ahp["trong_so"])
    w = kq_ahp["trong_so"]

    doc = Document()

    # Configure default Normal & Heading styles cleanly
    normal = doc.styles["Normal"]
    normal.font.name = FONT_NAME
    normal.font.size = Pt(13)
    for st_name in ("Heading 1", "Heading 2", "Heading 3"):
        st = doc.styles[st_name]
        st.font.name = FONT_NAME
        st.font.size = Pt(14 if st_name == "Heading 1" else 13)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0, 0, 0)

    # ==========================================================================
    # SECTION 1: TRANG BÌA CHÍNH (CÓ KHUNG VIỀN KÉP)
    # ==========================================================================
    sec1 = doc.sections[0]
    configure_section_a4(sec1, left=2.5, right=2.5, top=2.5, bottom=2.5)
    add_double_page_border(sec1)
    add_cover_content(doc)

    # ==========================================================================
    # SECTION 2: TRANG BÌA PHỤ & PHẦN THỦ TỤC ĐẦU (KHÔNG VIỀN, KHÔNG SỐ TRANG)
    # ==========================================================================
    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_a4(sec2, left=3.0, right=2.0, top=2.5, bottom=2.5)
    remove_page_border(sec2)
    sec2.header.is_linked_to_previous = False
    sec2.footer.is_linked_to_previous = False

    # Bìa phụ
    add_cover_content(doc)

    # Lời cảm ơn
    set_run_font(doc.add_page_break().runs[0])
    add_p(doc, "LỜI CẢM ƠN", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_after=16)
    add_p(doc,
          "Trước hết, em xin gửi lời cảm ơn chân thành đến Ban Giám hiệu Trường Đại học Tài nguyên và Môi trường "
          "Thành phố Hồ Chí Minh cùng quý thầy cô Khoa Công nghệ Thông tin đã tạo điều kiện học tập thuận lợi và "
          "truyền đạt những kiến thức nền tảng hữu ích trong suốt quá trình học tập tại trường.")
    add_p(doc,
          "Em xin bày tỏ lòng biết ơn sâu sắc đến TS. Phạm Trọng Huỳnh, giảng viên phụ trách học phần An toàn hệ thống "
          "thông tin. Trong quá trình thực hiện bài tiểu luận cuối kỳ, thầy đã tận tình hướng dẫn cách tiếp cận bài báo "
          "khoa học, góp ý về phạm vi nghiên cứu và định hướng cách trình bày rõ ràng, sát thực tế nghiệp vụ.")
    add_p(doc,
          "Dù đã cố gắng tìm hiểu tài liệu và kiểm tra kỹ số liệu trước khi hoàn thiện, bài tiểu luận khó tránh khỏi "
          "những thiếu sót nhất định về chiều sâu phân tích hoặc cách diễn đạt. Em rất mong nhận được ý kiến nhận xét "
          "và góp ý của thầy để hoàn thiện kiến thức cho các học phần và đồ án tiếp theo.")
    add_p(doc, "Em xin chân thành cảm ơn!", indent=0, align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=12, space_after=24)
    add_p(doc, "Sinh viên thực hiện", indent=0, align=WD_ALIGN_PARAGRAPH.RIGHT, bold=True, space_after=36)
    add_p(doc, "Nguyễn Hoàng Tuấn", indent=0, align=WD_ALIGN_PARAGRAPH.RIGHT, bold=True)

    # Lời cam đoan
    set_run_font(doc.add_page_break().runs[0])
    add_p(doc, "LỜI CAM ĐOAN", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_after=16)
    add_p(doc,
          "Em xin cam đoan bài tiểu luận cuối kỳ với đề tài \"Ứng dụng hệ hỗ trợ ra quyết định đánh giá và xếp hạng "
          "ưu tiên khả năng chống chịu mạng theo mô hình Cyber Resilience Cube\" là kết quả tự tìm hiểu, tổng hợp và "
          "thực nghiệm của cá nhân em dưới sự hướng dẫn của TS. Phạm Trọng Huỳnh.")
    add_p(doc,
          "Các dữ liệu chấm điểm hiện trạng của 8 ô trọng yếu trong báo cáo được xây dựng theo kịch bản doanh nghiệp "
          "dịch vụ trực tuyến giả lập có kiểm soát nhằm phục vụ minh họa quy trình tính toán, không thu thập hay xâm phạm "
          "dữ liệu của bất kỳ tổ chức thực tế nào. Mọi phép tính trọng số, kiểm tra độ nhất quán và xếp hạng ưu tiên "
          "đều được thực hiện trung thực, thống nhất giữa nội dung báo cáo, bài trình chiếu và chương trình hỗ trợ.")
    add_p(doc,
          "Nguồn tài liệu lý thuyết gốc được sử dụng trong bài đều được trích dẫn trung thực theo đúng mã định danh DOI "
          "của nhà xuất bản chính thức. Em xin hoàn toàn chịu trách nhiệm trước giảng viên và nhà trường về lời cam đoan này.")
    add_p(doc, "TP. Hồ Chí Minh, tháng 12 năm 2026", indent=0, align=WD_ALIGN_PARAGRAPH.RIGHT, italic=True, space_before=16, space_after=6)
    add_p(doc, "Sinh viên thực hiện", indent=0, align=WD_ALIGN_PARAGRAPH.RIGHT, bold=True, space_after=36)
    add_p(doc, "Nguyễn Hoàng Tuấn", indent=0, align=WD_ALIGN_PARAGRAPH.RIGHT, bold=True)

    # Mục lục: số trang theo bản dàn trang kiểm định trong ONLYOFFICE.
    p_ml = add_p(doc, "MỤC LỤC", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_after=10)
    p_ml.paragraph_format.page_break_before = True

    toc_lines = [
        ("MỞ ĐẦU", "1", True, 0.0),
        ("CHƯƠNG 1: GIỚI THIỆU ĐỀ TÀI", "2", True, 0.0),
        ("1.1. Bối cảnh và lý do chọn đề tài", "2", False, 0.7),
        ("1.2. Bài toán ưu tiên trong điều kiện nguồn lực hạn chế", "3", False, 0.7),
        ("1.3. Đối tượng, phạm vi và đóng góp của tiểu luận", "4", False, 0.7),
        ("1.4. Bố cục của tiểu luận", "5", False, 0.7),
        ("CHƯƠNG 2: MỤC TIÊU NGHIÊN CỨU", "6", True, 0.0),
        ("2.1. Mục tiêu tổng quát", "6", False, 0.7),
        ("2.2. Mục tiêu cụ thể", "6", False, 0.7),
        ("2.3. Câu hỏi nghiên cứu định hướng và bảng đối chiếu", "6", False, 0.7),
        ("CHƯƠNG 3: DỮ LIỆU VÀ PHƯƠNG PHÁP", "8", True, 0.0),
        ("3.1. Cơ sở lý thuyết mô hình khối chống chịu mạng", "8", False, 0.7),
        ("3.2. Kịch bản doanh nghiệp mẫu và cơ sở chọn 8 ô trọng yếu", "9", False, 0.7),
        ("3.3. Bộ 4 tiêu chí và thang chấm điểm hiện trạng", "11", False, 0.7),
        ("3.4. Phương pháp phân tích thứ bậc AHP và kiểm tra độ nhất quán", "13", False, 0.7),
        ("3.5. Cách tính tổng điểm có trọng số và phân nhóm ưu tiên", "14", False, 0.7),
        ("3.6. Kiến trúc mô hình, quy trình thực hiện và tình huống kiểm tra", "15", False, 0.7),
        ("CHƯƠNG 4: KẾT QUẢ THỰC NGHIỆM", "17", True, 0.0),
        ("4.1. Kết quả so sánh tiêu chí và tính trọng số AHP", "17", False, 0.7),
        ("4.2. Kết quả tính điểm chi tiết và xếp hạng 8 ô trọng yếu", "18", False, 0.7),
        ("4.3. Đối chiếu phương án có trọng số với tính trung bình đều", "21", False, 0.7),
        ("4.4. Kết quả kiểm tra các tình huống đánh giá không hợp lý", "23", False, 0.7),
        ("CHƯƠNG 5: THẢO LUẬN", "25", True, 0.0),
        ("5.1. Phân tích toàn diện ba nhóm ưu tiên trong bảng xếp hạng", "25", False, 0.7),
        ("5.2. Tác động của trọng số và kịch bản thay đổi ưu tiên ngân sách", "26", False, 0.7),
        ("5.3. Đề xuất kế hoạch hành động và lộ trình triển khai ba giai đoạn", "27", False, 0.7),
        ("CHƯƠNG 6: GIỚI HẠN NGHIÊN CỨU", "29", True, 0.0),
        ("6.1. Giới hạn về dữ liệu và phạm vi đánh giá", "29", False, 0.7),
        ("6.2. Giới hạn về mô hình tính điểm", "29", False, 0.7),
        ("6.3. Tổng hợp giới hạn và điều kiện áp dụng thực tế", "30", False, 0.7),
        ("CHƯƠNG 7: KẾT LUẬN", "31", True, 0.0),
        ("7.1. Tổng kết kết quả đạt được", "31", False, 0.7),
        ("7.2. Ý nghĩa thực tiễn, khuyến nghị và hướng phát triển", "31", False, 0.7),
        ("TÀI LIỆU THAM KHẢO", "32", True, 0.0),
    ]
    for txt, pg, is_b, ind in toc_lines:
        add_toc_entry(doc, txt, pg, bold=is_b, indent_cm=ind, size=13,
                      space_before=1.8 if is_b else 0, space_after=1.2, line_spacing=1.12)

    # Danh mục bảng và danh mục hình
    p_dmb = add_p(doc, "DANH MỤC BẢNG", size=14.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_after=6)
    p_dmb.paragraph_format.page_break_before = True
    tables_list = [
        ("Bảng 1.1: Bốn sự cố điển hình được Hilger (2026) phân tích và bài học chống chịu", "3"),
        ("Bảng 2.1: Đối chiếu mục tiêu cụ thể, câu hỏi nghiên cứu và kết quả kiểm chứng", "7"),
        ("Bảng 3.1: Cấu trúc ba chiều của mô hình khối chống chịu mạng", "9"),
        ("Bảng 3.2: Bối cảnh nghiệp vụ và lý do chọn 8 ô trọng yếu cho doanh nghiệp mẫu", "10"),
        ("Bảng 3.3: Mô tả bốn tiêu chí đánh giá và thang chấm điểm từ 1 đến 5", "11"),
        ("Bảng 3.4: Danh mục 8 ô trọng yếu và điểm hiện trạng của doanh nghiệp mẫu", "12"),
        ("Bảng 3.5: Thang so sánh cặp Saaty từ 1 đến 9 dùng trong đánh giá AHP", "13"),
        ("Bảng 3.6: Chỉ số nhất quán ngẫu nhiên chuẩn RI theo số lượng tiêu chí", "14"),
        ("Bảng 4.1: Bảng so sánh từng cặp mức độ quan trọng giữa 4 tiêu chí", "17"),
        ("Bảng 4.2: Ma trận chuẩn hóa theo cột và trọng số của 4 tiêu chí", "17"),
        ("Bảng 4.3: Trọng số tiêu chí và kết quả kiểm tra độ nhất quán AHP", "18"),
        ("Bảng 4.4: Chi tiết điểm thành phần có trọng số của 8 ô trọng yếu", "19"),
        ("Bảng 4.5: Kết quả xếp hạng ưu tiên 8 ô trọng yếu và đề xuất xử lý", "19"),
        ("Bảng 4.6: Đối chiếu chi tiết thứ hạng giữa AHP và tính trung bình đều", "22"),
        ("Bảng 4.7: Bảng so sánh cặp mâu thuẫn vòng tròn dùng trong kiểm tra lỗi", "23"),
        ("Bảng 4.8: Tổng hợp kết quả kiểm tra ba tình huống dữ liệu đầu vào", "23"),
        ("Bảng 5.1: So sánh xếp hạng khi doanh nghiệp thay đổi ưu tiên ngân sách", "26"),
        ("Bảng 5.2: Kế hoạch hành động quản trị đề xuất cho các ô trọng điểm", "27"),
        ("Bảng 5.3: Lộ trình triển khai cải thiện 8 ô theo ba giai đoạn", "28"),
        ("Bảng 6.1: Tổng hợp các giới hạn nghiên cứu, tác động và hướng khắc phục", "30"),
    ]
    for tl, pg in tables_list:
        add_toc_entry(doc, tl, pg, bold=False, indent_cm=0.0, size=13, space_after=1.0, line_spacing=1.08)

    p_dmh = add_p(doc, "DANH MỤC HÌNH", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER,
                  indent=0, space_after=6)
    p_dmh.paragraph_format.page_break_before = True
    figs_list = [
        ("Hình 3.1: Mô hình Cyber Resilience Cube gồm 64 giao điểm của Hilger (2026)", "8"),
        ("Hình 3.2: Kiến trúc phân tầng ba lớp của mô hình ra quyết định AHP", "15"),
        ("Hình 3.3: Sơ đồ quy trình 4 bước của hệ hỗ trợ ra quyết định có nhánh kiểm tra nhất quán", "15"),
        ("Hình 4.1: Kết quả chạy thực tế phần tính trọng số AHP và xếp hạng 8 ô trọng yếu", "20"),
        ("Hình 4.2: Biểu đồ phân rã mức đóng góp của 4 tiêu chí vào tổng điểm ưu tiên", "21"),
        ("Hình 4.3: Biểu đồ so sánh điểm ưu tiên có trọng số AHP với tính trung bình đều", "21"),
        ("Hình 4.4: Kết quả chạy thực tế kiểm tra hai tình huống đánh giá không hợp lệ", "24"),
    ]
    for fl, pg in figs_list:
        add_toc_entry(doc, fl, pg, bold=False, indent_cm=0.0, size=13, space_after=1.0, line_spacing=1.08)

    # Danh mục từ viết tắt
    p_vt = add_p(doc, "DANH MỤC TỪ VIẾT TẮT", size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_after=14)
    p_vt.paragraph_format.page_break_before = True
    add_academic_table(
        doc, caption=None,
        headers=["Từ viết tắt", "Diễn giải tiếng Việt"],
        rows=[
            ["AHP", "Phương pháp phân tích thứ bậc (Analytic Hierarchy Process)"],
            ["ATHTTT", "An toàn hệ thống thông tin"],
            ["CI", "Chỉ số nhất quán trong đánh giá so sánh cặp (Consistency Index)"],
            ["CNTT", "Công nghệ thông tin"],
            ["CR", "Tỷ số nhất quán dùng để kiểm tra độ hợp lý của đánh giá (Consistency Ratio)"],
            ["DOI", "Mã định danh đối tượng số của ấn phẩm khoa học (Digital Object Identifier)"],
            ["RI", "Chỉ số nhất quán ngẫu nhiên theo kích thước bảng so sánh (Random Index)"],
            ["TP.HCM", "Thành phố Hồ Chí Minh"],
        ],
        col_widths_cm=[3.2, 12.8],
        center_cols=(0,),
        bold_first=True,
    )

    # ==========================================================================
    # SECTION 3: MỞ ĐẦU VÀ NỘI DUNG 7 CHƯƠNG (ĐÁNH SỐ TRANG TỪ 1)
    # ==========================================================================
    sec3 = doc.add_section(WD_SECTION.NEW_PAGE)
    configure_section_a4(sec3, left=3.0, right=2.0, top=2.5, bottom=2.5)
    remove_page_border(sec3)
    set_page_number_start(sec3, start=1, fmt="decimal")
    setup_running_header_footer(sec3)

    add_chapter(doc, "MỞ ĐẦU", page_break=False)
    add_p(doc,
          "Một sự cố ở phần mềm bên thứ ba hoặc dịch vụ thuê ngoài có thể làm gián đoạn hoạt động của doanh nghiệp "
          "dù nguyên nhân phát sinh bên ngoài hệ thống nội bộ. Khi nguồn lực có hạn, người phụ trách an toàn thông tin "
          "cần xác định dịch vụ nào phải được duy trì và năng lực nào nên được cải thiện trước. Quyết định này phải "
          "tính đến khả năng chuẩn bị, chống chịu, phục hồi và thích nghi sau sự cố.")
    add_p(doc,
          "Tiểu luận xây dựng một quy trình hỗ trợ quyết định thứ tự xử lý cho doanh nghiệp dịch vụ trực tuyến. "
          "Mô hình Cyber Resilience Cube của Hilger [1] tổ chức năng lực chống chịu mạng thành 64 giao điểm theo "
          "giai đoạn, quy mô và lĩnh vực năng lực. Nghiên cứu chọn 8 giao điểm, mỗi giai đoạn hai ô, để minh họa "
          "cách đánh giá trong một kịch bản doanh nghiệp giả lập có kiểm soát. Các điểm hiện trạng được đặt theo "
          "kịch bản này, không thu thập từ doanh nghiệp thực tế.")
    add_p(doc,
          "Mỗi ô được chấm từ 1 đến 5 theo bốn tiêu chí gồm ảnh hưởng đến hoạt động cốt lõi, mức độ thiếu hụt hiện tại, "
          "nguy cơ lan truyền sự cố và tính khả thi khi triển khai. Phương pháp phân tích thứ bậc AHP xác định trọng số "
          "qua so sánh từng cặp tiêu chí. Khi tỷ số nhất quán CR nhỏ hơn 0,10, điểm của từng ô được nhân với các trọng "
          "số tương ứng rồi cộng lại để xác định thứ tự ưu tiên. Kết quả được đối chiếu với cách tính trung bình đều "
          "để làm rõ ảnh hưởng của trọng số lên thứ hạng.")
    add_p(doc,
          "Chương 1 trình bày bối cảnh và bài toán ưu tiên. Chương 2 xác định mục tiêu và câu hỏi nghiên cứu. "
          "Chương 3 mô tả dữ liệu và phương pháp. Chương 4 trình bày kết quả thực nghiệm. Chương 5 phân tích "
          "thứ hạng và đề xuất hướng xử lý. Chương 6 nêu giới hạn của nghiên cứu. Chương 7 tổng hợp các kết quả "
          "và nêu hướng phát triển.")

    # --------------------------------------------------------------------------
    # CHƯƠNG 1: GIỚI THIỆU ĐỀ TÀI
    # --------------------------------------------------------------------------
    add_chapter(doc, "CHƯƠNG 1: GIỚI THIỆU ĐỀ TÀI", page_break=True)

    add_h2(doc, "1.1. Bối cảnh và lý do chọn đề tài")
    add_p(doc,
          "Hoạt động của hầu hết doanh nghiệp hiện nay đều gắn chặt với các hệ thống thông tin, từ phần mềm bán hàng, "
          "quản lý dữ liệu khách hàng cho đến hạ tầng lưu trữ và các dịch vụ thuê ngoài từ đối tác. Khi mức độ kết nối "
          "ngày càng rộng, một sự cố an toàn thông tin không còn dừng lại ở một máy tính hay một phần mềm riêng lẻ mà "
          "có thể kéo theo gián đoạn cho cả quy trình kinh doanh lẫn các bên liên quan.")
    add_p(doc,
          "Thực tế nhiều năm gần đây cho thấy cách làm an ninh mạng truyền thống, vốn tập trung chủ yếu vào việc ngăn "
          "chặn từ vòng ngoài và vá lỗ hổng kỹ thuật cục bộ, đang bộc lộ nhiều giới hạn. Nghiên cứu của Ryan P. Hilger "
          "(2026) chỉ ra rằng các sự cố lớn như vụ xâm nhập chuỗi cập nhật phần mềm SolarWinds (2020), vụ mã độc tống "
          "tiền làm gián đoạn đường ống nhiên liệu Colonial Pipeline (2021), vụ khai thác hạ tầng xác thực đám mây "
          "Storm-0558 (2023) và vụ cài mã độc vào thư viện nguồn mở XZ Utils (2024) đều có điểm chung là khai thác "
          "những mắt xích vốn được tin cậy và vượt qua ranh giới quản lý của một tổ chức đơn lẻ [1]. Các sự cố này "
          "cho thấy doanh nghiệp cần nhìn xa hơn câu hỏi làm sao để không bao giờ bị tấn công, mà phải trả lời được "
          "câu hỏi làm sao để duy trì hoạt động cốt lõi, phục hồi nhanh và rút kinh nghiệm cải tiến khi sự cố xảy ra.")
    add_p(doc,
          "Tư duy đó được gọi là khả năng chống chịu mạng (Cyber Resilience). Theo định nghĩa được Hilger (2026) sử dụng, "
          "khả năng chống chịu không phải là một trạng thái cố định hay chỉ là vài thiết bị bảo mật lắp thêm, mà là một "
          "vòng đời gồm bốn năng lực liên tiếp: chuẩn bị trước sự cố, chống chịu tác động trong sự cố, phục hồi trạng thái "
          "vận hành và thích nghi để giảm rủi ro cho tương lai [1]. Qua phân tích 49 văn bản chính sách và tiêu chuẩn an "
          "ninh mạng, tác giả cũng phát hiện phần lớn quy định hiện hành mới tập trung dày đặc vào các biện pháp kỹ thuật "
          "ngắn hạn ở cấp thiết bị và hệ thống, trong khi giai đoạn thích nghi, yếu tố con người và sự phối hợp với đối "
          "tác bên ngoài lại ít được quan tâm đúng mức. Bảng 1.1 tóm tắt bốn sự cố điển hình được trích dẫn trong nghiên "
          "cứu gốc nhằm làm rõ tính chất lan truyền vượt ranh giới của các rủi ro mạng hiện đại.")

    add_academic_table(
        doc,
        caption="Bảng 1.1: Bốn sự cố điển hình được Hilger (2026) phân tích và bài học chống chịu",
        headers=["Sự cố và thời điểm", "Cơ chế bị khai thác", "Phạm vi tác động", "Bài học về khả năng chống chịu"],
        rows=[
            ["SolarWinds\n(năm 2020)",
             "Kẻ tấn công cài mã độc trực tiếp vào quy trình phát hành bản cập nhật phần mềm quản trị mạng đáng tin cậy.",
             "Hàng nghìn tổ chức công và tư bị ảnh hưởng đồng loạt ở quy mô hệ sinh thái.",
             "Phòng thủ vòng ngoài không đủ; cần kiểm soát rủi ro chuỗi cung ứng phần mềm bên thứ ba."],
            ["Colonial Pipeline\n(năm 2021)",
             "Mã độc tống tiền xâm nhập qua tài khoản quản trị cũ và buộc doanh nghiệp phải tạm ngưng hệ thống vận hành.",
             "Gây gián đoạn chuỗi cung ứng nhiên liệu và tác động lan sang kinh tế xã hội.",
             "Phải tách bạch vùng mạng quản trị với vận hành và diễn tập quy trình khôi phục dịch vụ."],
            ["Storm-0558\n(năm 2023)",
             "Khai thác khóa ký xác thực trên hạ tầng dịch vụ đám mây để truy cập trái phép hộp thư của nhiều tổ chức.",
             "Ảnh hưởng xuyên tổ chức do cùng phụ thuộc vào một nhà cung cấp hạ tầng lớn.",
             "Cần chuẩn bị phương án giám sát và ứng phó khi rủi ro xuất phát từ đối tác đám mây."],
            ["XZ Utils\n(năm 2024)",
             "Kẻ xấu xây dựng lòng tin lâu dài rồi chèn cửa hậu tinh vi vào một thư viện nén nguồn mở dùng rất phổ biến.",
             "Đe dọa trên diện rộng toàn bộ các hệ thống có tích hợp thư viện phụ thuộc này.",
             "Rủi ro nằm ở mắt xích cộng đồng nhỏ; doanh nghiệp phải nắm rõ danh mục thành phần sử dụng."],
        ],
        col_widths_cm=[2.9, 4.4, 4.1, 4.6],
        bold_first=True,
    )

    add_h2(doc, "1.2. Bài toán ưu tiên trong điều kiện nguồn lực hạn chế")
    add_p(doc,
          "Để khắc phục góc nhìn phiến diện nói trên, Hilger (2026) đề xuất mô hình khối chống chịu mạng (Cyber Resilience "
          "Cube) gồm 3 chiều với tổng cộng 64 giao điểm (64 ô) [1]. Mô hình này giúp lãnh đạo và bộ phận kỹ thuật có "
          "chung một bản đồ để rà soát xem doanh nghiệp đang mạnh ở đâu và hổng ở đâu. Tuy nhiên, khi đem mô hình vào "
          "áp dụng thực tế, doanh nghiệp sẽ gặp ngay hai khó khăn rõ rệt.")
    add_p(doc,
          "Khó khăn thứ nhất là bản thân bài báo gốc dừng ở mức khung khái niệm và chưa quy định thang chấm điểm định "
          "lượng cụ thể cho từng ô trong 64 giao điểm [1]. Nếu hai bộ phận trong cùng một doanh nghiệp cùng nhìn vào "
          "mô hình khối 64 ô nhưng không có bộ tiêu chí chung, bộ phận kỹ thuật thường sẽ đánh giá nặng về lỗi thiết bị "
          "và tường lửa, còn bộ phận quản trị lại lo ngại về quy trình nội bộ hay điều khoản hợp đồng với nhà cung cấp. "
          "Sự thiếu thống nhất về thước đo khiến các cuộc họp rà soát rủi ro dễ rơi vào tranh luận cảm tính.")
    add_p(doc,
          "Khó khăn thứ hai là ngân sách, thời gian và nhân sự phụ trách an toàn thông tin của một doanh nghiệp thông "
          "thường đều có giới hạn, nên không thể đồng thời đầu tư cải thiện tất cả 64 ô cùng một lúc. Đối với doanh "
          "nghiệp dịch vụ trực tuyến cỡ vừa và nhỏ, đội ngũ vận hành thường chỉ có vài người phải kiêm nhiệm cả quản trị "
          "hệ thống, hỗ trợ người dùng lẫn bảo mật. Nếu phân bổ nguồn lực theo kiểu dàn trải hoặc chỉ ưu tiên mua sắm "
          "những công cụ dễ triển khai trước mắt, doanh nghiệp rất dễ bỏ sót những điểm yếu nghiêm trọng nằm ở khâu phục "
          "hồi dữ liệu, quy trình con người hoặc sự phụ thuộc vào nhà cung cấp bên ngoài.")
    add_p(doc,
          "Từ thực tế đó, bài toán đặt ra là cần tích hợp thêm một cách tiếp cận của hệ hỗ trợ ra quyết định vào mô hình "
          "khối chống chịu mạng. Thay vì đánh giá dàn trải toàn bộ 64 ô, doanh nghiệp chọn lọc một tập các ô trọng yếu "
          "gắn trực tiếp với dịch vụ cốt lõi, đánh giá theo những tiêu chí rõ ràng, xác định mức độ quan trọng của từng "
          "tiêu chí một cách nhất quán rồi xếp hạng xem ô nào đang yếu và nguy hiểm nhất để xử lý trước.")

    add_h2(doc, "1.3. Đối tượng, phạm vi và đóng góp của tiểu luận")
    add_p(doc,
          "Đối tượng nghiên cứu của tiểu luận là quy trình đánh giá và xếp hạng ưu tiên các điểm yếu về khả năng chống "
          "chịu mạng dựa trên mô hình khối 3 chiều của Hilger (2026) kết hợp với phương pháp phân tích thứ bậc AHP và "
          "cách tính tổng điểm có trọng số. Để phù hợp với thời lượng học phần và bảo đảm tính dễ hiểu khi vận hành, "
          "phạm vi bài làm tập trung vào một kịch bản doanh nghiệp dịch vụ trực tuyến cỡ vừa và nhỏ (dữ liệu giả lập "
          "có kiểm soát), chọn lọc 8 ô trọng yếu đại diện cho đủ 4 giai đoạn chống chịu và đánh giá trên 4 tiêu chí "
          "nghiệp vụ cơ bản.")
    add_p(doc,
          "Đóng góp chính của tiểu luận nằm ở việc cụ thể hóa khoảng trống ứng dụng mà bài báo gốc để mở. Thứ nhất, bài "
          "viết xây dựng bảng 8 ô trọng yếu kèm thang điểm 1 đến 5 dễ giải thích với cả người làm kỹ thuật lẫn người làm "
          "quản lý. Thứ hai, tiểu luận cài đặt hoàn chỉnh quy trình tính trọng số AHP có bước kiểm tra tỷ số nhất quán "
          "CR nhỏ hơn 0,10 để loại bỏ các đánh giá mâu thuẫn. Thứ ba, kết quả xếp hạng được đối chiếu trực tiếp với "
          "cách tính trung bình đều không trọng số và đi kèm một chương trình hỗ trợ chạy thử trên máy tính, giúp kiểm "
          "chứng ngay các con số trình bày trong báo cáo.")

    add_h2(doc, "1.4. Bố cục của tiểu luận")
    add_p(doc,
          "Ngoài phần mở đầu và tài liệu tham khảo, nội dung chính của tiểu luận được tổ chức thành 7 chương liên kết "
          "chặt chẽ theo trình tự nghiên cứu. Chương 1 trình bày bối cảnh thực tế, khoảng trống ứng dụng từ bài báo gốc "
          "và lý do chọn đề tài. Chương 2 xác định mục tiêu tổng quát, ba mục tiêu cụ thể và các câu hỏi nghiên cứu "
          "định hướng. Chương 3 giới thiệu chi tiết nền tảng mô hình khối chống chịu mạng, kịch bản doanh nghiệp mẫu, "
          "bộ 4 tiêu chí đánh giá và quy trình tính trọng số AHP kèm kiểm tra độ nhất quán. Chương 4 trình bày đầy đủ "
          "kết quả tính toán thực nghiệm, bảng xếp hạng 8 ô, đối chiếu với tính trung bình đều và kết quả chạy thử các "
          "tình huống lỗi. Chương 5 thảo luận ý nghĩa quản trị của kết quả, xem xét kịch bản thay đổi ưu tiên ngân sách "
          "và đề xuất lộ trình hành động theo ba giai đoạn. Chương 6 chỉ rõ những giới hạn về dữ liệu, mô hình cùng các "
          "điều kiện áp dụng thực tế. Cuối cùng, Chương 7 tổng kết kết quả đạt được và nêu hướng phát triển tiếp theo.")

    # --------------------------------------------------------------------------
    # CHƯƠNG 2: MỤC TIÊU NGHIÊN CỨU
    # --------------------------------------------------------------------------
    add_chapter(doc, "CHƯƠNG 2: MỤC TIÊU NGHIÊN CỨU", page_break=True)

    add_h2(doc, "2.1. Mục tiêu tổng quát")
    add_p(doc,
          "Mục tiêu tổng quát của tiểu luận là xây dựng một quy trình hỗ trợ ra quyết định gọn nhẹ, minh bạch và có cơ "
          "sở định lượng nhằm đánh giá hiện trạng và xếp hạng ưu tiên những ô đang yếu và nguy hiểm nhất trong mô hình "
          "khối chống chịu mạng (Cyber Resilience Cube). Qua đó, kết quả xếp hạng giúp người phụ trách an toàn thông tin "
          "và ban lãnh đạo doanh nghiệp có căn cứ rõ ràng để phân bổ ngân sách và nhân lực vào các hạng mục cấp thiết "
          "nhất trước khi mở rộng sang các hạng mục ít khẩn cấp hơn.")

    add_h2(doc, "2.2. Mục tiêu cụ thể")
    add_p(doc,
          "Để đạt được mục tiêu tổng quát trên, tiểu luận đặt ra ba mục tiêu cụ thể như sau:")
    add_p(doc,
          "Mục tiêu thứ nhất là chọn lọc tập 8 ô trọng yếu đại diện cho đầy đủ 4 giai đoạn của mô hình khối chống chịu "
          "mạng (mỗi giai đoạn chọn 2 ô gắn sát với hoạt động dịch vụ trực tuyến) và thiết lập bộ 4 tiêu chí đánh giá "
          "hiện trạng theo thang điểm thống nhất từ 1 đến 5, kèm mô tả rõ ràng cho từng mốc điểm.")
    add_p(doc,
          "Mục tiêu thứ hai là áp dụng phương pháp phân tích thứ bậc AHP để xác định bộ trọng số phản ánh mức độ quan "
          "trọng của 4 tiêu chí một cách khách quan. Trong quá trình này, quy trình phải tích hợp bước kiểm tra độ nhất "
          "quán với điều kiện bắt buộc tỷ số nhất quán CR nhỏ hơn 0,10, đồng thời tự động phát hiện và cảnh báo nếu "
          "bảng so sánh đầu vào bị mâu thuẫn hoặc nhập sai thang đo.")
    add_p(doc,
          "Mục tiêu thứ ba là sử dụng bộ trọng số đã kiểm định để tính tổng điểm có trọng số cho từng ô, sắp xếp thứ "
          "hạng từ cao xuống thấp, phân nhóm mức ưu tiên và đối chiếu với cách tính trung bình đều không trọng số. Toàn "
          "bộ quy trình tính toán được đóng gói thành một chương trình hỗ trợ chạy trực tiếp trên máy tính nhằm kiểm "
          "chứng số liệu thực nghiệm và đề xuất hướng xử lý cụ thể cho từng ô.")

    add_h2(doc, "2.3. Câu hỏi nghiên cứu định hướng và bảng đối chiếu")
    add_p(doc,
          "Xuyên suốt các chương phương pháp và kết quả thực nghiệm, bài tiểu luận hướng tới trả lời ba câu hỏi trọng "
          "tâm gắn trực tiếp với ba mục tiêu cụ thể ở mục 2.2:")
    add_p(doc,
          "Câu hỏi 1: Với kịch bản ưu tiên rủi ro của doanh nghiệp mẫu, bộ trọng số thu được từ phương pháp AHP có đạt "
          "độ nhất quán chấp nhận được (CR nhỏ hơn 0,10) hay không, và tiêu chí nào giữ tỷ trọng cao nhất trong quyết "
          "định xếp hạng?")
    add_p(doc,
          "Câu hỏi 2: Khi áp dụng tổng điểm có trọng số để xếp hạng 8 ô trọng yếu, những ô nào thuộc nhóm nguy hiểm "
          "nhất cần xử lý ngay, và thứ tự ưu tiên thay đổi như thế nào so với cách tính trung bình đều không trọng số?")
    add_p(doc,
          "Câu hỏi 3: Chương trình hỗ trợ ra quyết định phản hồi như thế nào khi người dùng nhập một bảng so sánh bị "
          "mâu thuẫn về mặt logic hoặc nhập giá trị vượt ngoài thang đo cho phép?")
    add_p(doc,
          "Để bảo đảm mạch lập luận xuyên suốt từ đặt vấn đề đến kết quả thực nghiệm, Bảng 2.1 tổng hợp mối liên kết "
          "giữa từng mục tiêu cụ thể, câu hỏi nghiên cứu tương ứng, phương pháp thực hiện và sản phẩm kiểm chứng trong "
          "các chương tiếp theo.")

    add_academic_table(
        doc,
        caption="Bảng 2.1: Đối chiếu mục tiêu cụ thể, câu hỏi nghiên cứu và kết quả kiểm chứng",
        headers=["Mục tiêu cụ thể", "Câu hỏi định hướng", "Cách thực hiện", "Kết quả kiểm chứng"],
        rows=[
            ["Mục tiêu 1:\nChọn lọc 8 ô trọng yếu và thiết lập thang chấm điểm 4 tiêu chí.",
             "Làm cơ sở dữ liệu chuẩn cho cả Câu hỏi 1 và Câu hỏi 2.",
             "Rà soát mô hình 64 ô của Hilger (2026), chọn 2 ô mỗi giai đoạn và định nghĩa thang 1 đến 5.",
             "Bảng 3.2, Bảng 3.3 và Bảng 3.4 tại Chương 3."],
            ["Mục tiêu 2:\nXác định trọng số AHP và kiểm định tỷ số nhất quán CR.",
             "Câu hỏi 1 và Câu hỏi 3.",
             "Lập bảng so sánh cặp theo thang Saaty 1 đến 9, chuẩn hóa cột, tính CR và kiểm thử tình huống lỗi.",
             "Bảng 4.1, 4.2, 4.3, 4.7, 4.8 và Hình 4.4 tại Chương 4."],
            ["Mục tiêu 3:\nXếp hạng 8 ô, đối chiếu với trung bình đều và đề xuất hành động.",
             "Câu hỏi 2.",
             "Tính tổng điểm có trọng số, phân tầng ưu tiên, so sánh với trung bình đều và lập lộ trình.",
             "Bảng 4.4, 4.5, 4.6, Hình 4.1–4.3 và Bảng 5.1–5.3 tại Chương 4, 5."],
        ],
        col_widths_cm=[3.6, 3.2, 4.8, 4.4],
        bold_first=True,
    )

    # --------------------------------------------------------------------------
    # CHƯƠNG 3: DỮ LIỆU VÀ PHƯƠNG PHÁP
    # --------------------------------------------------------------------------
    add_chapter(doc, "CHƯƠNG 3: DỮ LIỆU VÀ PHƯƠNG PHÁP", page_break=True)

    add_h2(doc, "3.1. Cơ sở lý thuyết mô hình khối chống chịu mạng")
    add_p(doc,
          "Mô hình khối chống chịu mạng (Cyber Resilience Cube) do Hilger (2026) đề xuất được tổ chức theo ba chiều "
          "vuông góc với nhau, mỗi chiều có 4 mức độ, tạo thành 64 giao điểm riêng biệt [1]. Mục đích của cách phân "
          "chia này là biến khái niệm chống chịu vốn trừu tượng thành những mảnh nhỏ cụ thể để tổ chức có thể đặt câu "
          "hỏi đánh giá, phát hiện điểm mù và thống nhất ngôn ngữ trao đổi giữa đội kỹ thuật với cấp quản lý. Hình 3.1 "
          "minh họa cấu trúc tổng thể của mô hình gốc trong bài báo.")

    if CUBE_ORIG_PATH.exists():
        add_figure(
            doc, CUBE_ORIG_PATH, width_cm=7.2,
            caption="Hình 3.1: Mô hình Cyber Resilience Cube gồm 64 giao điểm của Hilger (2026) "
                    "(Nguồn: trích nguyên bản Hình 3 từ Hilger, 2026, DOI: 10.1093/cybsec/tyag011, giấy phép CC BY-NC-ND 4.0)"
        )

    add_p(doc,
          "Để thuận tiện cho việc trình bày theo ngôn ngữ nghiệp vụ tiếng Việt trong toàn bộ báo cáo và bài trình "
          "chiếu, Bảng 3.1 đối chiếu trực tiếp tên ba trục và bốn cấp độ gốc của Hilger (2026) với nhãn tiếng Việt "
          "được sử dụng. Cần lưu ý hai điểm thuật ngữ để tránh nhầm lẫn: thứ nhất, ở chiều Quy mô, \"Tổ chức\" chỉ "
          "phạm vi toàn doanh nghiệp sở hữu và vận hành hệ thống, khác với lĩnh vực \"Quản trị tổ chức\" ở chiều năng "
          "lực vốn nói về ngân sách, quy trình và phân công trách nhiệm; thứ hai, nhãn \"Đối tác\" được dùng gọn trong "
          "các ô mẫu là phần cụ thể hóa hẹp hơn của miền Xã hội và Thể chế (Social/Institutional) trong bài báo gốc, "
          "tập trung vào quan hệ hợp đồng, sự tin cậy và phối hợp ứng phó với nhà cung cấp bên ngoài.")

    add_academic_table(
        doc,
        caption="Bảng 3.1: Cấu trúc ba chiều của mô hình khối chống chịu mạng",
        headers=["Chiều phân tích", "Thuật ngữ gốc (Hilger, 2026)", "Nhãn tiếng Việt sử dụng", "Ý nghĩa quản trị"],
        rows=[
            ["Chiều 1: Giai đoạn\n(Thời gian)", "Plan and Prepare\nAbsorb\nRecover\nAdapt",
             "Chuẩn bị\nChống chịu\nPhục hồi\nThích nghi",
             "Theo dõi năng lực xuyên suốt trước, trong và sau khi sự cố xảy ra."],
            ["Chiều 2: Quy mô\n(Phạm vi)", "Component\nSystem\nOrganization\nEcosystem",
             "Thành phần\nHệ thống\nTổ chức\nHệ sinh thái",
             "Xác định phạm vi tác động từ một bộ phận nhỏ đến toàn doanh nghiệp và các bên liên quan."],
            ["Chiều 3: Lĩnh vực\n(Loại năng lực)", "Technical\nHuman\nOrganizational\nSocial / Institutional",
             "Kỹ thuật\nCon người\nQuản trị tổ chức\nĐối tác và thể chế",
             "Cân bằng giữa biện pháp kỹ thuật, kỹ năng nhân sự, quy trình nội bộ và phối hợp bên ngoài."],
        ],
        col_widths_cm=[3.1, 3.8, 3.6, 5.5],
        bold_first=True,
    )

    add_p(doc,
          "Bên cạnh ba trục chính trong Bảng 3.1, Hilger (2026) nhấn mạnh rằng bản thân một khối lập phương chỉ có giá "
          "trị khi tổ chức hiểu rõ sự liên kết giữa các mặt của nó [1]. Cụ thể, ở chiều Giai đoạn, năng lực Chuẩn bị "
          "giúp giảm xác suất bất ngờ trước sự cố; năng lực Chống chịu giúp giữ vững các hoạt động cốt lõi không bị sụp "
          "đổ ngay khi sự cố xảy ra; năng lực Phục hồi quyết định tốc độ đưa dịch vụ trở lại trạng thái bình thường; và "
          "năng lực Thích nghi biến bài học từ sự cố thành quy trình, hợp đồng và kiến trúc vững chắc hơn cho tương lai. "
          "Ở chiều Quy mô, một sự cố nhỏ ở cấp Thành phần (như một tài khoản bị lộ) có thể nhanh chóng lan sang cấp Hệ "
          "thống (cơ sở dữ liệu bán hàng), rồi làm gián đoạn toàn Tổ chức và kéo theo ảnh hưởng ra cả Hệ sinh thái gồm "
          "khách hàng, đối tác thanh toán và nhà cung cấp dịch vụ.")

    add_h2(doc, "3.2. Kịch bản doanh nghiệp mẫu và cơ sở chọn 8 ô trọng yếu")
    add_p(doc,
          "Theo khuyến nghị của Hilger (2026), mục tiêu khi áp dụng mô hình không phải là chấm điểm dàn trải toàn bộ "
          "64 ô mà là lựa chọn những giao điểm sát nhất với sứ mệnh và mức độ phơi nhiễm rủi ro của tổ chức [1]. Tiểu "
          "luận xây dựng một kịch bản giả lập có kiểm soát cho một doanh nghiệp cung cấp dịch vụ trực tuyến cỡ vừa và "
          "nhỏ. Đặc điểm nghiệp vụ của doanh nghiệp mẫu này là phụ thuộc lớn vào phần mềm nguồn mở và dịch vụ hạ tầng "
          "thuê ngoài, doanh thu gắn trực tiếp với tính sẵn sàng của hệ thống bán hàng trực tuyến, đội ngũ vận hành "
          "mỏng và trước đây chủ yếu mới đầu tư vào các biện pháp bảo mật cơ bản như xác thực tài khoản và cập nhật "
          "bản vá định kỳ.")
    add_p(doc,
          "Từ 64 ô của mô hình, tiểu luận chọn chủ đích 8 ô trọng yếu (ký hiệu từ Ô1 đến Ô8), chia đều 2 ô cho mỗi "
          "giai đoạn Chuẩn bị, Chống chịu, Phục hồi và Thích nghi. Cách chọn này bảo đảm danh sách đánh giá bao phủ "
          "đủ cả bốn quy mô từ Thành phần đến Hệ sinh thái, đồng thời có mặt đủ các yếu tố Kỹ thuật, Con người và Đối "
          "tác. Bảng 3.2 giải thích cụ thể bối cảnh nghiệp vụ và lý do lựa chọn từng ô trong kịch bản doanh nghiệp mẫu.")

    add_academic_table(
        doc,
        caption="Bảng 3.2: Bối cảnh nghiệp vụ và lý do chọn 8 ô trọng yếu cho doanh nghiệp mẫu",
        headers=["Mã và vị trí ô", "Vấn đề nghiệp vụ đang đối mặt", "Lý do đưa vào danh mục đánh giá"],
        rows=[
            ["Ô1: Chuẩn bị – Hệ sinh thái – Kỹ thuật",
             "Sử dụng nhiều phần mềm và thư viện bên ngoài nhưng chưa có danh mục kiểm tra trước khi cập nhật.",
             "Phản ánh trực tiếp rủi ro chuỗi cung ứng phần mềm tương tự các sự cố được Hilger (2026) cảnh báo."],
            ["Ô2: Chuẩn bị – Hệ thống – Con người",
             "Đội kỹ thuật và vận hành chưa được diễn tập định kỳ tình huống xử lý sự cố khẩn cấp.",
             "Thiếu huấn luyện con người làm kéo dài thời gian phản ứng ngay cả khi đã có công cụ giám sát."],
            ["Ô3: Chống chịu – Hệ thống – Kỹ thuật",
             "Mạng nội bộ chưa phân tách chặt giữa khu vực dữ liệu khách hàng với các máy chủ phục vụ khác.",
             "Nếu một điểm bị xâm nhập, kẻ tấn công dễ di chuyển ngang sang vùng dữ liệu quan trọng."],
            ["Ô4: Chống chịu – Thành phần – Kỹ thuật",
             "Hệ thống đã áp dụng xác thực hai bước và cập nhật bản vá định kỳ tương đối ổn định.",
             "Được giữ lại làm mốc đối chiếu để kiểm chứng xem mô hình có tránh đầu tư thừa vào nơi đã làm tốt."],
            ["Ô5: Phục hồi – Hệ thống – Kỹ thuật",
             "Có tạo bản sao lưu định kỳ nhưng hiếm khi diễn tập khôi phục thực tế để kiểm chứng chất lượng.",
             "Bản sao lưu chưa kiểm thử có nguy cơ lỗi khi gặp mã độc tống tiền hoặc sự cố phần cứng."],
            ["Ô6: Phục hồi – Tổ chức – Con người",
             "Phân công phối hợp giữa bộ phận kỹ thuật, kinh doanh và chăm sóc khách hàng khi có sự cố còn mờ nhạt.",
             "Sự cố kéo dài dễ gây rối loạn thông tin nội bộ và giảm niềm tin của khách hàng."],
            ["Ô7: Thích nghi – Tổ chức – Con người",
             "Sau mỗi trục trặc kỹ thuật nhỏ, nhóm thường xử lý xong rồi bỏ qua, chưa tổ chức họp rút kinh nghiệm.",
             "Không rút kinh nghiệm khiến các lỗi lặp lại và ngăn tổ chức nâng cao năng lực thích nghi."],
            ["Ô8: Thích nghi – Hệ sinh thái – Đối tác",
             "Phụ thuộc lớn vào nhà cung cấp hạ tầng ngoài nhưng hợp đồng chưa có cam kết thông báo sự cố rõ ràng.",
             "Đại diện cho nhóm rủi ro từ đối tác ngoài ranh giới quản trị trực tiếp của doanh nghiệp."],
        ],
        col_widths_cm=[3.9, 6.1, 6.0],
        bold_first=True,
    )

    add_h2(doc, "3.3. Bộ 4 tiêu chí và thang chấm điểm hiện trạng")
    add_p(doc,
          "Để lượng hóa mức độ cần ưu tiên của từng ô trong 8 ô đã chọn, tiểu luận sử dụng 4 tiêu chí nghiệp vụ: "
          "Ảnh hưởng hoạt động cốt lõi (C1), Mức độ thiếu hụt hiện tại (C2), Nguy cơ lan truyền sự cố (C3) và Tính "
          "khả thi triển khai (C4). Cả bốn tiêu chí đều được quy ước trên cùng thang điểm từ 1 đến 5 theo chiều dương, "
          "tức là điểm càng cao thì nhu cầu cần ưu tiên xử lý đối với ô đó càng lớn. Riêng với tiêu chí C4, điểm 5 "
          "biểu thị biện pháp dễ làm ngay, ít tốn chi phí và nguồn lực; còn điểm 1 biểu thị biện pháp đòi hỏi nhiều "
          "ngân sách, thời gian dài hoặc phụ thuộc đàm phán phức tạp với bên ngoài.")
    add_p(doc,
          "Việc đưa cả bốn tiêu chí về cùng chiều dương giúp người quản lý đọc điểm rất trực quan mà không phải đảo "
          "ngược thang đo khi cộng điểm. Trong đó, C1 và C3 phản ánh mức độ nghiêm trọng của hậu quả nếu sự cố xảy ra; "
          "C2 đo khoảng cách thực tế giữa hiện trạng doanh nghiệp với mức mong muốn; còn C4 đóng vai trò cân bằng về "
          "khả năng thực thi để nhận diện những hạng mục có thể triển khai sớm bằng nguồn lực sẵn có. Bảng 3.3 trình "
          "bày mốc mô tả gợi ý cho từng mức từ 1 đến 5 của bốn tiêu chí. Bộ mốc mô tả này được xây dựng để thuyết "
          "minh rõ ràng cho kịch bản giả lập của tiểu luận, chưa qua thẩm định thực địa trên nhiều doanh nghiệp.")

    add_academic_table(
        doc,
        caption="Bảng 3.3: Mô tả bốn tiêu chí đánh giá và thang chấm điểm từ 1 đến 5",
        headers=["Tiêu chí", "Mốc 1–2 điểm (Thấp / Khá thấp)", "Mốc 3 điểm (Trung bình)", "Mốc 4–5 điểm (Cao / Rất cao)"],
        rows=[
            ["C1: Ảnh hưởng hoạt động cốt lõi",
             "1: Chỉ gây bất tiện nội bộ rất nhỏ.\n2: Ảnh hưởng nhẹ tới quy trình phụ trợ, dịch vụ khách hàng vẫn chạy.",
             "3: Gây chậm hoặc gián đoạn một phần dịch vụ trong thời gian ngắn.",
             "4: Làm gián đoạn đáng kể dịch vụ chính.\n5: Làm ngưng trệ dịch vụ cốt lõi, thiệt hại lớn về doanh thu và uy tín."],
            ["C2: Mức độ thiếu hụt hiện tại",
             "1: Đã triển khai đầy đủ và kiểm tra định kỳ ổn định.\n2: Đã triển khai khá tốt, chỉ cần cải thiện nhỏ.",
             "3: Đã có biện pháp bước đầu nhưng thực hiện chưa đồng bộ hoặc chưa kiểm thử.",
             "4: Còn thiếu hụt rõ rệt ở khâu vận hành hoặc kiểm tra.\n5: Chưa triển khai hoặc hầu như không có kiểm soát rõ ràng."],
            ["C3: Nguy cơ lan truyền sự cố",
             "1: Tác động gói gọn trong một thiết bị riêng lẻ.\n2: Chỉ ảnh hưởng hạn chế tới một nhóm nhỏ nội bộ.",
             "3: Có khả năng ảnh hưởng sang một số hệ thống nội bộ liên kết gần.",
             "4: Dễ lan sang nhiều phân hệ nghiệp vụ trong doanh nghiệp.\n5: Dễ gây hiệu ứng dây chuyền sang toàn tổ chức, khách hàng và đối tác."],
            ["C4: Tính khả thi triển khai",
             "1: Rất khó làm ngay, tốn chi phí cao hoặc phụ thuộc đàm phán bên ngoài.\n2: Cần đầu tư ngân sách và thời gian chuẩn bị khá dài.",
             "3: Cần nguồn lực và thời gian ở mức vừa phải, có thể làm theo kế hoạch quý.",
             "4: Có thể chủ động làm bằng nhân lực nội bộ trong ngắn hạn.\n5: Rất thuận lợi về chi phí và nhân sự, triển khai được ngay."],
        ],
        col_widths_cm=[3.2, 4.3, 3.8, 4.7],
        bold_first=True,
    )

    add_p(doc,
          "Áp dụng bộ tiêu chí và mốc điểm trên vào tình huống doanh nghiệp dịch vụ trực tuyến mẫu, tiểu luận thu được "
          "bảng điểm hiện trạng của 8 ô trọng yếu như trình bày ở Bảng 3.4. Chẳng hạn, Ô1 (kiểm soát phần mềm từ bên "
          "thứ ba) nhận điểm 5 ở ba tiêu chí C1, C2, C3 do doanh nghiệp sử dụng nhiều thư viện ngoài nhưng chưa có "
          "danh mục kiểm tra, trong khi C4 chỉ đạt 2 điểm vì cần thời gian chuẩn hóa quy trình rà soát. Ngược lại, Ô4 "
          "(xác thực nhiều lớp và vá lỗi) đã được doanh nghiệp làm tương đối tốt nên mức thiếu hụt C2 chỉ là 2 điểm.")

    rows_33 = []
    for o in data["giao_diem"]:
        c1, c2, c3, c4 = o["diem"]
        rows_33.append([o["ma"], o["ten"], o["mo_ta"], str(c1), str(c2), str(c3), str(c4)])

    add_academic_table(
        doc,
        caption="Bảng 3.4: Danh mục 8 ô trọng yếu và điểm hiện trạng của doanh nghiệp mẫu",
        headers=["Mã", "Vị trí ô trong mô hình", "Nội dung đánh giá nghiệp vụ", "C1", "C2", "C3", "C4"],
        rows=rows_33,
        col_widths_cm=[1.1, 4.9, 6.0, 1.0, 1.0, 1.0, 1.0],
        center_cols=(0, 3, 4, 5, 6),
        bold_first=True,
    )

    add_h2(doc, "3.4. Phương pháp phân tích thứ bậc AHP và kiểm tra độ nhất quán")
    add_p(doc,
          "Nếu chỉ cộng bốn điểm C1, C2, C3, C4 rồi chia đều cho 4, mọi tiêu chí sẽ mặc nhiên được xem là quan trọng "
          "ngang nhau (mỗi tiêu chí 25%). Trong quản trị rủi ro thực tế, cách cào bằng này thường chưa hợp lý vì một "
          "lỗ hổng có thể làm tê liệt dịch vụ cốt lõi cần được coi trọng hơn yếu tố dễ triển khai. Do đó, tiểu luận "
          "dùng phương pháp phân tích thứ bậc AHP để tìm bộ trọng số khách quan thông qua ba bước rõ ràng.")
    add_p(doc,
          "Ở bước 1 (Lập bảng so sánh cặp), người đánh giá đặt từng cặp trong 4 tiêu chí lên bàn cân (tổng cộng 6 cặp "
          "độc lập) theo thang so sánh Saaty từ 1 đến 9 như trình bày ở Bảng 3.5. Các vị trí trên đường chéo chính luôn "
          "bằng 1 (một tiêu chí so với chính nó), còn nửa dưới bảng là giá trị nghịch đảo tương ứng (ví dụ nếu C1 quan "
          "trọng hơn C2 ở mức 2 thì C2 so với C1 là 1/2). Cần phân biệt rõ thang 1 đến 9 này chỉ dùng để so sánh các "
          "tiêu chí với nhau, khác với thang 1 đến 5 ở mục 3.3 dùng để chấm hiện trạng cho từng ô.")

    add_academic_table(
        doc,
        caption="Bảng 3.5: Thang so sánh cặp Saaty từ 1 đến 9 dùng trong đánh giá AHP",
        headers=["Mức độ", "Tên gọi mức so sánh", "Diễn giải ý nghĩa nghiệp vụ khi so sánh tiêu chí A với tiêu chí B"],
        rows=[
            ["1", "Quan trọng ngang nhau", "Hai tiêu chí đóng góp ngang nhau vào quyết định ưu tiên."],
            ["3", "Quan trọng hơn vừa phải", "Kinh nghiệm quản trị cho thấy tiêu chí A được ưu tiên hơn tiêu chí B ở mức vừa phải."],
            ["5", "Quan trọng hơn rõ rệt", "Tiêu chí A có vai trò nổi trội rõ ràng so với tiêu chí B."],
            ["7", "Rất quan trọng hơn", "Ưu thế của tiêu chí A so với tiêu chí B thể hiện rất mạnh trong thực tế vận hành."],
            ["9", "Quan trọng áp đảo", "Tiêu chí A được ưu tiên ở mức cao nhất có thể so với tiêu chí B."],
            ["2, 4, 6, 8", "Các mức trung gian", "Dùng khi người đánh giá muốn chọn nấc chuyển tiếp giữa hai mức lẻ kế cận."],
            ["1/2 đến 1/9", "Giá trị nghịch đảo", "Dùng khi tiêu chí B quan trọng hơn tiêu chí A (bảo đảm tính đối xứng nghịch đảo)."],
        ],
        col_widths_cm=[2.3, 4.3, 9.4],
        center_cols=(0,),
        bold_first=True,
    )

    add_p(doc,
          "Ở bước 2 (Chuẩn hóa và tìm trọng số), ta tính tổng của từng cột trong bảng so sánh 4 hàng 4 cột. Tiếp theo, "
          "chia từng ô trong bảng cho tổng cột chứa ô đó để thu được bảng đã chuẩn hóa. Trung bình cộng các giá trị "
          "trên mỗi hàng của bảng chuẩn hóa chính là trọng số của tiêu chí tương ứng (ký hiệu w1, w2, w3, w4), bảo "
          "đảm tổng bốn trọng số luôn bằng 1 (tức 100%).")
    add_p(doc,
          "Ở bước 3 (Kiểm tra độ nhất quán CR), do đánh giá của con người đôi khi có thể tự mâu thuẫn vòng tròn "
          "(ví dụ đánh giá A quan trọng hơn nhiều B, B quan trọng hơn nhiều C nhưng lại cho C quan trọng hơn A), AHP "
          "yêu cầu tính tỷ số nhất quán CR để kiểm chứng. Cụ thể, từ bảng so sánh gốc và bộ trọng số vừa tìm được, "
          "ta ước lượng giá trị riêng lớn nhất λmax bằng cách lấy tích bảng so sánh với vector trọng số rồi chia từng "
          "thành phần cho trọng số tương ứng và lấy trung bình. Sau đó tính chỉ số nhất quán theo công thức "
          "CI = (λmax - n) / (n - 1), với n = 4 là số tiêu chí. Cuối cùng, chia CI cho chỉ số ngẫu nhiên chuẩn RI "
          "tra theo Bảng 3.6 (với n = 4 thì RI = 0,90) để ra tỷ số nhất quán CR = CI / RI. Nếu CR nhỏ hơn 0,10, bảng "
          "so sánh được xem là hợp lý và đủ tin cậy; ngược lại, nếu CR từ 0,10 trở lên, người đánh giá phải rà soát "
          "và điều chỉnh lại bảng so sánh trước khi đi tiếp sang bước xếp hạng.")

    add_academic_table(
        doc,
        caption="Bảng 3.6: Chỉ số nhất quán ngẫu nhiên chuẩn RI theo số lượng tiêu chí",
        headers=["Số tiêu chí (n)", "1", "2", "3", "4", "5", "6", "7", "8"],
        rows=[
            ["Chỉ số ngẫu nhiên RI", "0,00", "0,00", "0,58", "0,90", "1,12", "1,24", "1,32", "1,41"],
        ],
        col_widths_cm=[4.0, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5, 1.5],
        center_cols=(1, 2, 3, 4, 5, 6, 7, 8),
        bold_first=True,
    )

    add_h2(doc, "3.5. Cách tính tổng điểm có trọng số và phân nhóm ưu tiên")
    add_p(doc,
          "Khi bộ trọng số AHP đã vượt qua kiểm tra nhất quán, điểm ưu tiên của mỗi ô được tính bằng cách nhân điểm "
          "từng tiêu chí với trọng số tương ứng rồi cộng lại, tương tự cách tính điểm trung bình môn học có hệ số:")
    add_p(doc,
          "Điểm ưu tiên = w1 × C1 + w2 × C2 + w3 × C3 + w4 × C4",
          size=13, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_before=4, space_after=6)
    add_p(doc,
          "Trong quá trình tính toán, chương trình sử dụng giá trị trọng số đầy đủ chưa làm tròn để giữ độ chính xác, "
          "sau đó hiển thị kết quả với 3 chữ số thập phân để dễ đọc. Các ô được sắp xếp giảm dần theo điểm ưu tiên; "
          "trường hợp hai ô bằng điểm nhau, quy ước ưu tiên ô có điểm Ảnh hưởng hoạt động cốt lõi (C1) cao hơn, tiếp "
          "đó mới xét theo thứ tự mã ô. Để giúp nhà quản lý dễ lập kế hoạch triển khai, tiểu luận áp dụng ba ngưỡng "
          "phân nhóm quy ước như sau: từ 4,20 điểm trở lên thuộc nhóm Ưu tiên cao (cần xử lý ngay); từ 3,60 đến dưới "
          "4,20 điểm thuộc nhóm Ưu tiên trung bình (lên kế hoạch cải thiện tiếp theo); và dưới 3,60 điểm thuộc nhóm "
          "Theo dõi. Song song đó, tiểu luận tính thêm điểm trung bình đều (mỗi tiêu chí 25%) trên cùng bộ điểm đầu "
          "vào để làm mốc đối chiếu trực quan.")

    add_h2(doc, "3.6. Kiến trúc mô hình, quy trình thực hiện và tình huống kiểm tra")
    add_p(doc,
          "Để nhìn bao quát mối liên kết giữa mục tiêu ra quyết định, 4 tiêu chí đánh giá và 8 ô trọng yếu trong mô "
          "hình khối chống chịu mạng, Hình 3.2 trình bày cấu trúc phân tầng ba lớp theo đúng nguyên tắc của phương "
          "pháp phân tích thứ bậc AHP. Tầng trên cùng xác định bài toán tìm các ô yếu và nguy hiểm nhất; tầng giữa gồm "
          "4 tiêu chí kèm trọng số sau kiểm định; còn tầng dưới cùng là 8 phương án ô được chấm điểm đồng bộ để đưa ra "
          "bảng xếp hạng cuối cùng.")

    fig33 = FIG_DIR / "hinh_3_3_cay_phan_cap_ahp.png"
    if fig33.exists():
        add_figure(
            doc, fig33, width_cm=15.6,
            caption="Hình 3.2: Kiến trúc phân tầng ba lớp của mô hình ra quyết định AHP"
        )

    add_p(doc,
          "Toàn bộ quy trình từ khâu chuẩn bị danh sách ô đến khâu xuất bảng xếp hạng ưu tiên và gợi ý hành động được "
          "tổ chức thành 4 bước khép kín như minh họa ở Hình 3.3. Điểm quan trọng của quy trình là chốt kiểm soát độ "
          "nhất quán ngay sau Bước 3: chỉ những bảng so sánh đạt CR nhỏ hơn 0,10 mới được phép chuyển sang Bước 4 để "
          "xếp hạng, còn các bảng mâu thuẫn sẽ được trả ngược về Bước 3 để điều chỉnh.")

    fig32 = FIG_DIR / "hinh_3_2_quy_trinh.png"
    if fig32.exists():
        add_figure(
            doc, fig32, width_cm=15.6,
            caption="Hình 3.3: Sơ đồ quy trình 4 bước của hệ hỗ trợ ra quyết định có nhánh kiểm tra nhất quán"
        )

    add_p(doc,
          "Để bảo đảm chương trình hỗ trợ vận hành tin cậy trong thực tế sử dụng, tiểu luận thiết kế ba tình huống "
          "kiểm tra cơ bản. Tình huống 1 chạy với bảng so sánh hợp lý của kịch bản doanh nghiệp mẫu để kiểm chứng "
          "trọng số, giá trị CR và bảng xếp hạng 8 ô. Tình huống 2 cố tình đưa vào một bảng so sánh bị mâu thuẫn vòng "
          "tròn để xác nhận hệ thống phát hiện đúng tỷ số CR lớn hơn 0,10 và chặn bước xếp hạng. Tình huống 3 thử "
          "nhập giá trị vượt ngoài thang đo chuẩn (nhập số 10 thay vì trong khoảng 1/9 đến 9) ở chế độ nhập liệu trực "
          "tiếp nhằm kiểm tra cơ chế từ chối dữ liệu sai và nhắc nhập lại.")

    # --------------------------------------------------------------------------
    # CHƯƠNG 4: KẾT QUẢ THỰC NGHIỆM
    # --------------------------------------------------------------------------
    add_chapter(doc, "CHƯƠNG 4: KẾT QUẢ THỰC NGHIỆM", page_break=True)

    add_h2(doc, "4.1. Kết quả so sánh tiêu chí và tính trọng số AHP")
    add_p(doc,
          "Trong kịch bản doanh nghiệp dịch vụ trực tuyến mẫu, thứ tự quan tâm của người quản lý được xác định theo "
          "hướng bảo vệ tính liên tục của dịch vụ trước tiên: Ảnh hưởng hoạt động cốt lõi (C1) được đặt cao nhất, kế "
          "đến là Mức độ thiếu hụt hiện tại (C2), tiếp theo là Nguy cơ lan truyền sự cố (C3) và cuối cùng là Tính khả "
          "thi triển khai (C4). Dựa trên định hướng đó, bảng so sánh cặp 4 tiêu chí được thiết lập như Bảng 4.1 (trong "
          "dữ liệu tính toán, các giá trị phân số 1/3 được lưu ở dạng thập phân 4 chữ số 0,3333 để thống nhất khi chạy "
          "chương trình).")

    add_academic_table(
        doc,
        caption="Bảng 4.1: Bảng so sánh từng cặp mức độ quan trọng giữa 4 tiêu chí",
        headers=["Tiêu chí", "C1", "C2", "C3", "C4"],
        rows=[
            ["C1: Ảnh hưởng hoạt động cốt lõi", "1",   "2",   "3",   "4"],
            ["C2: Mức độ thiếu hụt hiện tại",   "1/2", "1",   "2",   "3"],
            ["C3: Nguy cơ lan truyền sự cố",    "1/3", "1/2", "1",   "2"],
            ["C4: Tính khả thi triển khai",     "1/4", "1/3", "1/2", "1"],
        ],
        col_widths_cm=[6.4, 2.4, 2.4, 2.4, 2.4],
        center_cols=(1, 2, 3, 4),
        bold_first=True,
    )

    # Tính toán ma trận chuẩn hóa từng cột trực tiếp từ dữ liệu gốc
    mat_g = data["ma_tran_ahp"]
    col_sums = [sum(mat_g[r][c] for r in range(4)) for c in range(4)]
    c_names_short = [
        "C1: Ảnh hưởng cốt lõi",
        "C2: Mức độ thiếu hụt",
        "C3: Nguy cơ lan truyền",
        "C4: Tính khả thi",
    ]
    rows_42 = []
    for r in range(4):
        norm_vals = [mat_g[r][c] / col_sums[c] for c in range(4)]
        rows_42.append([
            c_names_short[r],
            fmt_vn(norm_vals[0], 4),
            fmt_vn(norm_vals[1], 4),
            fmt_vn(norm_vals[2], 4),
            fmt_vn(norm_vals[3], 4),
            fmt_vn(w[r], 3),
        ])
    rows_42.append([
        "Tổng cột chuẩn hóa",
        "1,0000", "1,0000", "1,0000", "1,0000", "1,000"
    ])

    add_p(doc,
          "Minh họa cách tính thủ công đối với cột C1: tổng cột C1 bằng 1 + 0,5 + 0,3333 + 0,25 = 2,0833. Khi chia "
          "từng phần tử của cột C1 cho 2,0833, ta thu được bốn giá trị chuẩn hóa lần lượt là 0,4800; 0,2400; 0,1600 "
          "và 0,1200. Thực hiện tương tự cho ba cột còn lại rồi lấy trung bình cộng từng hàng, ta thu được ma trận "
          "chuẩn hóa đầy đủ tại Bảng 4.2 và bảng tổng hợp trọng số kèm kiểm định độ nhất quán tại Bảng 4.3.")

    add_academic_table(
        doc,
        caption="Bảng 4.2: Ma trận chuẩn hóa theo cột và trọng số của 4 tiêu chí",
        headers=["Tiêu chí", "Cột C1", "Cột C2", "Cột C3", "Cột C4", "Trọng số (TB hàng)"],
        rows=rows_42,
        col_widths_cm=[4.5, 2.1, 2.1, 2.1, 2.1, 3.1],
        center_cols=(1, 2, 3, 4, 5),
        bold_first=True,
    )

    add_academic_table(
        doc,
        caption="Bảng 4.3: Trọng số tiêu chí và kết quả kiểm tra độ nhất quán AHP",
        headers=["Tiêu chí / Chỉ số kiểm tra", "Giá trị tính được", "Tỷ trọng / Ý nghĩa"],
        rows=[
            ["C1: Ảnh hưởng hoạt động cốt lõi (w1)", fmt_vn(w[0], 3), f"{fmt_vn(w[0]*100, 1)}% (Cao nhất)"],
            ["C2: Mức độ thiếu hụt hiện tại (w2)",   fmt_vn(w[1], 3), f"{fmt_vn(w[1]*100, 1)}% (Đứng thứ hai)"],
            ["C3: Nguy cơ lan truyền sự cố (w3)",    fmt_vn(w[2], 3), f"{fmt_vn(w[2]*100, 1)}% (Đứng thứ ba)"],
            ["C4: Tính khả thi triển khai (w4)",     fmt_vn(w[3], 3), f"{fmt_vn(w[3]*100, 1)}% (Thấp nhất)"],
            ["Giá trị riêng lớn nhất (λmax)",        fmt_vn(kq_ahp["lambda_max"], 4), "Gần sát giá trị lý tưởng n = 4"],
            ["Chỉ số nhất quán (CI)",                fmt_vn(kq_ahp["ci"], 4), "Tính theo công thức (λmax - 4) / 3"],
            ["Chỉ số ngẫu nhiên (RI, với n = 4)",    fmt_vn(kq_ahp["ri"], 2), "Hằng số chuẩn Saaty cho 4 tiêu chí"],
            ["Tỷ số nhất quán (CR = CI / RI)",       fmt_vn(kq_ahp["cr"], 4), "Hợp lệ (nhỏ hơn ngưỡng 0,10)"],
        ],
        col_widths_cm=[6.5, 3.2, 6.3],
        center_cols=(1,),
        bold_first=True,
    )

    add_p(doc,
          "Kết quả ở Bảng 4.2 và Bảng 4.3 trả lời trực tiếp cho Câu hỏi nghiên cứu 1: hai tiêu chí Ảnh hưởng hoạt động "
          "cốt lõi (46,6%) và Mức độ thiếu hụt hiện tại (27,7%) chiếm gần ba phần tư tổng tỷ trọng ra quyết định "
          "(74,3%). Tỷ số nhất quán CR đạt 0,0115 (tương đương 1,15%), thấp hơn rất nhiều so với giới hạn 0,10, khẳng "
          "định bảng so sánh cặp có độ nhất quán cao và đủ điều kiện sử dụng cho bước tính điểm xếp hạng.")

    add_h2(doc, "4.2. Kết quả tính điểm chi tiết và xếp hạng 8 ô trọng yếu")
    add_p(doc,
          "Sử dụng bộ trọng số đã kiểm định nhân với điểm hiện trạng ở Bảng 3.4, điểm ưu tiên của từng ô được tính "
          "minh bạch. Chẳng hạn, với Ô1 (Chuẩn bị, Hệ sinh thái, Kỹ thuật) có bộ điểm là (5, 5, 5, 2), tổng điểm có "
          "trọng số trước khi làm tròn đạt 4,7121 và được hiển thị là 4,712 điểm:")
    add_p(doc,
          "Điểm Ô1 = 0,466 × 5 + 0,277 × 5 + 0,161 × 5 + 0,096 × 2 = 4,712",
          size=13, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, indent=0, space_before=2, space_after=6)
    add_p(doc,
          "Để người đọc dễ kiểm chứng mức đóng góp cụ thể của từng tiêu chí vào điểm số cuối cùng, Bảng 4.4 trình bày "
          "đầy đủ bốn thành phần tích số w1×C1, w2×C2, w3×C3, w4×C4 của tất cả 8 ô, đồng thời tính chênh lệch giữa "
          "điểm AHP với điểm trung bình đều. Tiếp đó, Bảng 4.5 tổng hợp bảng xếp hạng hoàn chỉnh kèm phân tầng và "
          "hướng xử lý nghiệp vụ đề xuất.")

    rows_44 = []
    for o in ranked:
        d1, d2, d3, d4 = o["diem"]
        c1v, c2v, c3v, c4v = w[0] * d1, w[1] * d2, w[2] * d3, w[3] * d4
        diff = o["diem_uu_tien"] - o["tb"]
        diff_str = f"+{fmt_vn(diff, 3)}" if diff > 0.0005 else (fmt_vn(diff, 3) if abs(diff) >= 0.0005 else "0,000")
        rows_44.append([
            f"Hạng {o['hang']}",
            o["ma"],
            fmt_vn(c1v, 3),
            fmt_vn(c2v, 3),
            fmt_vn(c3v, 3),
            fmt_vn(c4v, 3),
            fmt_vn(o["diem_uu_tien"], 3),
            fmt_vn(o["tb"], 2),
            diff_str,
        ])

    add_academic_table(
        doc,
        caption="Bảng 4.4: Chi tiết điểm thành phần có trọng số của 8 ô trọng yếu",
        headers=["Hạng", "Mã ô", "w1×C1", "w2×C2", "w3×C3", "w4×C4", "Điểm AHP", "TB đều", "Chênh lệch"],
        rows=rows_44,
        col_widths_cm=[1.7, 1.3, 1.8, 1.8, 1.8, 1.8, 2.0, 1.7, 2.1],
        center_cols=(0, 1, 2, 3, 4, 5, 6, 7, 8),
        bold_first=True,
    )

    rows_45 = []
    for o in ranked:
        muc_gon = "Ưu tiên cao" if "cao" in o["muc"] else ("Trung bình" if "trung bình" in o["muc"] else "Theo dõi")
        rows_45.append([
            f"Hạng {o['hang']}",
            f"{o['ma']}: {o['ten']}",
            fmt_vn(o["diem_uu_tien"], 3),
            fmt_vn(o["tb"], 2),
            muc_gon,
            o["goi_y"],
        ])

    add_academic_table(
        doc,
        caption="Bảng 4.5: Kết quả xếp hạng ưu tiên 8 ô trọng yếu và đề xuất xử lý",
        headers=["Hạng", "Ô đánh giá trong mô hình", "Điểm AHP", "TB đều", "Phân tầng", "Hướng xử lý đề xuất"],
        rows=rows_45,
        col_widths_cm=[1.5, 3.9, 1.8, 1.5, 1.9, 5.4],
        center_cols=(0, 2, 3, 4),
        bold_first=True,
    )

    add_p(doc,
          "Theo ngưỡng phân nhóm đã thiết lập ở Chương 3, 8 ô trọng yếu được tách rõ thành 3 nhóm: nhóm Ưu tiên cao "
          "(3 ô gồm Ô1 đạt 4,712; Ô5 đạt 4,466 và Ô3 đạt 4,435), nhóm Ưu tiên trung bình (3 ô gồm Ô8 đạt 4,150; Ô7 "
          "đạt 4,116 và Ô2 đạt 3,935) và nhóm Theo dõi (2 ô gồm Ô4 đạt 3,381 và Ô6 đạt 3,000). Hình 4.1 ghi lại kết "
          "quả chạy thực tế từ chương trình hỗ trợ, cho thấy toàn bộ giá trị trọng số, tỷ số CR và bảng xếp hạng đều "
          "trùng khớp hoàn toàn với Bảng 4.3 và Bảng 4.5.")

    fig42 = FIG_DIR / "hinh_4_2_ket_qua_xep_hang.png"
    if fig42.exists():
        add_figure(
            doc, fig42, width_cm=15.6,
            caption="Hình 4.1: Kết quả chạy thực tế phần tính trọng số AHP và xếp hạng 8 ô trọng yếu"
        )

    add_p(doc,
          "Để trực quan hóa cơ cấu đóng góp của từng tiêu chí trong Bảng 4.4, Hình 4.2 biểu diễn dạng thanh ngang xếp "
          "chồng cho cả 8 ô. Nhìn vào biểu đồ có thể nhận thấy phần màu xanh đậm (C1: Ảnh hưởng hoạt động cốt lõi) "
          "và phần màu xanh nhạt (C2: Mức độ thiếu hụt hiện tại) tạo nên khung điểm chủ đạo quyết định ô nào vượt qua "
          "ngưỡng Ưu tiên cao 4,20 điểm, trong khi phần màu vàng cam (C4: Tính khả thi) chỉ đóng vai trò điều chỉnh "
          "tinh giữa các ô có mức nguy hiểm ngang nhau.")

    fig_stack = FIG_DIR / "hinh_4_3_phan_ra_dong_gop.png"
    if fig_stack.exists():
        add_figure(
            doc, fig_stack, width_cm=15.6,
            caption="Hình 4.2: Biểu đồ phân rã mức đóng góp của 4 tiêu chí vào tổng điểm ưu tiên"
        )

    add_h2(doc, "4.3. Đối chiếu phương án có trọng số với tính trung bình đều")
    add_p(doc,
          "Để làm rõ tác dụng của việc áp dụng trọng số AHP, Hình 4.3 biểu diễn song song điểm ưu tiên có trọng số "
          "(cột màu xanh dương) và điểm trung bình đều không trọng số (cột màu xanh lá có gạch chéo) theo đúng thứ tự "
          "xếp hạng từ Ô1 đến Ô6 của phương án AHP.")

    fig41 = FIG_DIR / "hinh_4_1_bieu_do_so_sanh.png"
    if fig41.exists():
        add_figure(
            doc, fig41, width_cm=15.6,
            caption="Hình 4.3: Biểu đồ so sánh điểm ưu tiên có trọng số AHP với tính trung bình đều"
        )

    add_p(doc,
          "Nhìn vào Bảng 4.5 và Hình 4.3, hai điểm khác biệt đáng chú ý hiện ra rất rõ. Thứ nhất, ở phương án tính "
          "trung bình đều, hiện tượng đồng điểm xảy ra khá dày: Ô1 và Ô5 cùng đạt 4,25 điểm nên không tách biệt được "
          "ô nào cấp bách hơn; tương tự, ba ô Ô3, Ô7 và Ô2 đều cùng đạt 4,00 điểm dù mức độ nguy hiểm rất khác nhau "
          "(Ô3 có ảnh hưởng cốt lõi và nguy cơ lan truyền đều ở mức 5, trong khi Ô2 chỉ ở mức 4 và 3). Khi áp dụng "
          "trọng số AHP, toàn bộ 8 ô đều có mức điểm phân tách rõ ràng, giúp nhà quản lý dễ chốt thứ tự thực hiện.")
    add_p(doc,
          "Thứ hai, sự thay đổi vị trí rõ nét nhất thuộc về Ô8 (Thích nghi, Hệ sinh thái, Đối tác). Nếu tính trung "
          "bình đều, Ô8 chỉ đạt 3,75 điểm và đứng ở vị trí thứ 6 (có tới 5 ô điểm cao hơn gồm Ô1, Ô5, Ô3, Ô7 và Ô2). "
          "Tuy nhiên, dưới bộ trọng số AHP, điểm của Ô8 tăng lên 4,150 và vươn lên hạng 4 (vẫn thuộc nhóm Ưu tiên "
          "trung bình nhưng đứng sát nhóm Ưu tiên cao), vượt qua cả Ô7 và Ô2. Bảng 4.6 đối chiếu đầy đủ vị trí của "
          "từng ô giữa hai phương pháp, trả lời trọn vẹn Câu hỏi nghiên cứu 2.")

    # Tính thứ hạng theo TB đều (đồng điểm cùng hạng để phản ánh trung thực)
    tb_sorted_vals = sorted([o["tb"] for o in ranked], reverse=True)
    rows_46 = []
    explain_shift = {
        "Ô1": "Tách rõ ngôi đầu khỏi Ô5 nhờ điểm lan truyền C3 đạt tối đa 5.",
        "Ô5": "Giữ vững vị trí thứ hai trong nhóm Ưu tiên cao, dễ triển khai sớm.",
        "Ô3": "Tách khỏi nhóm đồng điểm 4,00 và tăng vượt lên nhóm Ưu tiên cao.",
        "Ô8": "Tăng mạnh nhất (từ vị trí 6 lên hạng 4) do C4 thấp không còn kéo tụt điểm.",
        "Ô7": "Lùi nhẹ sau Ô8 vì nguy cơ lan truyền C3 thấp hơn (3 so với 5).",
        "Ô2": "Giảm bậc từ nhóm đồng hạng 3 xuống hạng 6 vì điểm C4 cao (5) giảm tỷ trọng.",
        "Ô4": "Giữ nguyên vị trí thứ 7 do doanh nghiệp đã triển khai khá tốt (C2 = 2).",
        "Ô6": "Giữ nguyên vị trí cuối bảng do cả bốn tiêu chí đều ở mức trung bình 3.",
    }
    for o in ranked:
        tb_rank = tb_sorted_vals.index(o["tb"]) + 1
        tb_count = tb_sorted_vals.count(o["tb"])
        tb_lbl = f"Đồng hạng {tb_rank}" if tb_count > 1 else f"Hạng {tb_rank}"
        rows_46.append([
            o["ma"],
            f"{fmt_vn(o['tb'], 2)} ({tb_lbl})",
            f"{fmt_vn(o['diem_uu_tien'], 3)} (Hạng {o['hang']})",
            explain_shift[o["ma"]],
        ])

    add_academic_table(
        doc,
        caption="Bảng 4.6: Đối chiếu chi tiết thứ hạng giữa AHP và tính trung bình đều",
        headers=["Mã ô", "Kết quả trung bình đều", "Kết quả có trọng số AHP", "Nhận xét về sự thay đổi thứ hạng"],
        rows=rows_46,
        col_widths_cm=[1.5, 3.8, 3.8, 6.9],
        center_cols=(0,),
        bold_first=True,
    )

    add_h2(doc, "4.4. Kết quả kiểm tra các tình huống đánh giá không hợp lý")
    add_p(doc,
          "Bên cạnh trường hợp hợp lệ ở mục 4.1, tiểu luận tiến hành chạy kiểm tra hai tình huống dữ liệu không hợp "
          "lệ nhằm trả lời Câu hỏi nghiên cứu 3. Ở tình huống ma trận mâu thuẫn, bảng so sánh được nhập cố tình tạo "
          "mâu thuẫn vòng tròn như trình bày ở Bảng 4.7: đánh giá C1 vượt trội C2 ở mức 9, C2 vượt trội C3 ở mức 9, "
          "nhưng lại đánh giá C3 vượt trội C1 ở mức 5. Chương trình tính được chỉ số nhất quán CI = 1,5857 và tỷ số "
          "nhất quán CR = 1,7619 (lớn hơn rất nhiều so với ngưỡng 0,10), lập tức hiển thị thông báo không hợp lệ và "
          "dừng quy trình xếp hạng.")

    add_academic_table(
        doc,
        caption="Bảng 4.7: Bảng so sánh cặp mâu thuẫn vòng tròn dùng trong kiểm tra lỗi",
        headers=["Tiêu chí", "C1", "C2", "C3", "C4"],
        rows=[
            ["C1: Ảnh hưởng hoạt động cốt lõi", "1",   "9",   "1/5", "3"],
            ["C2: Mức độ thiếu hụt hiện tại",   "1/9", "1",   "9",   "2"],
            ["C3: Nguy cơ lan truyền sự cố",    "5",   "1/9", "1",   "4"],
            ["C4: Tính khả thi triển khai",     "1/3", "1/2", "1/4", "1"],
        ],
        col_widths_cm=[6.4, 2.4, 2.4, 2.4, 2.4],
        center_cols=(1, 2, 3, 4),
        bold_first=True,
    )

    add_p(doc,
          "Ở tình huống nhập sai thang đo, khi thử nhập giá trị 10 ở chế độ nhập liệu trực tiếp, chương trình từ chối "
          "ngay và yêu cầu người dùng nhập lại trong đúng khoảng từ 1/9 đến 9. Toàn bộ kết quả kiểm tra ba tình huống "
          "được tóm tắt trong Bảng 4.8 và minh họa thực tế tại Hình 4.4.")

    add_academic_table(
        doc,
        caption="Bảng 4.8: Tổng hợp kết quả kiểm tra ba tình huống dữ liệu đầu vào",
        headers=["Tình huống kiểm tra", "Nội dung dữ liệu đầu vào", "Tỷ số CR", "Phản hồi của hệ thống"],
        rows=[
            ["1. Đánh giá hợp lý\n(Kịch bản chính)",
             "So sánh nhất quán theo thứ tự C1 > C2 > C3 > C4.",
             fmt_vn(kq_ahp["cr"], 4),
             "Hợp lệ (CR < 0,10); chấp nhận trọng số và xuất bảng xếp hạng 8 ô."],
            ["2. Đánh giá mâu thuẫn\n(Thử nghiệm lỗi)",
             "C1 hơn nhiều C2 (9), C2 hơn nhiều C3 (9) nhưng C3 lại hơn C1 (5).",
             fmt_vn(kq_loi["cr"], 4),
             "Không hợp lệ (CR ≥ 0,10); cảnh báo mâu thuẫn và yêu cầu điều chỉnh lại."],
            ["3. Nhập sai thang đo\n(Thử nghiệm nhập tay)",
             "Nhập giá trị 10 vượt ngoài thang so sánh Saaty từ 1/9 đến 9.",
             "Không tính",
             "Từ chối giá trị và nhắc nhập lại đúng khoảng cho phép."],
        ],
        col_widths_cm=[3.5, 5.2, 2.0, 5.3],
        center_cols=(2,),
        bold_first=True,
    )

    fig43 = FIG_DIR / "hinh_4_3_kiem_tra_loi.png"
    if fig43.exists():
        add_figure(
            doc, fig43, width_cm=14.4,
            caption="Hình 4.4: Kết quả chạy thực tế kiểm tra hai tình huống đánh giá không hợp lệ (hai lần chạy độc lập)"
        )

    add_p(doc,
          "Một chi tiết nhỏ được ghi nhận khi đối chiếu hai chế độ chạy là ở chế độ nhập tay, các giá trị nghịch đảo "
          "như 1/3 được tính đầy đủ nhiều chữ số thập phân thay vì làm tròn 4 chữ số như trong bảng dữ liệu cố định, "
          "nên có thể tạo chênh lệch rất nhỏ ở chữ số thập phân cuối cùng nhưng không làm thay đổi thứ hạng các ô.")

    # --------------------------------------------------------------------------
    # CHƯƠNG 5: THẢO LUẬN
    # --------------------------------------------------------------------------
    add_chapter(doc, "CHƯƠNG 5: THẢO LUẬN", page_break=True)

    add_h2(doc, "5.1. Phân tích toàn diện ba nhóm ưu tiên trong bảng xếp hạng")
    add_p(doc,
          "Kết quả xếp hạng cho thấy ba ô thuộc nhóm Ưu tiên cao gồm Ô1 (4,712 điểm), Ô5 (4,466 điểm) và Ô3 (4,435 "
          "điểm) đều có đặc điểm chung là gắn trực tiếp với nguy cơ làm ngưng trệ hoạt động kinh doanh cốt lõi (cả ba "
          "đều có C1 bằng 5). Ô1 (kiểm soát phần mềm và thành phần từ bên thứ ba) đứng đầu bảng với khoảng cách khá "
          "rõ do đồng thời đạt điểm tối đa 5 ở ba tiêu chí quan trọng nhất là ảnh hưởng cốt lõi, mức độ thiếu hụt và "
          "nguy cơ lan truyền. Kết quả này phản ánh đúng cảnh báo của Hilger (2026) từ vụ việc XZ Utils rằng các lỗ "
          "hổng nằm ở phần mềm phụ thuộc bên ngoài thường khó phát hiện nhưng lại có sức lan tỏa rất rộng [1].")
    add_p(doc,
          "Giữa hai vị trí kế tiếp là Ô5 (dự phòng và kiểm tra khôi phục bản sao lưu) và Ô3 (phân tách vùng mạng), "
          "khoảng cách điểm chỉ là 0,031 (4,466 so với 4,435). Hai ô này cùng có điểm ảnh hưởng cốt lõi là 5 và mức "
          "thiếu hụt là 4; Ô5 thấp hơn Ô3 một điểm ở nguy cơ lan truyền (4 so với 5) nhưng lại cao hơn hai điểm ở tính "
          "khả thi triển khai (4 so với 2). Nhờ chênh lệch ở yếu tố khả thi, Ô5 nhỉnh hơn Ô3 một khoảng rất nhỏ. Tuy "
          "nhiên, xét trên góc độ quản lý thực tế, khoảng cách 0,031 điểm quá sít sao để tách cứng thứ tự tuyệt đối; "
          "doanh nghiệp nên xem cả Ô5 và Ô3 nằm chung một nhóm việc khẩn cấp, trong đó Ô5 có thể triển khai sớm hơn "
          "vì dễ thực hiện bằng nhân lực nội bộ trong khi vẫn chuẩn bị ngân sách cho Ô3.")
    add_p(doc,
          "Ở nhóm Ưu tiên trung bình gồm Ô8 (4,150 điểm), Ô7 (4,116 điểm) và Ô2 (3,935 điểm), điểm đáng lưu ý là cả "
          "ba ô đều thuộc khía cạnh phi kỹ thuật thuần túy gồm đối tác bên ngoài và năng lực con người. Điểm số của "
          "Ô8 và Ô7 nằm khá sát ngưỡng 4,20 điểm, cho thấy sau khi giải quyết xong ba điểm nóng kỹ thuật ở nhóm đầu, "
          "doanh nghiệp cần nhanh chóng chuyển sang rà soát hợp đồng nhà cung cấp (Ô8) và chuẩn hóa quy trình họp rút "
          "kinh nghiệm sau sự cố (Ô7) thay vì tiếp tục mua thêm thiết bị mới.")
    add_p(doc,
          "Ở nhóm Theo dõi gồm Ô4 (3,381 điểm) và Ô6 (3,000 điểm), vị trí áp chót của Ô4 (xác thực nhiều lớp và cập "
          "nhật bản vá) mang một hàm ý quản trị rất đáng giá. Thông thường, khi nói đến an toàn thông tin, nhiều đơn "
          "vị sẽ nghĩ ngay đến xác thực tài khoản và vá lỗi phần mềm. Tuy nhiên, trong kịch bản doanh nghiệp mẫu, hạng "
          "mục này đã được làm tương đối ổn định nên mức thiếu hụt chỉ là 2 điểm. Việc hệ thống xếp Ô4 xuống hạng 7 "
          "chứng minh mô hình giúp doanh nghiệp tránh lãng phí nguồn lực vào những hạng mục vốn đã làm tốt, tập trung "
          "ngân sách cho các khoảng trống thực sự nguy hiểm hơn.")

    add_h2(doc, "5.2. Tác động của trọng số và kịch bản thay đổi ưu tiên ngân sách")
    add_p(doc,
          "Trường hợp dịch chuyển của Ô8 (Thích nghi, Hệ sinh thái, Đối tác) từ vị trí thứ 6 lên hạng 4 cho thấy rõ "
          "giá trị thực tiễn của bộ trọng số AHP. Ô8 mô tả việc rà soát hợp đồng minh bạch và phương án dự phòng với "
          "nhà cung cấp hạ tầng, có mức thiếu hụt rất cao (C2 = 5) và nguy cơ lan truyền lớn (C3 = 5), nhưng tính khả "
          "thi lại rất thấp (C4 = 1) vì đòi hỏi đàm phán pháp lý và phương án chuyển đổi nhà cung cấp.")
    add_p(doc,
          "Ở cách tính trung bình đều, do C4 chiếm tới 25% tổng điểm nên điểm khả thi thấp kéo mạnh tổng điểm của Ô8 "
          "xuống còn 3,75, khiến rủi ro này bị xếp sau cả Ô2 (đào tạo nhân sự) dù Ô2 có mức thiếu hụt và lan truyền "
          "thấp hơn. Khi chuyển sang bộ trọng số AHP, tỷ trọng của C4 giảm xuống còn 9,6% nên sự khó khăn trong triển "
          "khai không còn che lấp mức độ nguy hiểm của rủi ro đối tác. Điều này đồng nhất với nhận định trong bài báo "
          "Hilger (2026) rằng nếu doanh nghiệp chỉ đánh giá dựa trên những việc dễ kiểm soát kỹ thuật trước mắt thì "
          "các rủi ro ở cấp hệ sinh thái và thích nghi rất dễ trở thành điểm mù [1].")

    # Kịch bản thảo luận minh họa: doanh nghiệp eo hẹp ngân sách, đưa C4 (Tính khả thi) lên mức ưu tiên thứ 2 (27,7%)
    mat_budget = [
        [1.0,    3.0,    4.0,    2.0],
        [0.3333, 1.0,    2.0,    0.5],
        [0.25,   0.5,    1.0,    0.3333],
        [0.5,    2.0,    3.0,    1.0],
    ]
    kq_budget = dss_cli.tinh_ahp(mat_budget)
    ranked_budget = dss_cli.xep_hang_uu_tien(data["giao_diem"], kq_budget["trong_so"])
    wb = kq_budget["trong_so"]
    rank_main_map = {o["ma"]: o for o in ranked}

    add_p(doc,
          "Ngược lại, để kiểm chứng tính linh hoạt của mô hình khi bối cảnh quản trị thay đổi, tiểu luận xem xét thêm "
          "một tình huống thảo luận minh họa: giả sử doanh nghiệp rơi vào giai đoạn ngân sách eo hẹp và ban lãnh đạo "
          "muốn ưu tiên mạnh hơn cho các biện pháp dễ triển khai nhanh (đặt thứ tự ưu tiên tiêu chí là C1 > C4 > C2 > "
          "C3). Khi nhập bảng so sánh cặp theo thứ tự này, bộ trọng số thu được vẫn đạt tỷ số nhất quán hợp lệ "
          f"CR = {fmt_vn(kq_budget['cr'], 4)} (nhỏ hơn 0,10), với trọng số của Ảnh hưởng cốt lõi là {fmt_vn(wb[0]*100, 1)}%, "
          f"Tính khả thi tăng lên {fmt_vn(wb[3]*100, 1)}%, Mức độ thiếu hụt là {fmt_vn(wb[1]*100, 1)}% và Nguy cơ lan truyền là "
          f"{fmt_vn(wb[2]*100, 1)}%. Bảng 5.1 so sánh trực tiếp thứ hạng giữa kịch bản chính (ưu tiên rủi ro) và kịch bản "
          "minh họa (ưu tiên giải pháp làm nhanh).")

    rows_51 = []
    for ob in ranked_budget:
        om = rank_main_map[ob["ma"]]
        delta = om["hang"] - ob["hang"]
        delta_str = f"Tăng {delta} bậc" if delta > 0 else (f"Giảm {abs(delta)} bậc" if delta < 0 else "Giữ nguyên")
        rows_51.append([
            ob["ma"],
            f"{fmt_vn(om['diem_uu_tien'], 3)} (Hạng {om['hang']})",
            f"{fmt_vn(ob['diem_uu_tien'], 3)} (Hạng {ob['hang']})",
            delta_str,
        ])

    add_academic_table(
        doc,
        caption="Bảng 5.1: So sánh xếp hạng khi doanh nghiệp thay đổi ưu tiên ngân sách",
        headers=["Mã ô", "Kịch bản chính (Ưu tiên rủi ro)", "Kịch bản thảo luận (Ưu tiên khả thi)", "Thay đổi vị trí"],
        rows=rows_51,
        col_widths_cm=[1.8, 5.2, 5.4, 3.6],
        center_cols=(0, 3),
        bold_first=True,
    )

    add_p(doc,
          "Kết quả ở Bảng 5.1 minh họa rõ cách hệ hỗ trợ ra quyết định phản ứng hợp lý theo mục tiêu của người quản lý: "
          "khi yếu tố dễ triển khai (C4) được nâng tỷ trọng lên 27,7%, Ô5 (diễn tập sao lưu, C4 = 4) vươn lên vị trí "
          "số 1 và Ô2 (đào tạo nhân sự, C4 = 5) tăng 4 bậc lên hạng 2 (4,181 điểm), trong khi các hạng mục tốn nhiều "
          "thời gian đàm phán và đầu tư hạ tầng như Ô8 (C4 = 1) lùi xuống hạng 7 hay Ô3 (C4 = 2) lùi xuống hạng 5. Như "
          "vậy, mô hình không áp đặt một thứ tự cứng nhắc cho mọi doanh nghiệp mà cho phép phản ánh minh bạch khẩu vị "
          "rủi ro và năng lực tài chính từng giai đoạn.")

    add_h2(doc, "5.3. Đề xuất kế hoạch hành động và lộ trình triển khai ba giai đoạn")
    add_p(doc,
          "Một bảng xếp hạng chỉ thực sự có ý nghĩa khi được chuyển hóa thành công việc cụ thể, có người chịu trách "
          "nhiệm và có dấu hiệu kiểm chứng hoàn thành. Dựa trên kết quả kịch bản chính ở Chương 4, Bảng 5.2 đề xuất "
          "khung kế hoạch hành động quản trị chi tiết cho bốn ô trọng điểm đứng đầu (Ô1, Ô5, Ô3 thuộc nhóm Ưu tiên cao "
          "và Ô8 là điểm mù đối tác đáng lưu ý). Tiếp đó, Bảng 5.3 mở rộng thành lộ trình triển khai tổng thể cho toàn "
          "bộ 8 ô chia theo ba giai đoạn trong vòng 12 tháng để doanh nghiệp dễ phân bổ nhân lực mà không bị quá tải.")

    add_academic_table(
        doc,
        caption="Bảng 5.2: Kế hoạch hành động quản trị đề xuất cho các ô trọng điểm",
        headers=["Ô ưu tiên", "Hành động trọng tâm đầu tiên", "Bộ phận chủ trì đề xuất", "Dấu hiệu hoàn thành nghiệp vụ"],
        rows=[
            ["Ô1 (Hạng 1)\nChuẩn bị – Hệ sinh thái – Kỹ thuật",
             "Lập danh mục toàn bộ phần mềm và thư viện dùng từ bên ngoài; thiết lập quy trình rà soát trước khi cập nhật.",
             "Nhóm phát triển và bộ phận an toàn thông tin",
             "Có danh mục cập nhật định kỳ và biên bản kiểm tra an toàn trước mỗi đợt phát hành."],
            ["Ô5 (Hạng 2)\nPhục hồi – Hệ thống – Kỹ thuật",
             "Xây dựng lịch diễn tập khôi phục dữ liệu từ bản sao lưu cho hệ thống bán hàng và đo thời gian phục hồi thực tế.",
             "Bộ phận vận hành hệ thống",
             "Hoàn tất ít nhất một đợt diễn tập khôi phục thành công, có báo cáo thời gian khôi phục đạt yêu cầu."],
            ["Ô3 (Hạng 3)\nChống chịu – Hệ thống – Kỹ thuật",
             "Rà soát sơ đồ mạng nội bộ, tách riêng vùng lưu trữ dữ liệu khách hàng và khóa các kết nối chéo không cần thiết.",
             "Bộ phận quản trị mạng và hạ tầng",
             "Sơ đồ phân vùng mạng được phê duyệt và kiểm tra thử không còn kết nối trái phép giữa các vùng."],
            ["Ô8 (Hạng 4)\nThích nghi – Hệ sinh thái – Đối tác",
             "Rà soát điều khoản thông báo sự cố trong hợp đồng nhà cung cấp và lập phương án dự phòng khi dịch vụ ngoài gián đoạn.",
             "Ban quản lý, pháp chế và bộ phận CNTT",
             "Bổ sung phụ lục cam kết thời hạn thông báo sự cố và có tài liệu kịch bản ứng phó sự cố nhà cung cấp."],
        ],
        col_widths_cm=[3.2, 5.1, 3.3, 4.4],
        bold_first=True,
    )

    add_academic_table(
        doc,
        caption="Bảng 5.3: Lộ trình triển khai cải thiện 8 ô theo ba giai đoạn",
        headers=["Giai đoạn triển khai", "Các ô thực hiện", "Trọng tâm quản trị", "Kết quả kỳ vọng cuối giai đoạn"],
        rows=[
            ["Giai đoạn 1:\nNgắn hạn\n(0 đến 3 tháng)",
             "Ô1 (Hạng 1)\nÔ5 (Hạng 2)\nÔ3 (Hạng 3)",
             "Khắc phục ngay ba điểm yếu nguy hiểm nhất gắn trực tiếp với hoạt động cốt lõi.",
             "Kiểm soát xong danh mục phần mềm ngoài, kiểm thử thành công sao lưu và hoàn tất phân tách vùng mạng trọng yếu."],
            ["Giai đoạn 2:\nTrung hạn\n(3 đến 6 tháng)",
             "Ô8 (Hạng 4)\nÔ7 (Hạng 5)\nÔ2 (Hạng 6)",
             "Bổ sung năng lực thích nghi, quản trị đối tác và huấn luyện đội ngũ con người.",
             "Cập nhật điều khoản sự cố với nhà cung cấp, chuẩn hóa họp rút kinh nghiệm sau sự cố và diễn tập cho đội kỹ thuật."],
            ["Giai đoạn 3:\nDài hạn và duy trì\n(6 đến 12 tháng)",
             "Ô4 (Hạng 7)\nÔ6 (Hạng 8)\nChấm lại toàn bộ 8 ô",
             "Duy trì nền tảng bảo mật sẵn có, hoàn thiện phối hợp liên phòng ban và tái đánh giá chu kỳ mới.",
             "Giữ ổn định xác thực và vá lỗi, ban hành quy trình liên lạc sự cố giữa các bộ phận và cập nhật lại bảng điểm ưu tiên."],
        ],
        col_widths_cm=[3.0, 2.8, 4.8, 5.4],
        bold_first=True,
    )

    # --------------------------------------------------------------------------
    # CHƯƠNG 6: GIỚI HẠN NGHIÊN CỨU
    # --------------------------------------------------------------------------
    add_chapter(doc, "CHƯƠNG 6: GIỚI HẠN NGHIÊN CỨU", page_break=True)

    add_h2(doc, "6.1. Giới hạn về dữ liệu và phạm vi đánh giá")
    add_p(doc,
          "Hạn chế lớn nhất của tiểu luận nằm ở phạm vi dữ liệu đầu vào. Bộ điểm hiện trạng của 8 ô trọng yếu trong "
          "Bảng 3.4 được xây dựng trên một kịch bản doanh nghiệp dịch vụ trực tuyến giả lập nhằm minh họa trọn vẹn "
          "cách vận hành mô hình, chưa có số liệu khảo sát thực địa từ nhiều doanh nghiệp thật ở các lĩnh vực khác "
          "nhau như tài chính, sản xuất hay y tế. Do đó, thứ hạng cụ thể (như Ô1 đứng đầu hay Ô5 đứng thứ hai) chỉ có "
          "giá trị phản ánh đúng cho kịch bản mẫu này, không thể mặc nhiên suy rộng thành thứ tự cố định cho mọi tổ chức.")
    add_p(doc,
          "Bên cạnh đó, phạm vi đánh giá mới tập trung vào 8 ô đại diện tiêu biểu trên tổng số 64 ô của mô hình khối "
          "chống chịu mạng. Mặc dù cách chọn 2 ô cho mỗi giai đoạn giúp bài làm gọn gàng và dễ theo dõi, nhiều khía "
          "cạnh chuyên sâu khác trong 56 ô còn lại (như chuẩn mực pháp lý ngành, cơ chế chia sẻ thông tin cảnh báo "
          "cấp quốc gia hay cơ chế phục hồi liên tổ chức ở quy mô lớn) vẫn chưa được đưa vào bảng chấm điểm. Tương tự, "
          "nhãn Đối tác trong Ô8 mới cụ thể hóa một phần hẹp của miền Xã hội và Thể chế trong bài báo gốc.")

    add_h2(doc, "6.2. Giới hạn về mô hình tính điểm")
    add_p(doc,
          "Về mặt phương pháp, tỷ số nhất quán CR nhỏ hơn 0,10 trong AHP chỉ giúp xác nhận rằng các so sánh cặp của "
          "người đánh giá không tự mâu thuẫn về mặt logic nội tại. Chỉ số này không tự động chứng minh rằng nhận định "
          "chủ quan của người chấm điểm đã phản ánh chính xác hoàn toàn thực trạng rủi ro của doanh nghiệp. Nếu ngay "
          "từ đầu người đánh giá ước lượng sai mức độ thiếu hụt của một ô thì kết quả xếp hạng vẫn bị ảnh hưởng theo.")
    add_p(doc,
          "Ngoài ra, cách tính tổng điểm có trọng số giả định bốn tiêu chí độc lập và có thể bù trừ tuyến tính cho "
          "nhau. Trong thực tế vận hành, một lỗ hổng nghiêm trọng ở giai đoạn Chuẩn bị có thể kéo giảm hiệu quả của "
          "giai đoạn Chống chịu và Phục hồi, tạo ra sự phụ thuộc chéo giữa các ô mà mô hình cộng đơn giản chưa phản "
          "ánh hết. Các ngưỡng phân tầng (4,20 và 3,60 điểm) cũng là quy ước của tiểu luận, đồng thời bài làm chưa "
          "định lượng trực tiếp chi phí đầu tư bằng tiền hay xác suất xảy ra sự cố để tính toán bài toán lợi ích tài "
          "chính chi tiết.")

    add_h2(doc, "6.3. Tổng hợp giới hạn và điều kiện áp dụng thực tế")
    add_p(doc,
          "Để đưa quy trình này từ phạm vi tiểu luận học phần sang áp dụng thực tế tại một doanh nghiệp cụ thể, cần "
          "đáp ứng ba điều kiện quan trọng. Thứ nhất, điểm hiện trạng của từng ô phải gắn với bằng chứng kiểm tra rõ "
          "ràng (như biên bản diễn tập sao lưu, danh mục phần mềm đang chạy hoặc báo cáo rà soát mạng) thay vì chấm "
          "ước lượng cảm tính. Thứ hai, bảng so sánh cặp AHP nên được tổng hợp từ ý kiến của nhiều bên liên quan gồm "
          "đại diện ban lãnh đạo, bộ phận kỹ thuật và bộ phận vận hành để tránh góc nhìn phiến diện từ một cá nhân. "
          "Thứ ba, sau mỗi chu kỳ cải thiện (ví dụ sau 6 tháng hoặc 1 năm), doanh nghiệp cần chấm lại điểm hiện trạng "
          "để đo mức giảm thiếu hụt thực tế và cập nhật danh sách ô ưu tiên cho chu kỳ tiếp theo. Bảng 6.1 tóm tắt "
          "các giới hạn chính, tác động tương ứng và hướng khắc phục khi triển khai mở rộng.")

    add_academic_table(
        doc,
        caption="Bảng 6.1: Tổng hợp các giới hạn nghiên cứu, tác động và hướng khắc phục",
        headers=["Nhóm giới hạn", "Biểu hiện cụ thể", "Tác động tới kết quả", "Hướng khắc phục khi áp dụng thực tế"],
        rows=[
            ["Dữ liệu đầu vào",
             "Sử dụng bộ điểm giả lập cho một kịch bản doanh nghiệp dịch vụ trực tuyến.",
             "Thứ hạng cụ thể không thể suy rộng cứng cho mọi ngành nghề.",
             "Khảo sát hiện trạng thực tế và yêu cầu minh chứng kèm theo mỗi điểm chấm."],
            ["Phạm vi mô hình",
             "Mới chọn lọc 8 ô trọng yếu trong tổng số 64 ô của mô hình khối.",
             "Chưa bao quát hết các yếu tố pháp lý và liên tổ chức quy mô lớn.",
             "Mở rộng dần lên 12 đến 16 ô theo đặc thù từng ngành nghề doanh nghiệp."],
            ["Đánh giá đơn lẻ",
             "Bảng so sánh cặp AHP dựa trên một góc nhìn ưu tiên tại một thời điểm.",
             "Dễ thiên lệch nếu chỉ do một bộ phận kỹ thuật hoặc quản lý tự chấm.",
             "Tổng hợp ý kiến từ hội đồng nhiều bộ phận bằng trung bình nhân."],
            ["Tính độc lập tiêu chí",
             "Phép cộng có trọng số chưa mô tả sự phụ thuộc chéo giữa các giai đoạn.",
             "Có thể đánh giá thấp hiệu ứng dây chuyền giữa ô Chuẩn bị và Phục hồi.",
             "Kết hợp rà soát định tính theo chuỗi sự cố sau khi có bảng điểm xếp hạng."],
        ],
        col_widths_cm=[2.8, 4.3, 4.1, 4.8],
        bold_first=True,
    )

    # --------------------------------------------------------------------------
    # CHƯƠNG 7: KẾT LUẬN
    # --------------------------------------------------------------------------
    add_chapter(doc, "CHƯƠNG 7: KẾT LUẬN", page_break=True)

    add_h2(doc, "7.1. Tổng kết kết quả đạt được")
    add_p(doc,
          "Tiểu luận đã hoàn thành đầy đủ ba mục tiêu nghiên cứu đề ra dựa trên nền tảng mô hình khối chống chịu mạng "
          "(Cyber Resilience Cube) của Hilger (2026) và trả lời trọn vẹn cả ba câu hỏi nghiên cứu định hướng. Cụ thể, "
          "bài viết đã chọn lọc 8 ô trọng yếu bao phủ đủ bốn giai đoạn Chuẩn bị, Chống chịu, Phục hồi và Thích nghi, "
          "đồng thời thiết lập bộ 4 tiêu chí đánh giá theo thang điểm 1 đến 5 kèm mô tả mốc chấm rõ ràng về mặt nghiệp vụ.")
    add_p(doc,
          "Thông qua phương pháp phân tích thứ bậc AHP, tiểu luận xác định được bộ trọng số rõ ràng cho 4 tiêu chí "
          "(Ảnh hưởng hoạt động cốt lõi 46,6%; Mức độ thiếu hụt 27,7%; Nguy cơ lan truyền 16,1% và Tính khả thi 9,6%) "
          "với tỷ số nhất quán CR = 0,0115 nhỏ hơn nhiều so với ngưỡng 0,10. Áp dụng bộ trọng số này vào tính tổng "
          "điểm ưu tiên, hệ thống đã xếp hạng minh bạch toàn bộ 8 ô và xác định ba điểm yếu nguy hiểm nhất cần xử lý "
          "trước là Ô1 (4,712 điểm), Ô5 (4,466 điểm) và Ô3 (4,435 điểm). Kết quả đối chiếu với tính trung bình đều "
          "cũng cho thấy ưu điểm của trọng số AHP trong việc tách biệt rõ thứ hạng và làm nổi bật rủi ro từ đối tác "
          "(Ô8 tăng từ vị trí thứ 6 lên hạng 4). Đồng thời, chương trình hỗ trợ chạy thử đã xác nhận hoạt động đúng "
          "khi kiểm tra cả bảng so sánh hợp lệ lẫn hai tình huống nhập liệu mâu thuẫn (CR = 1,7619) và sai thang đo.")

    add_h2(doc, "7.2. Ý nghĩa thực tiễn, khuyến nghị và hướng phát triển")
    add_p(doc,
          "Về mặt thực tiễn, quy trình và bảng xếp hạng trong tiểu luận đóng vai trò như một công cụ hỗ trợ trao đổi "
          "rất trực quan giữa bộ phận kỹ thuật và người quản lý trong doanh nghiệp. Thay vì tranh luận cảm tính về việc "
          "nên chi tiền cho hạng mục an toàn thông tin nào trước, các bên có thể cùng nhìn vào bảng tiêu chí, kiểm tra "
          "độ nhất quán của mức độ ưu tiên và thống nhất kế hoạch hành động trên cùng một thước đo chung. Đối với các "
          "doanh nghiệp vừa và nhỏ có nguồn lực hạn chế, tiểu luận khuyến nghị nên bắt đầu bằng danh mục gọn từ 8 ô "
          "trọng yếu gắn với dịch vụ sinh doanh thu chính, ưu tiên khắc phục xong nhóm Ưu tiên cao trong quý đầu tiên "
          "rồi mới mở rộng sang các ô còn lại.")
    add_p(doc,
          "Bước tiếp theo là khảo sát các doanh nghiệp dịch vụ trực tuyến ở TP.HCM, tổng hợp nhận định của nhiều "
          "chuyên gia để kiểm tra bộ tiêu chí và ước tính chi phí cho từng hạng mục. Giao diện web có thể giúp "
          "người dùng xem thứ tự ưu tiên và theo dõi tiến độ cải thiện theo quý.")

    # --------------------------------------------------------------------------
    # TÀI LIỆU THAM KHẢO (DUY NHẤT 1 NGUỒN CHÍNH CÓ DOI CHÍNH THỨC)
    # --------------------------------------------------------------------------
    add_chapter(doc, "TÀI LIỆU THAM KHẢO", page_break=True)
    add_p(doc,
          "[1] Hilger, R. P. (2026). From cybersecurity to cyber resilience: a systemic and scalable approach for "
          "improving resilience and adaptive capacity. Journal of Cybersecurity, 12(1), 1–10. "
          "https://doi.org/10.1093/cybsec/tyag011",
          size=13, align=WD_ALIGN_PARAGRAPH.LEFT, indent=0, space_before=6, space_after=8, line_spacing=1.27)

    OUT_DOCX.parent.mkdir(parents=True, exist_ok=True)
    destination = OUT_DOCX
    with TemporaryDirectory(dir=OUT_DOCX.parent) as temp_dir:
        staged = Path(temp_dir) / OUT_DOCX.name
        doc.save(staged)
        clean_docx_metadata(staged)
        try:
            staged.replace(destination)
        except PermissionError:
            destination = OUT_DOCX.with_stem(f"{OUT_DOCX.stem}_13_14pt")
            staged.replace(destination)
    print(f"Successfully generated Word report: {destination}")


if __name__ == "__main__":
    build_report()
