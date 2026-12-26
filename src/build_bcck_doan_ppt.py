# -*- coding: utf-8 -*-
"""
Tạo slide Báo cáo cuối kỳ đồ án (13 slides) bằng tiếng Việt nghiệp vụ rõ ràng,
tự nhiên, hạn chế thuật ngữ kỹ thuật/lập trình, giữ đúng phong cách tối giản học thuật HCMUNRE.
Số liệu lấy trực tiếp từ cube-dss-cli/dss_cli.py để khớp 100% khi chạy demo.
"""

import os
import re
import sys
import zipfile
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.chart.data import CategoryChartData
from pptx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "cube-dss-cli"))
import dss_cli  # noqa: E402

LOGO_PATH = ROOT / "tmp" / "logo_hcmunre.png"
OUT_PPTX = ROOT / "output" / "1150070049_NguyenHoangTuan_11TTMT_BCCK_DoAn.pptx"

C_BLACK = RGBColor(0, 0, 0)
C_DARK = RGBColor(30, 30, 30)
C_GRAY = RGBColor(90, 90, 90)
C_LIGHT_GRAY = RGBColor(242, 242, 242)
C_WHITE = RGBColor(255, 255, 255)

CH_BLUE = RGBColor(47, 85, 151)
CH_GREEN = RGBColor(84, 130, 53)
CH_COLORS = [CH_BLUE, CH_GREEN]

FONT = "Times New Roman"


def set_vi_lang(run):
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", "vi-VN")


def set_slide_bg(slide):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = C_WHITE


def add_title(slide, title_text, slide_num):
    tb = slide.shapes.add_textbox(Inches(0.65), Inches(0.42), Inches(12.0), Inches(0.70))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = title_text
    run.font.name = FONT
    run.font.size = Pt(25)
    run.font.bold = True
    run.font.color.rgb = C_BLACK
    set_vi_lang(run)

    tb_pg = slide.shapes.add_textbox(Inches(12.2), Inches(7.05), Inches(0.75), Inches(0.30))
    p_pg = tb_pg.text_frame.paragraphs[0]
    p_pg.alignment = PP_ALIGN.RIGHT
    r_pg = p_pg.add_run()
    r_pg.text = str(slide_num)
    r_pg.font.name = FONT
    r_pg.font.size = Pt(11)
    r_pg.font.color.rgb = C_GRAY


def add_bullets(slide, left, top, width, height, heading=None, items=None, font_size=17, space_after=10):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

    first = True
    if heading:
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = heading
        r.font.name = FONT
        r.font.size = Pt(font_size + 2)
        r.font.bold = True
        r.font.color.rgb = C_BLACK
        set_vi_lang(r)
        p.space_after = Pt(8)
        first = False

    for item in (items or []):
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.space_after = Pt(space_after)
        if isinstance(item, tuple):
            lead, body = item
            r1 = p.add_run()
            r1.text = f"• {lead}: "
            r1.font.name = FONT
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = C_BLACK
            set_vi_lang(r1)

            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = C_DARK
            set_vi_lang(r2)
        else:
            r = p.add_run()
            r.text = f"• {item}"
            r.font.name = FONT
            r.font.size = Pt(font_size)
            r.font.color.rgb = C_DARK
            set_vi_lang(r)
    return tb


def set_cell_border(cell, color="000000", width="12700"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        ln = tcPr.find(qn(f"a:{edge}"))
        if ln is not None:
            tcPr.remove(ln)
        ln = tcPr.makeelement(qn(f"a:{edge}"), {"w": width, "cap": "flat", "cmpd": "sng", "algn": "ctr"})
        solidFill = ln.makeelement(qn("a:solidFill"), {})
        srgbClr = solidFill.makeelement(qn("a:srgbClr"), {"val": color})
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)


def add_plain_table(slide, left, top, width, height, headers, rows, col_widths=None,
                    font_size=14, left_cols=(0,)):
    tbl_shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = tbl_shape.table
    if col_widths:
        for i, w in enumerate(col_widths):
            tbl.columns[i].width = Inches(w)

    for c_idx, h in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_LIGHT_GRAY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        cell.margin_left = Inches(0.09)
        cell.margin_right = Inches(0.09)
        cell.margin_top = Inches(0.05)
        cell.margin_bottom = Inches(0.05)
        set_cell_border(cell, "000000", "12700")
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = str(h)
        r.font.name = FONT
        r.font.size = Pt(font_size)
        r.font.bold = True
        r.font.color.rgb = C_BLACK
        set_vi_lang(r)

    for r_idx, row in enumerate(rows):
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = C_WHITE
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.09)
            cell.margin_right = Inches(0.09)
            cell.margin_top = Inches(0.05)
            cell.margin_bottom = Inches(0.05)
            set_cell_border(cell, "444444", "9525")
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx in left_cols else PP_ALIGN.CENTER
            r = p.add_run()
            r.text = str(val)
            r.font.name = FONT
            r.font.size = Pt(font_size)
            r.font.bold = (c_idx == 0)
            r.font.color.rgb = C_BLACK if c_idx == 0 else C_DARK
            set_vi_lang(r)
    return tbl_shape


def add_bw_box(slide, left, top, width, height, text, font_size=14.5, bold=True):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    s.fill.solid()
    s.fill.fore_color.rgb = C_WHITE
    s.line.color.rgb = C_BLACK
    s.line.width = Pt(1.25)
    s.shadow.inherit = False
    tf = s.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT
    r.font.size = Pt(font_size)
    r.font.bold = bold
    r.font.color.rgb = C_BLACK
    set_vi_lang(r)
    return s


def add_bw_arrow(slide, left, top, width=0.40, height=0.24):
    a = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(left), Inches(top), Inches(width), Inches(height))
    a.fill.solid()
    a.fill.fore_color.rgb = C_BLACK
    a.line.fill.background()
    a.shadow.inherit = False
    return a


def clean_metadata(pptx_path):
    tmp = str(pptx_path) + ".tmp"
    with zipfile.ZipFile(pptx_path, "r") as zin, zipfile.ZipFile(tmp, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "docProps/core.xml":
                txt = data.decode("utf-8")
                txt = re.sub(r"<dc:description>.*?</dc:description>", "<dc:description/>", txt, flags=re.DOTALL)
                txt = re.sub(r"<dc:creator>.*?</dc:creator>", "<dc:creator/>", txt, flags=re.DOTALL)
                txt = re.sub(r"<cp:lastModifiedBy>.*?</cp:lastModifiedBy>", "<cp:lastModifiedBy/>", txt, flags=re.DOTALL)
                txt = re.sub(r"(<dcterms:created[^>]*>).*?(</dcterms:created>)", r"\g<1>2026-12-10T08:30:00Z\g<2>", txt, flags=re.DOTALL)
                data = txt.encode("utf-8")
            elif item.filename == "docProps/app.xml":
                txt = data.decode("utf-8")
                txt = re.sub(r"<Application>.*?</Application>", "<Application>Microsoft Office PowerPoint</Application>", txt, flags=re.DOTALL)
                data = txt.encode("utf-8")
            zout.writestr(item, data)
    os.replace(tmp, pptx_path)


def build_deck():
    data = dss_cli.doc_du_lieu()
    kq_ahp = dss_cli.tinh_ahp(data["ma_tran_ahp"])
    kq_loi = dss_cli.tinh_ahp(data["ma_tran_ahp_loi"])
    xep_hang = dss_cli.xep_hang_uu_tien(data["giao_diem"], kq_ahp["trong_so"])

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: TRANG BÌA (HCMUNRE)
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1)

    tb_uni = s1.shapes.add_textbox(Inches(1.0), Inches(0.45), Inches(11.333), Inches(0.55))
    tf_u = tb_uni.text_frame
    tf_u.word_wrap = True
    p_u = tf_u.paragraphs[0]
    p_u.alignment = PP_ALIGN.CENTER
    ru = p_u.add_run()
    ru.text = "TRƯỜNG ĐẠI HỌC TÀI NGUYÊN VÀ MÔI TRƯỜNG TP. HỒ CHÍ MINH"
    ru.font.name = FONT
    ru.font.size = Pt(20)
    ru.font.bold = True
    ru.font.color.rgb = C_BLACK
    set_vi_lang(ru)

    if LOGO_PATH.exists():
        logo_size = 1.55
        s1.shapes.add_picture(
            str(LOGO_PATH),
            Inches((13.333 - logo_size) / 2),
            Inches(1.10),
            width=Inches(logo_size),
            height=Inches(logo_size),
        )

    tb_title = s1.shapes.add_textbox(Inches(1.25), Inches(3.05), Inches(10.85), Inches(2.05))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    tf_t.margin_left = tf_t.margin_top = 0

    pt0 = tf_t.paragraphs[0]
    rt0 = pt0.add_run()
    rt0.text = "ĐỀ TÀI:"
    rt0.font.name = FONT
    rt0.font.size = Pt(16)
    rt0.font.bold = True
    rt0.font.color.rgb = C_GRAY
    set_vi_lang(rt0)
    pt0.space_after = Pt(6)

    pt1 = tf_t.add_paragraph()
    rt1 = pt1.add_run()
    rt1.text = "ỨNG DỤNG HỆ HỖ TRỢ RA QUYẾT ĐỊNH\nĐÁNH GIÁ VÀ XẾP HẠNG ƯU TIÊN KHẢ NĂNG CHỐNG CHỊU\nMẠNG THEO MÔ HÌNH CYBER RESILIENCE CUBE"
    rt1.font.name = FONT
    rt1.font.size = Pt(26.5)
    rt1.font.bold = True
    rt1.font.color.rgb = C_BLACK
    set_vi_lang(rt1)

    tb_info = s1.shapes.add_textbox(Inches(1.25), Inches(5.35), Inches(10.5), Inches(1.65))
    tf_i = tb_info.text_frame
    tf_i.word_wrap = True
    tf_i.margin_left = tf_i.margin_top = 0

    for idx, (k, v) in enumerate([
        ("Giảng viên hướng dẫn: ", "TS. Phạm Trọng Huỳnh"),
        ("Sinh viên thực hiện: ", "Nguyễn Hoàng Tuấn"),
        ("MSSV: ", "1150070049   |   Lớp: 11TTMT"),
    ]):
        pi = tf_i.paragraphs[0] if idx == 0 else tf_i.add_paragraph()
        pi.space_after = Pt(6)
        rk = pi.add_run()
        rk.text = k
        rk.font.name = FONT
        rk.font.size = Pt(16)
        rk.font.bold = True
        rk.font.color.rgb = C_BLACK
        set_vi_lang(rk)

        rv = pi.add_run()
        rv.text = v
        rv.font.name = FONT
        rv.font.size = Pt(16)
        rv.font.color.rgb = C_DARK
        set_vi_lang(rv)

    # =========================================================================
    # SLIDE 2: 1. GIỚI THIỆU — BỐI CẢNH VÀ BÀI TOÁN
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    set_slide_bg(s2)
    add_title(s2, "1. Giới thiệu: Bối cảnh và bài toán", 2)

    add_bullets(
        s2, 0.70, 1.35, 11.9, 5.45,
        items=[
            ("Hạn chế của an ninh mạng truyền thống", "Cách làm cũ chủ yếu tập trung ngăn chặn và vá lỗi từng bộ phận riêng lẻ, khó đối phó khi sự cố lan rộng sang toàn doanh nghiệp và đối tác như các vụ SolarWinds, Storm-0558 hay XZ Utils."),
            ("Mô hình khối chống chịu mạng (Cyber Resilience Cube)", "Bài báo của Hilger (2026) chia năng lực chống chịu thành 64 ô dựa trên 3 yếu tố: thời điểm ứng phó, phạm vi ảnh hưởng và loại năng lực cần có."),
            ("Khó khăn khi áp dụng vào doanh nghiệp", "Bài báo chưa có cách chấm điểm cụ thể cho từng ô; trong khi ngân sách và nhân lực có hạn nên doanh nghiệp không thể cải thiện tất cả 64 ô cùng lúc."),
            ("Mục đích của đề tài", "Tích hợp với hệ hỗ trợ ra quyết định để đánh giá và xếp hạng ô nào trong mô hình đang yếu và nguy hiểm nhất, giúp nhà quản lý biết cần ưu tiên xử lý việc gì trước."),
        ],
        font_size=18,
        space_after=15,
    )

    # =========================================================================
    # SLIDE 3: 1. GIỚI THIỆU — MỤC TIÊU ĐỀ TÀI
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    set_slide_bg(s3)
    add_title(s3, "1. Giới thiệu: Mục tiêu đề tài", 3)

    add_plain_table(
        s3, 0.65, 1.50, 12.0, 4.95,
        headers=["Mục tiêu", "Nội dung thực hiện", "Kết quả mang lại"],
        rows=[
            [
                "Mục tiêu 1:\nChọn lọc ô trọng yếu\nvà bộ tiêu chí",
                "Chọn 8 ô trọng yếu đại diện cho đủ 4 giai đoạn chống chịu và xây dựng 4 tiêu chí đánh giá theo thang điểm từ 1 đến 5.",
                "Bảng khảo sát gọn nhẹ, bám sát hoạt động thực tế của doanh nghiệp."
            ],
            [
                "Mục tiêu 2:\nXác định mức độ quan\ntrọng bằng AHP",
                "So sánh từng cặp tiêu chí để tính trọng số khách quan và kiểm tra độ hợp lý của đánh giá (tỷ số nhất quán CR nhỏ hơn 0,10).",
                "Bộ trọng số đáng tin cậy và tự động cảnh báo khi so sánh bị mâu thuẫn."
            ],
            [
                "Mục tiêu 3:\nXếp hạng ưu tiên &\nchương trình hỗ trợ",
                "Tính tổng điểm có trọng số cho từng ô để sắp xếp thứ tự xử lý và xây dựng chương trình chạy thử minh họa.",
                "Danh sách các ô yếu, nguy hiểm nhất kèm đề xuất biện pháp khắc phục."
            ],
        ],
        col_widths=[2.85, 5.15, 4.00],
        font_size=15,
        left_cols=(0, 1, 2),
    )

    # =========================================================================
    # SLIDE 4: 2. CƠ SỞ LÝ THUYẾT — MÔ HÌNH KHỐI CHỐNG CHỊU MẠNG
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    set_slide_bg(s4)
    add_title(s4, "2. Cơ sở lý thuyết: Mô hình khối chống chịu mạng", 4)

    add_plain_table(
        s4, 0.65, 1.50, 12.0, 4.85,
        headers=["Chiều phân tích", "4 mức độ thành phần", "Ý nghĩa quản trị"],
        rows=[
            [
                "Chiều 1: Giai đoạn\n(Khi nào cần năng lực?)",
                "Chuẩn bị · Chống chịu · Phục hồi · Thích nghi",
                "Theo dõi năng lực xuyên suốt trước, trong và sau khi sự cố xảy ra."
            ],
            [
                "Chiều 2: Quy mô\n(Ở phạm vi nào?)",
                "Thành phần · Hệ thống · Tổ chức · Hệ sinh thái",
                "Nhìn rõ tác động từ một thiết bị nhỏ đến toàn doanh nghiệp và nhà cung cấp."
            ],
            [
                "Chiều 3: Lĩnh vực\n(Cần năng lực gì?)",
                "Kỹ thuật · Con người · Quản trị tổ chức · Đối tác và thể chế",
                "Tránh chỉ mua thiết bị kỹ thuật mà bỏ quên đào tạo nhân sự và quản lý đối tác."
            ],
        ],
        col_widths=[2.95, 4.75, 4.30],
        font_size=15,
        left_cols=(0, 1, 2),
    )

    # =========================================================================
    # SLIDE 5: 2. CƠ SỞ LÝ THUYẾT — PHƯƠNG PHÁP PHÂN TÍCH THỨ BẬC AHP & TÍNH ĐIỂM
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    set_slide_bg(s5)
    add_title(s5, "2. Cơ sở lý thuyết: Phương pháp AHP và tính điểm ưu tiên", 5)

    add_bullets(
        s5, 0.60, 1.35, 6.00, 5.45,
        heading="1) Tìm trọng số tiêu chí bằng AHP (3 bước)",
        items=[
            ("Bước 1 — So sánh từng cặp tiêu chí", "Đặt từng cặp tiêu chí lên bàn cân theo thang từ 1 (quan trọng ngang nhau) đến 9 (quan trọng hơn rất nhiều)."),
            ("Bước 2 — Tính tỷ trọng của mỗi tiêu chí", "Chuẩn hóa bảng so sánh rồi lấy giá trị trung bình từng hàng để biết mỗi tiêu chí chiếm bao nhiêu phần trăm trong quyết định."),
            ("Bước 3 — Kiểm tra độ hợp lý (CR < 0,10)", "Kiểm tra xem các đánh giá có mâu thuẫn vòng tròn hay không; nếu tỷ số nhất quán CR nhỏ hơn 0,10 thì kết quả được chấp nhận."),
        ],
        font_size=16.5,
        space_after=12,
    )
    add_bullets(
        s5, 6.90, 1.35, 5.80, 5.45,
        heading="2) Tính tổng điểm có trọng số để xếp hạng",
        items=[
            ("Cách hiểu đơn giản", "Giống như tính điểm trung bình có hệ số: tiêu chí nào quan trọng hơn sẽ có hệ số lớn hơn."),
            ("Cách tính cho mỗi ô", "Lấy điểm đánh giá của từng tiêu chí (từ 1 đến 5) nhân với trọng số AHP tương ứng rồi cộng lại."),
            ("Nguyên tắc xếp hạng", "Tổng điểm nằm trong khoảng từ 1 đến 5; ô nào có điểm càng cao tức là đang càng yếu và nguy hiểm, cần xử lý trước."),
            ("Phân nhóm hành động", "Từ 4,20 trở lên: Ưu tiên cao (xử lý ngay); từ 3,60 đến 4,19: Ưu tiên trung bình; dưới 3,60: Theo dõi."),
        ],
        font_size=16.5,
        space_after=12,
    )

    # =========================================================================
    # SLIDE 6: 3. QUY TRÌNH HỆ HỖ TRỢ RA QUYẾT ĐỊNH
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    set_slide_bg(s6)
    add_title(s6, "3. Quy trình hệ hỗ trợ ra quyết định", 6)

    y_box = 1.45
    add_bw_box(s6, 0.55, y_box, 2.65, 1.25, "Bước 1\nChọn 8 ô trọng yếu\ntrong mô hình", font_size=15)
    add_bw_arrow(s6, 3.30, y_box + 0.50)
    add_bw_box(s6, 3.80, y_box, 2.65, 1.25, "Bước 2\nChấm điểm 4 tiêu chí\n(thang điểm 1 đến 5)", font_size=15)
    add_bw_arrow(s6, 6.55, y_box + 0.50)
    add_bw_box(s6, 7.05, y_box, 2.65, 1.25, "Bước 3\nTính trọng số AHP\n& kiểm tra CR < 0,10", font_size=15)
    add_bw_arrow(s6, 9.80, y_box + 0.50)
    add_bw_box(s6, 10.30, y_box, 2.45, 1.25, "Bước 4\nXếp hạng ưu tiên &\nđề xuất xử lý", font_size=15)

    add_bullets(
        s6, 0.65, 3.15, 5.85, 3.65,
        heading="4 tiêu chí đánh giá từng ô (thang 1–5)",
        items=[
            ("Ảnh hưởng hoạt động cốt lõi", "Nếu xảy ra sự cố tại ô này thì hoạt động kinh doanh bị gián đoạn nặng đến mức nào."),
            ("Mức độ thiếu hụt hiện tại", "Doanh nghiệp hiện đang thiếu hụt nhiều hay ít so với yêu cầu an toàn."),
            ("Nguy cơ lan truyền sự cố", "Sự cố có dễ kéo theo các bộ phận khác hoặc đối tác bị ảnh hưởng không."),
            ("Tính khả thi triển khai", "Mức độ thuận lợi về chi phí và nhân lực (điểm 5 là dễ làm ngay)."),
        ],
        font_size=16,
        space_after=8,
    )
    add_bullets(
        s6, 6.85, 3.15, 5.85, 3.65,
        heading="Chức năng của chương trình hỗ trợ",
        items=[
            "Tính toán tự động trọng số các tiêu chí và kiểm tra ngay mức độ hợp lý của bảng so sánh.",
            "Xuất bảng xếp hạng đầy đủ 8 ô từ nguy hiểm nhất xuống thấp nhất kèm gợi ý việc cần làm trước.",
            "Cho phép người quản lý nhập trực tiếp mức độ ưu tiên mới để xem kết quả xếp hạng thay đổi ngay lập tức.",
        ],
        font_size=16,
        space_after=10,
    )

    # =========================================================================
    # SLIDE 7: 3. DỮ LIỆU ĐÁNH GIÁ — 8 Ô TRỌNG YẾU (Thuần bảng tiếng Việt)
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    set_slide_bg(s7)
    add_title(s7, "3. Dữ liệu đánh giá: 8 ô trọng yếu của doanh nghiệp mẫu", 7)

    rows_s7 = []
    for o in data["giao_diem"]:
        c1, c2, c3, c4 = o["diem"]
        rows_s7.append([o["ma"], o["ten"], o["mo_ta"], str(c1), str(c2), str(c3), str(c4)])

    add_plain_table(
        s7, 0.35, 1.32, 12.63, 5.40,
        headers=["Mã", "Vị trí ô trong mô hình", "Nội dung đánh giá nghiệp vụ", "Ảnh hưởng", "Thiếu hụt", "Lan truyền", "Khả thi"],
        rows=rows_s7,
        col_widths=[0.68, 3.65, 4.30, 1.05, 1.00, 1.05, 0.90],
        font_size=13.5,
        left_cols=(1, 2),
    )

    # =========================================================================
    # SLIDE 8: 4. KẾT QUẢ — BẢNG SO SÁNH TIÊU CHÍ VÀ TRỌNG SỐ AHP
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    set_slide_bg(s8)
    add_title(s8, "4. Kết quả: So sánh tiêu chí và tính trọng số AHP", 8)

    add_plain_table(
        s8, 0.45, 1.48, 6.25, 3.75,
        headers=["Tiêu chí", "C1", "C2", "C3", "C4"],
        rows=[
            ["C1 · Ảnh hưởng cốt lõi", "1",   "2",   "3",   "4"],
            ["C2 · Mức độ thiếu hụt",  "1/2", "1",   "2",   "3"],
            ["C3 · Nguy cơ lan truyền","1/3", "1/2", "1",   "2"],
            ["C4 · Tính khả thi",      "1/4", "1/3", "1/2", "1"],
        ],
        col_widths=[2.65, 0.90, 0.90, 0.90, 0.90],
        font_size=14,
        left_cols=(0,),
    )

    w = kq_ahp["trong_so"]
    add_plain_table(
        s8, 7.05, 1.48, 5.83, 3.75,
        headers=["Tiêu chí", "Trọng số", "Tỷ trọng (%)"],
        rows=[
            ["C1 · Ảnh hưởng cốt lõi",  f"{w[0]:.3f}", f"{w[0]*100:.1f}%"],
            ["C2 · Mức độ thiếu hụt",   f"{w[1]:.3f}", f"{w[1]*100:.1f}%"],
            ["C3 · Nguy cơ lan truyền", f"{w[2]:.3f}", f"{w[2]*100:.1f}%"],
            ["C4 · Tính khả thi",       f"{w[3]:.3f}", f"{w[3]*100:.1f}%"],
        ],
        col_widths=[2.95, 1.44, 1.44],
        font_size=14,
        left_cols=(0,),
    )

    add_plain_table(
        s8, 0.45, 5.52, 12.43, 1.15,
        headers=["Chỉ số nhất quán (CI)", "Chỉ số ngẫu nhiên (RI)", "Tỷ số nhất quán (CR)", "Đánh giá độ hợp lý"],
        rows=[[
            f"{kq_ahp['ci']:.4f}",
            f"{kq_ahp['ri']:.2f}",
            f"{kq_ahp['cr']:.4f}",
            "Hợp lệ (CR nhỏ hơn 0,10 — đủ tin cậy để xếp hạng)"
        ]],
        col_widths=[2.50, 2.50, 2.40, 5.03],
        font_size=14,
        left_cols=(3,),
    )

    # =========================================================================
    # SLIDE 9: 4. KẾT QUẢ — BẢNG XẾP HẠNG ƯU TIÊN 8 Ô TRỌNG YẾU
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    set_slide_bg(s9)
    add_title(s9, "4. Kết quả: Bảng xếp hạng ưu tiên 8 ô trọng yếu", 9)

    rows_s9 = []
    for o in xep_hang:
        muc_gon = "Ưu tiên cao" if "cao" in o["muc"] else ("Trung bình" if "trung bình" in o["muc"] else "Theo dõi")
        rows_s9.append([
            f"Hạng {o['hang']}",
            f"{o['ma']} — {o['ten']}",
            f"{o['diem_uu_tien']:.3f}",
            f"{o['tb']:.2f}",
            muc_gon,
            o["goi_y"],
        ])

    add_plain_table(
        s9, 0.35, 1.30, 12.63, 5.45,
        headers=["Thứ hạng", "Ô đánh giá trong mô hình", "Điểm ưu tiên", "TB đều", "Mức ưu tiên", "Hướng xử lý đề xuất"],
        rows=rows_s9,
        col_widths=[1.05, 3.65, 1.30, 0.95, 1.35, 4.33],
        font_size=13.5,
        left_cols=(1, 5),
    )

    # =========================================================================
    # SLIDE 10: 4. KẾT QUẢ — BIỂU ĐỒ SO SÁNH ĐIỂM ƯU TIÊN VÀ TRUNG BÌNH ĐỀU
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    set_slide_bg(s10)
    add_title(s10, "4. Kết quả: So sánh điểm ưu tiên AHP với tính trung bình đều", 10)

    cd = CategoryChartData()
    cd.categories = [f"{o['ma']} ({o['ten'].split(' – ')[0]})" for o in xep_hang]
    cd.add_series("Tính điểm có trọng số (AHP)", [o["diem_uu_tien"] for o in xep_hang])
    cd.add_series("Tính trung bình đều (không trọng số)", [o["tb"] for o in xep_hang])

    ch = s10.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.65), Inches(1.30), Inches(12.03), Inches(5.45), cd
    ).chart
    ch.has_title = True
    ch.chart_title.text_frame.text = "So sánh điểm ưu tiên của 8 ô trọng yếu (thang 1 đến 5)"
    ch.chart_title.text_frame.paragraphs[0].font.name = FONT
    ch.chart_title.text_frame.paragraphs[0].font.size = Pt(18)
    ch.chart_title.text_frame.paragraphs[0].font.bold = True
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.include_in_layout = False
    ch.legend.font.name = FONT
    ch.legend.font.size = Pt(14)
    ch.value_axis.has_title = True
    ch.value_axis.axis_title.text_frame.text = "Điểm đánh giá ưu tiên"
    ch.value_axis.axis_title.text_frame.paragraphs[0].font.name = FONT
    ch.value_axis.axis_title.text_frame.paragraphs[0].font.size = Pt(14)
    ch.value_axis.tick_labels.font.name = FONT
    ch.value_axis.tick_labels.font.size = Pt(12.5)
    ch.category_axis.tick_labels.font.name = FONT
    ch.category_axis.tick_labels.font.size = Pt(13)
    ch.value_axis.minimum_scale = 0.0
    ch.value_axis.maximum_scale = 5.2

    for i, ser in enumerate(ch.series):
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = CH_COLORS[i]
        ser.has_data_labels = True
        ser.data_labels.number_format = "0.00"
        ser.data_labels.font.name = FONT
        ser.data_labels.font.size = Pt(11.5)

    # =========================================================================
    # SLIDE 11: 4. KẾT QUẢ — KIỂM TRA TRƯỜNG HỢP ĐÁNH GIÁ MÂU THUẪN
    # =========================================================================
    s11 = prs.slides.add_slide(blank)
    set_slide_bg(s11)
    add_title(s11, "4. Kết quả: Kiểm tra trường hợp so sánh tiêu chí không hợp lý", 11)

    add_plain_table(
        s11, 0.55, 1.48, 12.23, 4.95,
        headers=["Tình huống kiểm tra", "Nội dung đánh giá đầu vào", "Tỷ số CR", "Phản hồi của hệ thống"],
        rows=[
            [
                "Đánh giá hợp lý\n(Kịch bản chính)",
                "Thứ tự ưu tiên nhất quán: Ảnh hưởng > Thiếu hụt > Lan truyền > Khả thi",
                f"{kq_ahp['cr']:.4f}",
                "Hợp lệ (CR < 0,10) — Chấp nhận trọng số và tiến hành xếp hạng"
            ],
            [
                "Đánh giá mâu thuẫn\n(Thử nghiệm lỗi)",
                "Đánh giá Ảnh hưởng vượt trội Thiếu hụt, Thiếu hụt vượt trội Lan truyền nhưng Lan truyền lại lớn hơn Ảnh hưởng",
                f"{kq_loi['cr']:.4f}",
                "Không hợp lệ (CR ≥ 0,10) — Cảnh báo mâu thuẫn và yêu cầu đánh giá lại"
            ],
            [
                "Nhập sai thang điểm",
                "Người dùng nhập giá trị vượt ngoài thang so sánh chuẩn từ 1/9 đến 9",
                "—",
                "Từ chối giá trị và nhắc người dùng nhập lại đúng quy định"
            ],
        ],
        col_widths=[2.55, 4.55, 1.35, 3.78],
        font_size=14.5,
        left_cols=(0, 1, 3),
    )

    # =========================================================================
    # SLIDE 12: 5. KẾT LUẬN, GIỚI HẠN VÀ HƯỚNG PHÁT TRIỂN
    # =========================================================================
    s12 = prs.slides.add_slide(blank)
    set_slide_bg(s12)
    add_title(s12, "5. Kết luận, giới hạn và hướng phát triển", 12)

    add_bullets(
        s12, 0.55, 1.32, 5.95, 5.50,
        heading="Kết luận chính",
        items=[
            "Áp dụng thành công phương pháp AHP (CR = 0,0115 < 0,10) và cách tính tổng điểm có trọng số để xếp hạng 8 ô trọng yếu.",
            "Chỉ ra rõ 3 điểm yếu nguy hiểm nhất cần ưu tiên xử lý trước: quản lý phần mềm bên thứ ba (Ô1), kiểm tra khôi phục sao lưu (Ô5) và phân tách vùng mạng (Ô3).",
            "So với tính trung bình đều, việc áp dụng trọng số AHP giúp phát hiện sớm rủi ro từ đối tác/nhà cung cấp (Ô8) thay vì để tụt lại phía sau.",
            "Hoàn thiện chương trình hỗ trợ chạy trực tiếp, dễ thao tác và kiểm tra được độ hợp lý ngay khi nhập liệu.",
        ],
        font_size=16.5,
        space_after=9,
    )
    add_bullets(
        s12, 6.75, 1.32, 6.00, 5.50,
        heading="Giới hạn & hướng phát triển",
        items=[
            ("Giới hạn dữ liệu", "Điểm hiện trạng của 8 ô được xây dựng trên tình huống doanh nghiệp mẫu, chưa khảo sát thực tế nhiều doanh nghiệp."),
            ("Giới hạn phạm vi", "Mới tập trung vào 8 ô đại diện tiêu biểu thay vì xây dựng bảng hỏi cho toàn bộ 64 ô của mô hình gốc."),
            ("Hướng phát triển", "Xây dựng giao diện trang web trực quan hơn và mở rộng chức năng tổng hợp ý kiến đánh giá của nhiều chuyên gia cùng lúc."),
        ],
        font_size=16.5,
        space_after=10,
    )

    # =========================================================================
    # SLIDE 13: TÀI LIỆU THAM KHẢO
    # =========================================================================
    s13 = prs.slides.add_slide(blank)
    set_slide_bg(s13)
    add_title(s13, "Tài liệu tham khảo", 13)

    add_bullets(
        s13, 0.70, 1.48, 11.9, 5.0,
        items=[
            "[1] Hilger, R. P. (2026) — Mô hình Cyber Resilience Cube, Journal of Cybersecurity (DOI: 10.1093/cybsec/tyag011).",
            "[2] Saaty, T. L. (2008) — Phương pháp phân tích thứ bậc (AHP), Int. J. Services Sciences.",
            "[3] NIST CSF 2.0 (2024) & NIST SP 800-160 Vol. 2 — Khung quản trị và phát triển hệ thống chống chịu mạng.",
        ],
        font_size=18,
        space_after=18,
    )

    OUT_PPTX.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(OUT_PPTX))
    clean_metadata(OUT_PPTX)
    print(f"Saved plain-Vietnamese 13-slide final deck: {OUT_PPTX}")


if __name__ == "__main__":
    build_deck()
