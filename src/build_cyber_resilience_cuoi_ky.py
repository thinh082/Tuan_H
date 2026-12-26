# -*- coding: utf-8 -*-
"""
Minimalist White-Background 14-slide presentation:
- Clean white background (#FFFFFF), black/gray typography (#181818 / #666666), concise text
- Consistent clean tables with light blue header (#D6E8FA) across structured slides
- Bullet format on Slide 3 (An ninh mang vs Kha nang chong chiu)
- Split Storm-0558 and XZ Utils into 2 separate table slides (Slides 9 & 10)
- Final-term DSS proposal (Selected Cells + AHP CR < 0.1 + WSM) in Slides 11-14
- No repetitive top kicker, bottom footer, or page numbers
"""

import os
import shutil
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement

ROOT = r"C:\Users\ADMIN\Documents\antigravity\beautiful-faraday"
OUT_PATH = os.path.join(ROOT, "output", "cyber_resilience_huong_cuoi_ky.pptx")
TMP_CUBE = os.path.join(ROOT, "tmp", "cube_figure3.png")
SCRATCH_CUBE = r"C:\Users\ADMIN\.gemini\antigravity-cli\brain\aedf8294-33be-4c20-9802-510deac6d9df\scratch\cube_icon.png"

if not os.path.exists(TMP_CUBE) and os.path.exists(SCRATCH_CUBE):
    os.makedirs(os.path.dirname(TMP_CUBE), exist_ok=True)
    shutil.copyfile(SCRATCH_CUBE, TMP_CUBE)

# Clean Minimal Palette + Light Blue Table Header ONLY
WHITE      = RGBColor(0xFF, 0xFF, 0xFF)
BLACK      = RGBColor(0x18, 0x18, 0x18)
GRAY       = RGBColor(0x66, 0x66, 0x66)
LINE_GRAY  = RGBColor(0xDC, 0xDC, 0xDC)
HEADER_BG  = RGBColor(0xD6, 0xE8, 0xFA)  # Light blue header (xanh dương nhạt)
ROW_ALT    = RGBColor(0xFA, 0xFC, 0xFF)  # Ultra-subtle tint for readability (almost white)

FONT = "Segoe UI"


def new_prs():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def make_slide(prs):
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sl.background.fill.solid()
    sl.background.fill.fore_color.rgb = WHITE
    return sl


def set_run_lang(run, lang="vi-VN"):
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", lang)


def add_line(slide, x, y, w, h=0.015, color=LINE_GRAY):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()
    return sh


def add_text(slide, x, y, w, h, text, size=18, color=BLACK, bold=False,
             align=PP_ALIGN.LEFT, line_spacing=1.22):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = line
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = color
        set_run_lang(r)
    return tb


def add_bullets(slide, x, y, w, h, items, size=18, color=BLACK, space_after=14, line_spacing=1.30):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.02)
    tf.margin_right = Inches(0.02)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = f"•  {item}"
        r.font.name = FONT
        r.font.size = Pt(size)
        r.font.color.rgb = color
        set_run_lang(r)
    return tb


def add_title(slide, title, subtitle=None):
    add_text(slide, 0.72, 0.58, 10.6, 0.72, title, size=28, color=BLACK, bold=True)
    if subtitle:
        add_text(slide, 0.72, 1.40, 11.4, 0.42, subtitle, size=15, color=GRAY, bold=True)


def add_cube_icon(slide):
    if os.path.exists(TMP_CUBE):
        slide.shapes.add_picture(TMP_CUBE, Inches(11.35), Inches(0.58), width=Inches(1.20))


def set_cell_border(cell, color_hex="CBD5E1", width_emu="9525"):
    tcPr = cell._tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        for existing in tcPr.findall(f"{{http://schemas.openxmlformats.org/drawingml/2006/main}}{edge}"):
            tcPr.remove(existing)
        ln = OxmlElement(f"a:{edge}")
        ln.set("w", width_emu)
        ln.set("cap", "flat")
        ln.set("cmpd", "sng")
        ln.set("algn", "ctr")
        solidFill = OxmlElement("a:solidFill")
        srgbClr = OxmlElement("a:srgbClr")
        srgbClr.set("val", color_hex)
        solidFill.append(srgbClr)
        ln.append(solidFill)
        tcPr.append(ln)


def style_cell(cell, text, size=15.5, color=BLACK, bold=False, bg=WHITE, align=PP_ALIGN.LEFT):
    cell.fill.solid()
    cell.fill.fore_color.rgb = bg
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(0.14)
    cell.margin_right = Inches(0.14)
    cell.margin_top = Inches(0.08)
    cell.margin_bottom = Inches(0.08)
    tf = cell.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = 1.20
    r = p.add_run()
    r.text = text
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.color.rgb = color
    set_run_lang(r)
    set_cell_border(cell)


def add_styled_table(slide, x, y, w, h, col_widths, headers, rows,
                     header_size=15.5, body_size=15.5,
                     bold_cols=(0,), center_cols=()):
    t_sh = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = t_sh.table
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw)

    # Light blue header row
    for ci, htxt in enumerate(headers):
        al = PP_ALIGN.CENTER if ci in center_cols else PP_ALIGN.LEFT
        style_cell(tbl.cell(0, ci), htxt, size=header_size, color=BLACK, bold=True, bg=HEADER_BG, align=al)

    # Data rows
    for ri, row in enumerate(rows, 1):
        rbg = WHITE if ri % 2 == 1 else ROW_ALT
        for ci, val in enumerate(row):
            al = PP_ALIGN.CENTER if ci in center_cols else PP_ALIGN.LEFT
            style_cell(tbl.cell(ri, ci), val, size=body_size, color=BLACK,
                       bold=(ci in bold_cols), bg=rbg, align=al)
    return tbl


def build_deck():
    prs = new_prs()

    # --------------------------------------------------------------------------
    # SLIDE 1: TRANG BÌA
    # --------------------------------------------------------------------------
    s1 = make_slide(prs)
    add_text(s1, 0.85, 1.55, 11.6, 1.85,
             "From cybersecurity to cyber resilience:\na systemic and scalable approach for\nimproving resilience and adaptive capacity",
             size=31, color=BLACK, bold=True, line_spacing=1.22)
    add_line(s1, 0.85, 3.75, 2.2, 0.025, BLACK)
    add_text(s1, 0.85, 4.15, 9.5, 2.25,
             "Họ và tên: Nguyễn Hoàng Tuấn\n"
             "MSSV: 1150070049\n"
             "Môn học: An toàn hệ thống thông tin\n"
             "GVHD: ThS Phạm Trọng Huynh",
             size=18.5, color=BLACK, line_spacing=1.50)

    # --------------------------------------------------------------------------
    # SLIDE 2: BÀI BÁO ĐẶT RA VẤN ĐỀ GÌ? (Dạng bảng)
    # --------------------------------------------------------------------------
    s2 = make_slide(prs)
    add_title(s2, "Bài báo đặt ra vấn đề gì?")
    add_text(s2, 0.72, 1.48, 11.8, 0.90,
             "Sự cố mạng có thể lan từ một thành phần kỹ thuật sang hoạt động của cả tổ chức và các bên liên quan.",
             size=20, color=BLACK, line_spacing=1.28)
    add_styled_table(
        s2, 0.72, 2.55, 11.85, 3.15,
        col_widths=[1.25, 4.10, 6.50],
        headers=["STT", "Vấn đề chính", "Ý nghĩa thực tiễn"],
        rows=[
            ("01", "Đe dọa ngày càng phức tạp", "Tấn công có chủ đích, chuỗi cung ứng và mã độc tống tiền gia tăng."),
            ("02", "Hệ thống phụ thuộc lẫn nhau", "Sự cố tại một thành phần có thể gây gián đoạn dây chuyền."),
            ("03", "Cần duy trì chức năng cốt lõi", "Tổ chức phải tiếp tục vận hành ngay cả khi đang chịu sự cố."),
        ],
        header_size=15.5, body_size=15.5, bold_cols=(0, 1), center_cols=(0,)
    )
    add_text(s2, 0.72, 6.12, 11.8, 0.50,
             "Tác giả đề xuất Cyber Resilience Cube để hỗ trợ phân tích.",
             size=17.5, color=GRAY, bold=True)

    # --------------------------------------------------------------------------
    # SLIDE 3: AN NINH MẠNG VÀ KHẢ NĂNG CHỐNG CHỊU (Dạng chấm)
    # --------------------------------------------------------------------------
    s3 = make_slide(prs)
    add_title(s3, "An ninh mạng và khả năng chống chịu")

    add_text(s3, 0.72, 1.85, 5.4, 0.42, "AN NINH MẠNG", size=17, color=GRAY, bold=True)
    add_bullets(s3, 0.72, 2.42, 5.3, 2.75, [
        "Bảo vệ hệ thống và dữ liệu trước các mối đe dọa.",
        "Trọng tâm: phòng ngừa và kiểm soát truy cập.",
        "Ví dụ: xác thực, phân quyền, vá lỗ hổng.",
    ], size=17.5, space_after=14)

    add_line(s3, 6.45, 1.85, 0.015, 3.30)

    add_text(s3, 6.90, 1.85, 5.6, 0.42, "KHẢ NĂNG CHỐNG CHỊU", size=17, color=GRAY, bold=True)
    add_bullets(s3, 6.90, 2.42, 5.6, 2.75, [
        "Chuẩn bị, chịu tác động, phục hồi và thích nghi khi có sự cố.",
        "Mục tiêu: duy trì chức năng quan trọng.",
        "Không đồng nghĩa với việc không bao giờ bị tấn công.",
    ], size=17.5, space_after=14)

    add_line(s3, 0.72, 5.55, 11.85, 0.015)
    add_text(s3, 0.72, 5.82, 11.85, 0.90,
             "Phân tích 49 tài liệu chính sách của tác giả cho thấy hầu hết mới tập trung vào biện pháp kỹ thuật ngắn hạn; giai đoạn thích nghi và cấp hệ sinh thái còn rất ít được đề cập.",
             size=16, color=GRAY, line_spacing=1.28)

    # --------------------------------------------------------------------------
    # SLIDE 4: BỐN SỰ CỐ ĐƯỢC BÀI BÁO NÊU (Dạng bảng)
    # --------------------------------------------------------------------------
    s4 = make_slide(prs)
    add_title(s4, "Bốn sự cố được bài báo nêu")
    add_styled_table(
        s4, 0.72, 1.75, 11.85, 4.75,
        col_widths=[1.45, 3.15, 7.25],
        headers=["Năm", "Sự cố", "Diễn biến & tác động chính"],
        rows=[
            ("2020", "SolarWinds", "Bản cập nhật phần mềm bị xâm nhập, ảnh hưởng nhiều khách hàng và cơ quan."),
            ("2021", "Colonial Pipeline", "Mã độc tống tiền gây gián đoạn hoạt động doanh nghiệp và cung ứng nhiên liệu."),
            ("2023", "Storm-0558", "Hạ tầng xác thực bị khai thác để truy cập trái phép email đám mây."),
            ("2024", "XZ Utils", "Mã độc được cài vào một thư viện phần mềm nguồn mở phổ biến."),
        ],
        header_size=15.5, body_size=15.5, bold_cols=(0, 1), center_cols=(0,)
    )

    # --------------------------------------------------------------------------
    # SLIDE 5: CHIỀU 1 — GIAI ĐOẠN CHỐNG CHỊU (Dạng bảng)
    # --------------------------------------------------------------------------
    s5 = make_slide(prs)
    add_title(s5, "Chiều 1: Giai đoạn chống chịu", "KHI NÀO CẦN NĂNG LỰC NÀY?")
    add_cube_icon(s5)
    add_styled_table(
        s5, 0.72, 2.15, 11.85, 4.50,
        col_widths=[4.05, 7.80],
        headers=["Giai đoạn", "Nội dung chính"],
        rows=[
            ("PLAN · Chuẩn bị", "Sao lưu dữ liệu và phân công xử lý trước sự cố."),
            ("ABSORB · Chống chịu", "Hạn chế gián đoạn và duy trì chức năng quan trọng."),
            ("RECOVER · Phục hồi", "Khôi phục dữ liệu và đưa hệ thống hoạt động trở lại."),
            ("ADAPT · Thích nghi", "Rút kinh nghiệm và cải tiến hệ thống sau sự cố."),
        ],
        header_size=15.5, body_size=16, bold_cols=(0,)
    )

    # --------------------------------------------------------------------------
    # SLIDE 6: CHIỀU 2 — QUY MÔ HỆ THỐNG (Dạng bảng)
    # --------------------------------------------------------------------------
    s6 = make_slide(prs)
    add_title(s6, "Chiều 2: Quy mô hệ thống", "ĐANG XEM XÉT Ở PHẠM VI NÀO?")
    add_cube_icon(s6)
    add_styled_table(
        s6, 0.72, 2.15, 11.85, 4.50,
        col_widths=[4.05, 7.80],
        headers=["Quy mô", "Phạm vi áp dụng"],
        rows=[
            ("COMPONENT · Thành phần", "Một máy tính, thiết bị hoặc thư viện phần mềm."),
            ("SYSTEM · Hệ thống", "Hệ thống bán hàng hoặc mạng nội bộ doanh nghiệp."),
            ("ORGANIZATION · Tổ chức", "Công ty sở hữu, quản trị và vận hành hệ thống."),
            ("ECOSYSTEM · Hệ sinh thái", "Công ty, nhà cung cấp, đối tác và khách hàng."),
        ],
        header_size=15.5, body_size=16, bold_cols=(0,)
    )

    # --------------------------------------------------------------------------
    # SLIDE 7: CHIỀU 3 — LĨNH VỰC NĂNG LỰC (Dạng bảng)
    # --------------------------------------------------------------------------
    s7 = make_slide(prs)
    add_title(s7, "Chiều 3: Lĩnh vực năng lực", "CẦN LOẠI NĂNG LỰC GÌ?")
    add_cube_icon(s7)
    add_styled_table(
        s7, 0.72, 2.15, 11.85, 4.50,
        col_widths=[4.05, 7.80],
        headers=["Lĩnh vực năng lực", "Ví dụ cụ thể"],
        rows=[
            ("TECHNICAL · Kỹ thuật", "Sao lưu, kiểm soát truy cập và gia cố hạ tầng."),
            ("HUMAN · Con người", "Nhân viên biết nhận diện, báo cáo và ứng phó sự cố."),
            ("ORGANIZATIONAL · Tổ chức", "Trách nhiệm, ngân sách và quy trình vận hành liên tục."),
            ("SOCIAL / INSTITUTIONAL", "Phối hợp với nhà cung cấp, quy định và sự tin cậy."),
        ],
        header_size=15.5, body_size=16, bold_cols=(0,)
    )

    # --------------------------------------------------------------------------
    # SLIDE 8: BA CHIỀU KẾT HỢP NHƯ THẾ NÀO?
    # --------------------------------------------------------------------------
    s8 = make_slide(prs)
    add_title(s8, "Ba chiều kết hợp như thế nào?")
    add_cube_icon(s8)
    add_styled_table(
        s8, 0.72, 1.95, 11.85, 2.15,
        col_widths=[3.95, 3.95, 3.95],
        headers=["Khi nào? (Giai đoạn)", "Ở phạm vi nào? (Quy mô)", "Loại năng lực gì? (Lĩnh vực)"],
        rows=[
            ("RECOVER · Phục hồi", "SYSTEM · Hệ thống", "TECHNICAL · Kỹ thuật"),
        ],
        header_size=15.5, body_size=19, bold_cols=(0, 1, 2), center_cols=(0, 1, 2)
    )
    add_text(s8, 0.72, 4.55, 11.8, 1.15,
             "Câu hỏi ví dụ: Doanh nghiệp có thể khôi phục hệ thống bán hàng từ bản sao lưu đã kiểm thử chưa?",
             size=20, color=BLACK, line_spacing=1.32)
    add_text(s8, 0.72, 5.95, 11.8, 0.50,
             "Một giao điểm = 1 giai đoạn + 1 quy mô + 1 lĩnh vực  (4 × 4 × 4 = 64 giao điểm).",
             size=17, color=GRAY, bold=True)

    # --------------------------------------------------------------------------
    # SLIDE 9: ỨNG DỤNG THỰC TẾ — STORM-0558 (2023) (Tách riêng, dạng bảng)
    # --------------------------------------------------------------------------
    s9 = make_slide(prs)
    add_title(s9, "Ứng dụng thực tế: Storm-0558 (2023)",
              "KHAI THÁC HẠ TẦNG XÁC THỰC ĐỂ TRUY CẬP EMAIL ĐÁM MÂY (TRANG 6)")
    add_styled_table(
        s9, 0.72, 2.15, 11.85, 3.80,
        col_widths=[4.35, 7.50],
        headers=["Giao điểm Cube", "Phân tích từ sự cố"],
        rows=[
            ("Absorb · Component · Technical", "Lỗi tại thành phần hạ tầng xác thực và quản lý khóa ký."),
            ("Recover · Organization · Human", "Phục hồi đòi hỏi phối hợp liên cơ quan và với nhà cung cấp để xoay vòng khóa."),
            ("Adapt · Ecosystem · Social/Inst.", "Bộc lộ rủi ro phụ thuộc một nền tảng cloud; thúc đẩy yêu cầu minh bạch nhà cung cấp."),
        ],
        header_size=15.5, body_size=15.5, bold_cols=(0,)
    )
    add_text(s9, 0.72, 6.22, 11.85, 0.55,
             "Nhận xét: Phản ứng thực tế vẫn tập trung vào sửa lỗi kỹ thuật, còn thiếu thích nghi ở cấp hệ sinh thái.",
             size=15.5, color=GRAY)

    # --------------------------------------------------------------------------
    # SLIDE 10: ỨNG DỤNG THỰC TẾ — XZ UTILS (2024) (Tách riêng, dạng bảng)
    # --------------------------------------------------------------------------
    s10 = make_slide(prs)
    add_title(s10, "Ứng dụng thực tế: XZ Utils (2024)",
              "MÃ ĐỘC CÀI VÀO THƯ VIỆN PHẦN MỀM NGUỒN MỞ PHỔ BIẾN (TRANG 6)")
    add_styled_table(
        s10, 0.72, 2.15, 11.85, 3.80,
        col_widths=[4.35, 7.50],
        headers=["Giao điểm Cube", "Phân tích từ sự cố"],
        rows=[
            ("Plan · Ecosystem · Technical", "Thiếu kiểm soát chủ động để kiểm tra các thư viện phần mềm phụ thuộc."),
            ("Absorb · System · Human", "Sự cố được phát hiện nhờ sự cảnh giác cá nhân, không phải từ cơ chế hệ thống."),
            ("Adapt · Organization · Organizational", "Thúc đẩy nhiều tổ chức rà soát lại quy trình quản trị phần mềm nguồn mở."),
        ],
        header_size=15.5, body_size=15.5, bold_cols=(0,)
    )
    add_text(s10, 0.72, 6.22, 11.85, 0.55,
             "Nhận xét: Cube chỉ rõ rủi ro chuỗi phụ thuộc mã nguồn mở và khoảng trống trong quản trị tổ chức.",
             size=15.5, color=GRAY)

    # --------------------------------------------------------------------------
    # SLIDE 11: GIỚI HẠN CỦA BÀI BÁO (Dạng bảng)
    # --------------------------------------------------------------------------
    s11 = make_slide(prs)
    add_title(s11, "Giới hạn của bài báo", "CƠ SỞ ĐỀ XUẤT HƯỚNG CUỐI KỲ")
    add_styled_table(
        s11, 0.72, 2.15, 11.85, 3.95,
        col_widths=[1.15, 3.45, 7.25],
        headers=["STT", "Giới hạn", "Nội dung cụ thể"],
        rows=[
            ("01", "Chưa có bộ tiêu chí", "Bài báo chia thành 64 giao điểm nhưng chưa quy định thang đo đánh giá cho từng ô (trang 5)."),
            ("02", "Nguồn lực có hạn", "Tổ chức không thể đầu tư cải thiện đồng thời cả 64 giao điểm mà cần chọn lọc."),
            ("03", "Thiếu công cụ ưu tiên", "Mục nghiên cứu tương lai đề xuất phát triển bộ chỉ số và công cụ hỗ trợ ra quyết định (trang 9)."),
        ],
        header_size=15.5, body_size=15.5, bold_cols=(0, 1), center_cols=(0,)
    )

    # --------------------------------------------------------------------------
    # SLIDE 12: HƯỚNG PHÁT TRIỂN CUỐI KỲ (Dạng bảng)
    # --------------------------------------------------------------------------
    s12 = make_slide(prs)
    add_title(s12, "Hướng phát triển cuối kỳ", "KẾT HỢP CUBE VỚI HỆ HỖ TRỢ RA QUYẾT ĐỊNH (AHP + WSM)")
    add_styled_table(
        s12, 0.72, 2.10, 11.85, 4.55,
        col_widths=[1.20, 3.45, 7.20],
        headers=["Bước", "Giai đoạn thực hiện", "Mô tả"],
        rows=[
            ("01", "Chọn giao điểm trọng yếu", "Lọc 12–16 giao điểm cốt lõi trong Cube phù hợp với mục tiêu tổ chức."),
            ("02", "Đánh giá theo 4 tiêu chí", "Chấm thang 1–5: Ảnh hưởng cốt lõi (C1), Thiếu hụt (C2), Lan truyền (C3), Khả thi (C4)."),
            ("03", "Tính trọng số AHP", "So sánh cặp để tìm trọng số khách quan và kiểm định tỷ số nhất quán CR < 0.1."),
            ("04", "Xếp hạng bằng WSM", "Tính điểm tổng hợp có trọng số để xác định giao điểm cần ưu tiên xử lý trước."),
        ],
        header_size=15.5, body_size=15.2, bold_cols=(0, 1), center_cols=(0,)
    )

    # --------------------------------------------------------------------------
    # SLIDE 13: XÁC ĐỊNH TRỌNG SỐ AHP & KIỂM ĐỊNH CR < 0.1 (Bảng header xanh nhạt)
    # --------------------------------------------------------------------------
    s13 = make_slide(prs)
    add_title(s13, "Xác định trọng số bằng AHP và kiểm định CR < 0.1",
              "MA TRẬN SO SÁNH CẶP MINH HỌA (THANG SAATY 1–9, n = 4)")

    add_styled_table(
        s13, 0.72, 2.22, 6.75, 3.25,
        col_widths=[2.35, 1.10, 1.10, 1.10, 1.10],
        headers=["Tiêu chí", "C1", "C2", "C3", "C4"],
        rows=[
            ("C1 · Ảnh hưởng cốt lõi", "1",   "2",   "3",   "4"),
            ("C2 · Mức thiếu hụt",     "1/2", "1",   "2",   "3"),
            ("C3 · Nguy cơ lan truyền","1/3", "1/2", "1",   "2"),
            ("C4 · Tính khả thi",      "1/4", "1/3", "1/2", "1"),
        ],
        header_size=14, body_size=13.5, bold_cols=(0,), center_cols=(1, 2, 3, 4)
    )

    add_text(s13, 7.88, 2.18, 4.7, 0.38, "TRỌNG SỐ TÍNH ĐƯỢC (W)", size=15, color=GRAY, bold=True)
    add_text(s13, 7.88, 2.65, 4.7, 1.80,
             "C1 (Ảnh hưởng):   0.466  (46.6%)\n"
             "C2 (Thiếu hụt):     0.277  (27.7%)\n"
             "C3 (Lan truyền):   0.161  (16.1%)\n"
             "C4 (Khả thi):         0.096  (9.6%)",
             size=15.8, color=BLACK, line_spacing=1.35)

    add_line(s13, 7.88, 4.62, 4.6, 0.015)

    add_text(s13, 7.88, 4.85, 4.7, 0.38, "KIỂM ĐỊNH NHẤT QUÁN", size=15, color=GRAY, bold=True)
    add_text(s13, 7.88, 5.30, 4.7, 1.40,
             "λmax = 4.031  ·  CI = 0.0103  ·  RI = 0.90\n"
             "CR = CI / RI = 0.0115 < 0.10  (Đạt)",
             size=15.8, color=BLACK, bold=True, line_spacing=1.40)

    add_text(s13, 0.72, 5.90, 6.75, 0.75,
             "Nếu CR ≥ 0.10, hệ thống yêu cầu điều chỉnh lại ma trận so sánh cặp.",
             size=14.5, color=GRAY)

    # --------------------------------------------------------------------------
    # SLIDE 14: MINH HỌA XẾP HẠNG ƯU TIÊN BẰNG WSM (Bảng header xanh nhạt)
    # --------------------------------------------------------------------------
    s14 = make_slide(prs)
    add_title(s14, "Minh họa xếp hạng ưu tiên giao điểm bằng WSM",
              "Sᵢ = 0.466·C1 + 0.277·C2 + 0.161·C3 + 0.096·C4   (THANG 1–5)")

    add_styled_table(
        s14, 0.72, 2.15, 11.85, 3.95,
        col_widths=[0.90, 5.20, 1.05, 1.05, 1.05, 1.05, 1.55],
        headers=["Hạng", "Giao điểm Cube trọng yếu", "C1", "C2", "C3", "C4", "Điểm WSM"],
        rows=[
            ("1", "Plan · Ecosystem · Technical  (Chuỗi cung ứng / SBOM)", "5", "5", "5", "2", "4.71"),
            ("2", "Recover · System · Technical  (Diễn tập khôi phục backup)", "5", "4", "4", "4", "4.47"),
            ("3", "Adapt · Organization · Human  (Học hỏi sau sự cố)", "4", "5", "3", "4", "4.12"),
            ("4", "Absorb · Component · Technical  (Xác thực & gia cố)", "4", "2", "3", "5", "3.38"),
            ("5", "Plan · Ecosystem · Social/Inst.  (Phối hợp nhà cung cấp)", "3", "4", "4", "2", "3.34"),
        ],
        header_size=14.5, body_size=14, bold_cols=(0, 6), center_cols=(0, 2, 3, 4, 5, 6)
    )

    add_text(s14, 0.72, 6.32, 11.85, 0.65,
             "Ghi chú: Bộ câu hỏi đánh giá, tập giao điểm trọng yếu và ma trận AHP sẽ được hoàn thiện và kiểm thử ở đồ án cuối kỳ.",
             size=14.8, color=GRAY)

    os.makedirs(os.path.dirname(OUT_PATH), exist_ok=True)
    prs.save(OUT_PATH)
    print(f"Built clean 14-slide table deck -> {OUT_PATH}")


if __name__ == "__main__":
    build_deck()
