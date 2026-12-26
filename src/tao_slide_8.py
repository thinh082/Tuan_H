import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def tao_slide_do_an_8_slide():
    prs = Presentation()
    # Chuan man hinh rong 16:9
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Bang mau thiet ke chuyen nghiep, sang trong
    COLOR_BG_WHITE = RGBColor(255, 255, 255)
    COLOR_NAVY_TITLE = RGBColor(15, 23, 42)    # #0F172A
    COLOR_PRIMARY = RGBColor(14, 116, 144)     # #0E7490 (Teal Cyan)
    COLOR_ACCENT = RGBColor(2, 132, 199)       # #0284C7 (Blue Accent)
    COLOR_TEXT_MAIN = RGBColor(51, 65, 85)     # #334155 (Slate Dark)
    COLOR_TEXT_MUTED = RGBColor(100, 116, 139) # #64748B
    COLOR_WHITE = RGBColor(255, 255, 255)
    COLOR_CARD_BG = RGBColor(248, 250, 252)    # #F8FAFC
    COLOR_CARD_BORDER = RGBColor(226, 232, 240)# #E2E8F0
    COLOR_HIGHLIGHT_BG = RGBColor(238, 242, 255)
    COLOR_HIGHLIGHT_BORDER = RGBColor(199, 210, 254)
    COLOR_WARNING_BG = RGBColor(254, 242, 242)
    COLOR_WARNING_BORDER = RGBColor(254, 202, 202)
    COLOR_SUCCESS_BG = RGBColor(240, 253, 244)
    COLOR_SUCCESS_BORDER = RGBColor(187, 247, 208)
    COLOR_SUCCESS_TEXT = RGBColor(21, 128, 61)
    
    blank_layout = prs.slide_layouts[6]
    
    def them_header(slide, so_trang, tieu_de, phu_de="", tag="PHẦN"):
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
        bar.fill.solid()
        bar.fill.fore_color.rgb = COLOR_PRIMARY
        bar.line.fill.background()
        
        badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.35), Inches(1.5), Inches(0.4))
        badge.fill.solid()
        badge.fill.fore_color.rgb = COLOR_CARD_BG
        badge.line.color.rgb = COLOR_CARD_BORDER
        tf_b = badge.text_frame
        p_b = tf_b.paragraphs[0]
        p_b.text = f"{tag} {so_trang:02d}"
        p_b.font.size = Pt(11)
        p_b.font.bold = True
        p_b.font.color.rgb = COLOR_PRIMARY
        p_b.alignment = PP_ALIGN.CENTER
        
        tb = slide.shapes.add_textbox(Inches(2.5), Inches(0.25), Inches(10.1), Inches(0.85))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = tieu_de
        p.font.size = Pt(21)
        p.font.bold = True
        p.font.color.rgb = COLOR_NAVY_TITLE
        
        if phu_de:
            p2 = tf.add_paragraph()
            p2.text = phu_de
            p2.font.size = Pt(12)
            p2.font.color.rgb = COLOR_TEXT_MUTED

    def tao_hop(slide, left, top, width, height, tieu_de="", noi_dung=[], bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=COLOR_PRIMARY, font_size=12.5):
        box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
        box.fill.solid()
        box.fill.fore_color.rgb = bg
        box.line.color.rgb = border
        box.line.width = Pt(1)
        
        tb = slide.shapes.add_textbox(Inches(left + 0.22), Inches(top + 0.18), Inches(width - 0.44), Inches(height - 0.36))
        tf = tb.text_frame
        tf.word_wrap = True
        
        if tieu_de:
            p0 = tf.paragraphs[0]
            p0.text = tieu_de
            p0.font.size = Pt(font_size + 2.5)
            p0.font.bold = True
            p0.font.color.rgb = title_color
            p0.space_after = Pt(8)
            first_idx = 1
        else:
            first_idx = 0
            
        for idx, dong in enumerate(noi_dung):
            if idx == 0 and first_idx == 0:
                p = tf.paragraphs[0]
            else:
                p = tf.add_paragraph()
            p.text = dong
            p.font.size = Pt(font_size)
            p.font.color.rgb = COLOR_TEXT_MAIN
            p.space_after = Pt(5)
            if dong.startswith("•") or dong.startswith("–") or dong.startswith("1.") or dong.startswith("2.") or dong.startswith("3.") or dong.startswith("4.") or dong.startswith("5."):
                p.level = 0
        return box

    # =========================================================================
    # SLIDE 01: TRANG BÌA (NỀN TRẮNG TINH TẾ)
    # =========================================================================
    slide1 = prs.slides.add_slide(blank_layout)
    bg1 = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = COLOR_BG_WHITE
    bg1.line.fill.background()
    
    top_bar = slide1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.18))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = COLOR_PRIMARY
    top_bar.line.fill.background()

    # Tag loai bao cao
    badge1 = slide1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(1.2), Inches(3.6), Inches(0.45))
    badge1.fill.solid()
    badge1.fill.fore_color.rgb = COLOR_CARD_BG
    badge1.line.color.rgb = COLOR_CARD_BORDER
    tf_b1 = badge1.text_frame
    pb1 = tf_b1.paragraphs[0]
    pb1.text = "BÁO CÁO TIỂU LUẬN / ĐỒ ÁN GIỮA KỲ"
    pb1.font.size = Pt(11.5)
    pb1.font.bold = True
    pb1.font.color.rgb = COLOR_PRIMARY
    pb1.alignment = PP_ALIGN.CENTER

    # Ten de tai
    tb_title = slide1.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.333), Inches(2.2))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    p_t1 = tf_t.paragraphs[0]
    p_t1.text = "Zero Trust maturity assessment cho doanh nghiệp nhỏ giả lập"
    p_t1.font.size = Pt(32)
    p_t1.font.bold = True
    p_t1.font.color.rgb = COLOR_NAVY_TITLE
    p_t1.space_after = Pt(10)
    
    p_t2 = tf_t.add_paragraph()
    p_t2.text = "Tái lập phương pháp luận bài báo khoa học Q1 (Journal of Cybersecurity, DOI: 10.1093/cybsec/tyag011) & Triển khai thực nghiệm định lượng"
    p_t2.font.size = Pt(14)
    p_t2.font.color.rgb = COLOR_TEXT_MUTED

    # Hop thong tin sinh vien & GVHD
    info_card = slide1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.0), Inches(4.3), Inches(11.333), Inches(2.3))
    info_card.fill.solid()
    info_card.fill.fore_color.rgb = COLOR_CARD_BG
    info_card.line.color.rgb = COLOR_CARD_BORDER
    info_card.line.width = Pt(1.5)

    tb_info = slide1.shapes.add_textbox(Inches(1.4), Inches(4.5), Inches(10.5), Inches(1.9))
    tf_info = tb_info.text_frame
    tf_info.word_wrap = True
    
    p_i1 = tf_info.paragraphs[0]
    p_i1.text = "THÔNG TIN THỰC HIỆN ĐỀ TÀI"
    p_i1.font.size = Pt(13)
    p_i1.font.bold = True
    p_i1.font.color.rgb = COLOR_PRIMARY
    p_i1.space_after = Pt(12)
    
    p_i2 = tf_info.add_paragraph()
    p_i2.text = "• Sinh viên thực hiện:   Nguyễn Hoàng Tuấn\n• Mã số sinh viên:       1150070049\n• Giảng viên hướng dẫn: ThS Phạm Trọng Huynh"
    p_i2.font.size = Pt(14)
    p_i2.font.color.rgb = COLOR_TEXT_MAIN
    p_i2.space_after = Pt(6)

    # =========================================================================
    # SLIDE 02: BỐI CẢNH NGHIÊN CỨU: TỪ BẢO MẬT TRUYỀN THỐNG SANG CYBER RESILIENCE
    # =========================================================================
    slide2 = prs.slides.add_slide(blank_layout)
    them_header(slide2, 2, "Bối Cảnh Nghiên Cứu: Từ Bảo Mật Truyền Thống Sang Cyber Resilience", 
                "Sự chuyển dịch tất yếu trong chiến lược phòng thủ an ninh thông tin", "LÝ THUYẾT")
    
    tao_hop(slide2, 0.8, 1.4, 5.7, 5.5, 
            "1. Thực trạng an ninh mạng",
            [
                "• Mô hình phòng thủ chu vi truyền thống:",
                "  Tập trung toàn lực dựng tường bảo vệ kiên cố ở cửa ngõ, ngầm mặc định bên trong mạng là môi trường an toàn và đáng tin cậy.",
                "",
                "• Thực tế tấn công hiện đại:",
                "  Kẻ tấn công liên tục đổi mới phương thức: giả mạo lừa đảo người dùng, khai thác lỗ hổng phần mềm, mua bán tài khoản nội bộ.",
                "",
                "• Hậu quả sụp đổ dây chuyền:",
                "  Chỉ cần lớp vỏ ranh giới bị chọc thủng một lần, mã độc có thể tự do lây lan trên toàn bộ hệ thống do thiếu vắng cơ chế kiểm soát bên trong."
            ],
            bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=RGBColor(220, 38, 38))

    tao_hop(slide2, 6.8, 1.4, 5.7, 5.5, 
            "2. Bài toán mà bài báo đặt ra",
            [
                "• Chấp nhận tiên đề thực tế:",
                "  Không tồn tại hệ thống phức tạp nào an toàn 100%; sự cố rò rỉ hoặc thâm nhập mạng là điều tất yếu sẽ xảy ra.",
                "",
                "• Chuyển dịch tư duy sang Cyber Resilience:",
                "  Thay vì chỉ phòng thủ thụ động ngăn chặn ở cửa, tổ chức phải nâng cao năng lực chịu đòn, phản ứng và hồi phục thích ứng.",
                "",
                "• Mục tiêu cốt lõi của bài báo:",
                "  Duy trì hoạt động của các dịch vụ then chốt ngay cả khi đang bị tấn công, đồng thời học hỏi để mạnh mẽ hơn sau sự cố."
            ],
            bg=COLOR_HIGHLIGHT_BG, border=COLOR_HIGHLIGHT_BORDER, title_color=COLOR_PRIMARY)

    # =========================================================================
    # SLIDE 03: MÔ HÌNH ĐÁNH GIÁ: KHUNG LẬP PHƯƠNG CYBER RESILIENCE CUBE
    # =========================================================================
    slide3 = prs.slides.add_slide(blank_layout)
    them_header(slide3, 3, "Mô Hình Đánh Giá: Khung Lập Phương Cyber Resilience Cube", 
                "Mô hình khối lập phương 3 chiều chuẩn hóa toàn bộ năng lực bảo vệ từ bài báo gốc", "LÝ THUYẾT")

    tao_hop(slide3, 0.8, 1.4, 3.7, 4.3, 
            "Chiều 1: Thời Gian",
            [
                "4 pha vòng đời sự cố an ninh:",
                "",
                "• Lập kế hoạch (Plan): Chuẩn bị kịch bản, chính sách dự phòng.",
                "• Chịu đòn (Absorb): Hấp thụ cú sốc, khoanh vùng cô lập mã độc.",
                "• Khôi phục (Recover): Khôi phục dịch vụ cốt lõi nhanh chóng.",
                "• Thích ứng (Adapt): Cải tiến hệ thống sau tấn công."
            ],
            bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=COLOR_PRIMARY)

    tao_hop(slide3, 4.8, 1.4, 3.7, 4.3, 
            "Chiều 2: Quy Mô",
            [
                "5 cấp bậc phạm vi bảo vệ:",
                "",
                "• Linh kiện phần cứng (Component)",
                "• Thiết bị đầu cuối (Device)",
                "• Hệ thống con & Mạng (Subsystem)",
                "• Toàn bộ doanh nghiệp (Enterprise)",
                "• Chuỗi cung ứng đối tác (Supply Chain)"
            ],
            bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=COLOR_ACCENT)

    tao_hop(slide3, 8.8, 1.4, 3.7, 4.3, 
            "Chiều 3: Lĩnh Vực",
            [
                "4 trụ cột tổ chức cần đầu tư:",
                "",
                "• Kỹ thuật (Technical): Công cụ, giải pháp bảo mật phần mềm.",
                "• Quy trình (Operational): Quy chế phân quyền, sao lưu định kỳ.",
                "• Con người (Human): Đào tạo nhận thức an ninh nhân viên.",
                "• Thể chế (Institutional): Luật lệ, tuân thủ tiêu chuẩn."
            ],
            bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=RGBColor(21, 128, 61))

    tao_hop(slide3, 0.8, 5.9, 11.7, 1.1,
            "",
            ["Ý nghĩa phương pháp luận: Khối lập phương Cyber Resilience Cube giúp tổ chức định hình năng lực phòng thủ toàn diện trên cả 3 trục không gian, tránh việc chỉ đầu tư cục bộ vào một vài thiết bị kỹ thuật mà bỏ quên con người và quy trình."],
            bg=COLOR_HIGHLIGHT_BG, border=COLOR_HIGHLIGHT_BORDER, font_size=12)

    # =========================================================================
    # SLIDE 04: NĂM HẠN CHẾ CỐT TỬ CỦA BÀI BÁO GỐC
    # =========================================================================
    slide4 = prs.slides.add_slide(blank_layout)
    them_header(slide4, 4, "Năm Hạn Chế Cốt Tử Của Bài Báo Gốc", 
                "Những điểm nghẽn phương pháp luận làm cơ sở then chốt cho việc phát triển đồ án thực hành", "LÝ THUYẾT")

    tao_hop(slide4, 0.8, 1.4, 11.7, 4.2, 
            "5 Hạn chế phương pháp luận của bài báo gốc (Journal of Cybersecurity, 2026)",
            [
                "1. Hoàn toàn thiếu bộ dữ liệu số định lượng:",
                "   Tác giả chỉ đánh giá định tính trên khoảng 30 văn bản chính sách PDF của chính phủ Mỹ, không cung cấp bất kỳ bộ dữ liệu số kiểm toán mở nào.",
                "",
                "2. Không cung cấp công cụ phần mềm mã nguồn mở:",
                "   Nghiên cứu dừng lại ở mức mô hình khái niệm lý thuyết; không có mã nguồn, thư viện tính toán hay công cụ chạy tự động hóa nào được công bố.",
                "",
                "3. Thứ tự ưu tiên bỏ qua yếu tố chi phí (Cost-blind):",
                "   Công thức của bài báo chỉ nhân Mức nghiêm trọng với Khoảng cách Gap, dẫn đến việc ép doanh nghiệp làm ngay các giải pháp đắt đỏ tiền tỷ, gây tắc nghẽn ngân sách cho các doanh nghiệp nhỏ.",
                "",
                "4. Chưa tích hợp với các tiêu chuẩn dữ liệu mở hiện đại:",
                "   Phương pháp chưa áp dụng các định dạng máy đọc tiêu chuẩn như NIST OSCAL để tự động hóa đối chiếu kiểm soát.",
                "",
                "5. Thiếu kiểm chứng chu kỳ thống kê:",
                "   Được đánh giá một lần duy nhất theo góc nhìn chủ quan, chưa có kiểm thử mô phỏng đa chu kỳ để đo lường độ ổn định."
            ],
            bg=COLOR_WARNING_BG, border=COLOR_WARNING_BORDER, title_color=RGBColor(185, 28, 28), font_size=11.5)

    tao_hop(slide4, 0.8, 5.8, 11.7, 1.2,
            "",
            ["👉 Động lực của đồ án: Nhóm sinh viên đã hiện thực hóa mô hình lý thuyết của bài báo thành phần mềm kiểm toán thực tế, tích hợp chuẩn máy đọc NIST OSCAL và phát triển giải pháp tối ưu phù hợp với doanh nghiệp nhỏ."],
            bg=COLOR_SUCCESS_BG, border=COLOR_SUCCESS_BORDER, font_size=12.5)

    # =========================================================================
    # SLIDE 05: MÔ HÌNH ĐỒ ÁN & NGUỒN DỮ LIỆU THỰC NGHIỆM
    # =========================================================================
    slide5 = prs.slides.add_slide(blank_layout)
    them_header(slide5, 5, "Mô Hình Đồ Án & Nguồn Dữ Liệu Thực Nghiệm", 
                "Đánh giá Zero Trust cho doanh nghiệp nhỏ giả lập dựa trên chuẩn dữ liệu máy đọc NIST OSCAL", "ĐỒ ÁN")

    tao_hop(slide5, 0.8, 1.4, 5.7, 5.5,
            "1. Tích hợp Chuẩn mở NIST OSCAL",
            [
                "• Nguồn dữ liệu chính thống:",
                "  Sử dụng chuẩn OSCAL (Open Security Controls Assessment Language) từ kho lưu trữ chính thức của Viện Tiêu chuẩn và Công nghệ Quốc gia Hoa Kỳ (NIST).",
                "",
                "• Bộ tiêu chuẩn kiểm soát:",
                "  Tệp catalog NIST SP 800-53 rev 5 Moderate baseline gồm 177 biện pháp kiểm soát an ninh định dạng JSON máy đọc.",
                "",
                "• Khả năng tự động hóa vượt trội:",
                "  Chương trình tự động nạp và phân tích cú pháp toàn bộ 177 mã kiểm soát chỉ trong 10 mili-giây, đạt độ bao phủ bằng chứng 100%."
            ],
            bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=COLOR_PRIMARY)

    tao_hop(slide5, 6.8, 1.4, 5.7, 5.5,
            "2. Khung Rubric Đánh Giá 5 Trụ Cột",
            [
                "• Ánh xạ vào 5 trụ cột Zero Trust (CISA):",
                "  1. Identity (Định danh người dùng & tài khoản)",
                "  2. Device (Quản lý và kiểm kê thiết bị)",
                "  3. Network (Phân đoạn mạng và tường lửa)",
                "  4. Application (Bảo mật phần mềm & kiểm thử mã)",
                "  5. Data (Phân loại, mã hóa và ghi log dữ liệu)",
                "",
                "• Thang điểm Rubric chuẩn CMMI (1.0 đến 5.0):",
                "  – Đạt (100% mục tiêu): Đã vận hành hoàn thiện.",
                "  – Một phần (50% mục tiêu): Đang triển khai dở dang.",
                "  – Chưa đạt (Mức sàn 1.0): Chưa có chính sách/công cụ."
            ],
            bg=COLOR_HIGHLIGHT_BG, border=COLOR_HIGHLIGHT_BORDER, title_color=COLOR_ACCENT)

    # =========================================================================
    # SLIDE 06: KẾT QUẢ ĐÁNH GIÁ 5 TRỤ CỘT ZERO TRUST (TRỌNG TÂM DEMO)
    # =========================================================================
    slide6 = prs.slides.add_slide(blank_layout)
    them_header(slide6, 6, "Kết Quả Đánh Giá Hiện Trạng Năm Trụ Cột Zero Trust", 
                "Kết quả định lượng thực tế từ công cụ - Trọng tâm đối chiếu với phần chạy Demo", "ĐỒ ÁN")

    # 5 the hien thi 5 tru cot
    tru_cot_data = [
        ("Identity (Định danh)", "2.38", "4.50", "2.12", "Chưa bật MFA đồng bộ cho toàn thể nhân viên"),
        ("Device (Thiết bị)", "2.67", "4.33", "1.66", "Đã có hardening Linux, máy trạm chưa quản lý GPO"),
        ("Network (Mạng)", "2.83", "4.67", "1.84", "Có tường lửa biên, thiếu phân đoạn vi mô"),
        ("Application (Ứng dụng)", "1.83", "4.33", "2.50", "Yếu nhất: Chưa quét SAST và kiểm thử mã nguồn"),
        ("Data (Dữ liệu)", "2.50", "4.75", "2.25", "Chưa tập trung log truy cập dữ liệu về SIEM")
    ]
    
    for i, (tc_name, cur, tar, gap, note) in enumerate(tru_cot_data):
        y_pos = 1.35 + i * 0.92
        is_weakest = (tc_name.startswith("Application"))
        bg_col = COLOR_WARNING_BG if is_weakest else COLOR_CARD_BG
        brd_col = COLOR_WARNING_BORDER if is_weakest else COLOR_CARD_BORDER
        txt_col = RGBColor(185, 28, 28) if is_weakest else COLOR_PRIMARY
        
        tao_hop(slide6, 0.8, y_pos, 7.5, 0.82, "", 
                [f"• {tc_name}:  {cur} - {tar}  (Khoảng cách Gap: {gap})\n  -> Thực trạng: {note}"],
                bg=bg_col, border=brd_col, font_size=11)

    # Hop tong ket ben phai & Demo callout
    tao_hop(slide6, 8.6, 1.35, 3.9, 2.5,
            "Nhận Xét & Kết Luận",
            [
                "• Điểm tổng thể: 2.44 / 5.0",
                "  (Mức độ trưởng thành: Đang phát triển)",
                "",
                "• Trọng tâm phòng thủ cần ưu tiên:",
                "  1. Ứng dụng (Gap 2.50 - Lớn nhất)",
                "  2. Dữ liệu (Gap 2.25)",
                "  3. Định danh (Gap 2.12)",
                "",
                "-> Doanh nghiệp cần tập trung vá lỗ hổng ứng dụng và xác thực trước mắt."
            ],
            bg=COLOR_HIGHLIGHT_BG, border=COLOR_HIGHLIGHT_BORDER, title_color=COLOR_PRIMARY, font_size=11)

    # Callout chuyen sang Terminal Demo
    box_demo = slide6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.6), Inches(4.05), Inches(3.9), Inches(2.75))
    box_demo.fill.solid()
    box_demo.fill.fore_color.rgb = COLOR_SUCCESS_BG
    box_demo.line.color.rgb = COLOR_SUCCESS_BORDER
    box_demo.line.width = Pt(2)
    tf_d = box_demo.text_frame
    tf_d.word_wrap = True
    
    pd0 = tf_d.paragraphs[0]
    pd0.text = "💻 THỰC HIỆN DEMO TRỰC TIẾP"
    pd0.font.size = Pt(13)
    pd0.font.bold = True
    pd0.font.color.rgb = COLOR_SUCCESS_TEXT
    pd0.space_after = Pt(8)
    
    pd1 = tf_d.add_paragraph()
    pd1.text = "Chuyển sang cửa sổ Terminal để chạy chương trình thực tế:\n"
    pd1.font.size = Pt(11)
    pd1.font.color.rgb = COLOR_TEXT_MAIN
    
    pd2 = tf_d.add_paragraph()
    pd2.text = "> python Tuan_demo.py\n"
    pd2.font.size = Pt(12)
    pd2.font.bold = True
    pd2.font.color.rgb = COLOR_NAVY_TITLE
    
    pd3 = tf_d.add_paragraph()
    pd3.text = "Kết quả in ra 5 dòng khớp hoàn toàn với số liệu trên slide."
    pd3.font.size = Pt(10.5)
    pd3.font.color.rgb = COLOR_TEXT_MUTED

    # =========================================================================
    # SLIDE 07: ĐỀ XUẤT KẾ HOẠCH TRIỂN KHAI GIAI ĐOẠN CUỐI KỲ
    # =========================================================================
    slide7 = prs.slides.add_slide(blank_layout)
    them_header(slide7, 7, "Đề Xuất Kế Hoạch Triển Khai Giai Đoạn Cuối Kỳ", 
                "Các mục tiêu nghiên cứu và tính năng mở rộng trọng tâm cho giai đoạn hoàn thiện đề tài", "ĐỀ XUẤT")

    tao_hop(slide7, 0.8, 1.4, 3.7, 4.3, 
            "1. Mở Rộng Dữ Liệu Khảo Sát",
            [
                "Mục tiêu triển khai:",
                "",
                "• Quy mô khảo sát:",
                "  Nâng cấp từ 17 mã kiểm soát lên quét và đánh giá toàn bộ 177 mã trong catalog NIST SP 800-53 rev 5.",
                "",
                "• Kịch bản đa chi nhánh:",
                "  Bổ sung dữ liệu khảo sát thực tế tại các phòng ban khác nhau (Trụ sở, Chi nhánh vận hành, Trung tâm phần mềm).",
                "",
                "• Tự động sinh báo cáo kiểm toán tuân thủ chi tiết cho ban giám đốc."
            ],
            bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=COLOR_PRIMARY)

    tao_hop(slide7, 4.8, 1.4, 3.7, 4.3, 
            "2. Xây Dựng Web Dashboard",
            [
                "Mục tiêu giao diện:",
                "",
                "• Trực quan hóa tương tác:",
                "  Phát triển giao diện Web Dashboard (bằng HTML5/JS hoặc Streamlit) thân thiện cho người dùng doanh nghiệp.",
                "",
                "• Biểu đồ Radar 5 trụ cột:",
                "  Vẽ biểu đồ mạng nhện trực quan so sánh Điểm hiện tại vs Mục tiêu cần đạt của 5 trụ cột Zero Trust.",
                "",
                "• Bản đồ nhiệt (Heatmap) thể hiện mức độ rủi ro theo từng phòng ban."
            ],
            bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=COLOR_ACCENT)

    tao_hop(slide7, 8.8, 1.4, 3.7, 4.3, 
            "3. Thuật Toán Tối Ưu Ngân Sách",
            [
                "Mục tiêu giải thuật:",
                "",
                "• Mô hình toán Knapsack:",
                "  Áp dụng bài toán cái túi đa ràng buộc (Multi-dimensional Knapsack) để tối đa hóa điểm an ninh với hạn mức kinh phí.",
                "",
                "• Lập kế hoạch theo quý:",
                "  Tự động chia lộ trình khắc phục thành 4 quý (Q1 - Q4) phù hợp dòng tiền của doanh nghiệp nhỏ.",
                "",
                "• Đánh giá hiệu quả kinh tế (Security ROI) cho từng đồng vốn đầu tư."
            ],
            bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=RGBColor(21, 128, 61))

    tao_hop(slide7, 0.8, 5.9, 11.7, 1.1,
            "",
            ["Cam kết giai đoạn cuối kỳ: Đồ án sẽ phát triển từ một công cụ dòng lệnh phân tích đánh giá trở thành một nền tảng quản trị Zero Trust hoàn chỉnh, có giao diện trực quan và giải thuật tối ưu hóa tài chính cho doanh nghiệp vừa và nhỏ."],
            bg=COLOR_HIGHLIGHT_BG, border=COLOR_HIGHLIGHT_BORDER, font_size=12)

    # =========================================================================
    # SLIDE 08: LỜI CẢM ƠN THẦY ĐÃ LẮNG NGHE
    # =========================================================================
    slide8 = prs.slides.add_slide(blank_layout)
    bg8 = slide8.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg8.fill.solid()
    bg8.fill.fore_color.rgb = COLOR_BG_WHITE
    bg8.line.fill.background()
    
    top_bar8 = slide8.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.18))
    top_bar8.fill.solid()
    top_bar8.fill.fore_color.rgb = COLOR_PRIMARY
    top_bar8.line.fill.background()

    card_end = slide8.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.5), Inches(1.2), Inches(10.333), Inches(5.1))
    card_end.fill.solid()
    card_end.fill.fore_color.rgb = COLOR_CARD_BG
    card_end.line.color.rgb = COLOR_CARD_BORDER
    card_end.line.width = Pt(1.5)

    tb_end = slide8.shapes.add_textbox(Inches(1.8), Inches(1.5), Inches(9.7), Inches(4.5))
    tf_e = tb_end.text_frame
    tf_e.word_wrap = True
    
    pe0 = tf_e.paragraphs[0]
    pe0.text = "TỔNG KẾT BÁO CÁO GIỮA KỲ"
    pe0.font.size = Pt(13)
    pe0.font.bold = True
    pe0.font.color.rgb = COLOR_PRIMARY
    pe0.alignment = PP_ALIGN.CENTER
    pe0.space_after = Pt(12)
    
    pe1 = tf_e.add_paragraph()
    pe1.text = "CẢM ƠN THẦY ĐÃ LẮNG NGHE!"
    pe1.font.size = Pt(32)
    pe1.font.bold = True
    pe1.font.color.rgb = COLOR_NAVY_TITLE
    pe1.alignment = PP_ALIGN.CENTER
    pe1.space_after = Pt(14)
    
    pe2 = tf_e.add_paragraph()
    pe2.text = "Đề tài: Zero Trust maturity assessment cho doanh nghiệp nhỏ giả lập"
    pe2.font.size = Pt(15)
    pe2.font.color.rgb = COLOR_TEXT_MUTED
    pe2.alignment = PP_ALIGN.CENTER
    pe2.space_after = Pt(8)
    
    pe3 = tf_e.add_paragraph()
    pe3.text = "Sinh viên thực hiện: Nguyễn Hoàng Tuấn  •  MSSV: 1150070049\nGiảng viên hướng dẫn: ThS Phạm Trọng Huynh"
    pe3.font.size = Pt(14)
    pe3.font.bold = True
    pe3.font.color.rgb = COLOR_TEXT_MAIN
    pe3.alignment = PP_ALIGN.CENTER
    pe3.space_after = Pt(20)

    pe4 = tf_e.add_paragraph()
    pe4.text = "Em xin chân thành cảm ơn Thầy và rất mong nhận được những nhận xét, góp ý quý báu\nđể nhóm hoàn thiện đề tài xuất sắc nhất trong giai đoạn cuối kỳ!"
    pe4.font.size = Pt(13)
    pe4.font.italic = True
    pe4.font.color.rgb = COLOR_PRIMARY
    pe4.alignment = PP_ALIGN.CENTER

    # Luu file
    output_path = os.path.join(os.path.dirname(os.path.dirname(__file__)), "bao_cao_giua_ky_8_slide.pptx")
    prs.save(output_path)
    print(f"[OK] Da tao thanh cong file: {output_path}")

if __name__ == "__main__":
    tao_slide_do_an_8_slide()
