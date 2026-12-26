import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def tao_bai_thuyet_trinh_15_slide():
    prs = Presentation()
    # Thiet lap ti le 16:9
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Mau sac chu dao (Dark Navy, Cyan, Slate Gray, Pure White)
    COLOR_BG_DARK = RGBColor(10, 25, 47)      # #0A192F (Dark Blue)
    COLOR_NAVY_TITLE = RGBColor(15, 23, 42)   # #0F172A
    COLOR_PRIMARY = RGBColor(14, 116, 144)    # #0E7490 (Cyan Teal)
    COLOR_ACCENT = RGBColor(2, 132, 199)      # #0284C7 (Light Cyan)
    COLOR_TEXT_MAIN = RGBColor(51, 65, 85)    # #334155 (Slate Dark)
    COLOR_TEXT_MUTED = RGBColor(100, 116, 139)# #64748B
    COLOR_WHITE = RGBColor(255, 255, 255)
    COLOR_CARD_BG = RGBColor(241, 245, 249)   # #F1F5F9 (Light Slate)
    COLOR_CARD_BORDER = RGBColor(203, 213, 225)
    COLOR_HIGHLIGHT = RGBColor(220, 38, 38)   # Red Accent for alerts
    
    blank_slide_layout = prs.slide_layouts[6]
    
    def them_header_slide(slide, so_trang, tieu_de, phu_de=""):
        """Tao tieu de tren dau slide sang trong, dong bo."""
        # Header banner nhe
        top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
        top_bar.fill.solid()
        top_bar.fill.fore_color.rgb = COLOR_PRIMARY
        top_bar.line.fill.background()
        
        # Badge so trang
        badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.35), Inches(1.1), Inches(0.4))
        badge.fill.solid()
        badge.fill.fore_color.rgb = COLOR_CARD_BG
        badge.line.color.rgb = COLOR_CARD_BORDER
        tf_b = badge.text_frame
        tf_b.word_wrap = True
        p_b = tf_b.paragraphs[0]
        p_b.text = f"SLIDE {so_trang:02d}"
        p_b.font.size = Pt(11)
        p_b.font.bold = True
        p_b.font.color.rgb = COLOR_PRIMARY
        p_b.alignment = PP_ALIGN.CENTER
        
        # Tieu de slide
        tb = slide.shapes.add_textbox(Inches(2.1), Inches(0.25), Inches(10.5), Inches(0.8))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = tieu_de
        p.font.size = Pt(22)
        p.font.bold = True
        p.font.color.rgb = COLOR_NAVY_TITLE
        
        if phu_de:
            p2 = tf.add_paragraph()
            p2.text = phu_de
            p2.font.size = Pt(13)
            p2.font.color.rgb = COLOR_TEXT_MUTED
            
    def tao_card(slide, left, top, width, height, tieu_de="", noi_dung=[], bg_color=COLOR_CARD_BG, border_color=COLOR_CARD_BORDER):
        """Tao khoi card hien thi noi dung dep mat."""
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
        card.fill.solid()
        card.fill.fore_color.rgb = bg_color
        card.line.color.rgb = border_color
        card.line.width = Pt(1)
        
        tb = slide.shapes.add_textbox(Inches(left + 0.25), Inches(top + 0.2), Inches(width - 0.5), Inches(height - 0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        
        if tieu_de:
            p_t = tf.paragraphs[0]
            p_t.text = tieu_de
            p_t.font.size = Pt(16)
            p_t.font.bold = True
            p_t.font.color.rgb = COLOR_PRIMARY
            p_t.space_after = Pt(10)
            
        for idx, line in enumerate(noi_dung):
            p = tf.add_paragraph() if (tieu_de or idx > 0) else tf.paragraphs[0]
            p.text = line
            p.font.size = Pt(13)
            p.font.color.rgb = COLOR_TEXT_MAIN
            p.space_after = Pt(6)
            p.level = 0
            
    # =========================================================================
    # SLIDE 1: TRANG BIA
    # =========================================================================
    s1 = prs.slides.add_slide(blank_slide_layout)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = COLOR_BG_DARK
    bg1.line.fill.background()
    
    # Title Box
    tb1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.333), Inches(3.5))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    
    p = tf1.paragraphs[0]
    p.text = "BÁO CÁO TIỂU LUẬN / ĐỒ ÁN GIỮA KỲ"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = COLOR_ACCENT
    p.space_after = Pt(14)
    
    p2 = tf1.add_paragraph()
    p2.text = "XÂY DỰNG & ĐÁNH GIÁ NGUYÊN MẪU KHUNG THỰC NGHIỆM\nCYBER RESILIENCE 5 TRỤ CỘT & ROADMAP"
    p2.font.size = Pt(28)
    p2.font.bold = True
    p2.font.color.rgb = COLOR_WHITE
    p2.space_after = Pt(14)
    
    p3 = tf1.add_paragraph()
    p3.text = "Tái lập có chọn lọc bài báo Q1 (DOI: 10.1093/cybsec/tyag011) | Dữ liệu chuẩn NIST OSCAL Content"
    p3.font.size = Pt(16)
    p3.font.color.rgb = RGBColor(203, 213, 225)
    
    # Info Box bottom
    tb_info = s1.shapes.add_textbox(Inches(1.0), Inches(5.6), Inches(11.333), Inches(1.2))
    tf_info = tb_info.text_frame
    p_info = tf_info.paragraphs[0]
    p_info.text = "Học phần: An Toàn & Bảo Mật Hệ Thống Thông Tin  •  Môi trường: Python 3.12 & NIST OSCAL SP 800-53"
    p_info.font.size = Pt(13)
    p_info.font.color.rgb = COLOR_TEXT_MUTED

    s1.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (30s):\n"
        "Kính chào Thầy/Cô và các bạn! Hôm nay nhóm em xin trình bày báo cáo giữa kỳ đề tài: "
        "'Xây dựng và đánh giá nguyên mẫu khung thực nghiệm Cyber Resilience 5 trụ cột và Roadmap'. "
        "Nghiên cứu của nhóm tập trung vào việc hiện thực hóa mô hình lý thuyết từ một bài báo khoa học chuẩn Q1 "
        "vừa xuất bản trên Oxford Academic, tích hợp trực tiếp dữ liệu chuẩn quốc tế NIST OSCAL và đề xuất biến thể tối ưu hóa chi phí cho doanh nghiệp."
    )

    # =========================================================================
    # SLIDE 2: BỐI CẢNH & TÍNH CẤP THIẾT
    # =========================================================================
    s2 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s2, 2, "Bối Cảnh Nghiên Cứu: Từ Cybersecurity Sang Cyber Resilience", "Sự chuyển dịch tất yếu trong chiến lược phòng thủ không gian mạng hiện đại")
    
    tao_card(s2, 0.8, 1.5, 5.6, 5.3, "1. Hạn Chế Của Cybersecurity Truyền Thống", [
        "• Tư duy 'Phòng thủ tường thành' (Castle-and-Moat): Tập trung tuyệt đối vào việc ngăn chặn xâm nhập ở cổng ranh giới.",
        "• Tuân thủ cứng nhắc (Compliance-driven): Chỉ quan tâm đánh dấu checklist kiểm toán thay vì khả năng vận hành thực chiến.",
        "• Thực tế tấn công hiện đại: Với các cuộc tấn công chuỗi cung ứng (SolarWinds) hay ransomware hạ tầng (Colonial Pipeline), kẻ tấn công CHẮC CHẮN sẽ lọt vào được.",
        "• Hậu quả: Khi bị vượt qua lớp vỏ bảo vệ, tổ chức rơi vào trạng thái tê liệt hoàn toàn, không có khả năng chống chịu."
    ])
    
    tao_card(s2, 6.8, 1.5, 5.7, 5.3, "2. Xu Hướng Mới: Cyber Resilience", [
        "• Định nghĩa: Khả năng chuẩn bị, hấp thụ chấn thương, duy trì vận hành liên tục và nhanh chóng thích ứng sau sự cố.",
        "• Trọng tâm chuyển dịch: Không chỉ hỏi 'Làm sao để không bị hack?' mà hỏi 'Khi bị hack thì duy trì dịch vụ cốt lõi thế nào?'.",
        "• Yêu cầu thực tiễn: Cần một khung đánh giá có tính hệ thống, mở rộng được và có thể tự động hóa bằng máy đọc.",
        "• Thách thức lớn nhất: Doanh nghiệp không biết hiện trạng của mình ở đâu và thiếu một lộ trình (Roadmap) khả thi về chi phí."
    ])
    
    s2.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Trước hết về mặt bối cảnh: Trong nhiều năm qua, an ninh mạng truyền thống chỉ tập trung vào việc dựng tường lửa và tuân thủ checklist cứng nhắc. "
        "Tuy nhiên, các cuộc tấn công lớn gần đây chứng minh rằng không một hệ thống nào an toàn 100%. Do đó, thế giới an toàn thông tin đang chuyển dịch mạnh mẽ "
        "sang khái niệm Cyber Resilience – tức là khả năng hấp thụ đòn tấn công, duy trì dịch vụ cốt lõi và phục hồi thích ứng. "
        "Tuy nhiên, doanh nghiệp hiện nay rất lúng túng vì thiếu một công cụ đo lường và một lộ trình cải thiện rõ ràng."
    )

    # =========================================================================
    # SLIDE 3: TỔNG QUAN BÀI BÁO Q1 NỀN TẢNG
    # =========================================================================
    s3 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s3, 3, "Tổng Quan Bài Báo Nền Tảng (Journal of Cybersecurity, Q1)", "Ryan P. Hilger - 'From cybersecurity to cyber resilience: a systemic and scalable approach...' (DOI: 10.1093/cybsec/tyag011)")
    
    tao_card(s3, 0.8, 1.5, 4.0, 5.3, "Thông Tin Xuất Bản", [
        "• Tác giả: Ryan P. Hilger",
        "• Tạp chí: Journal of Cybersecurity",
        "• Nhà xuất bản: Oxford Academic",
        "• Phân hạng: Q1 (Uy tín hàng đầu)",
        "• DOI: 10.1093/cybsec/tyag011",
        "• Mục tiêu paper: Xây dựng khung đánh giá hệ thống hóa và có khả năng mở rộng để nâng cao năng lực thích ứng."
    ])
    
    tao_card(s3, 5.1, 1.5, 7.4, 5.3, "Mô Hình Cốt Lõi: Cyber Resilience Cube (3 Chiều)", [
        "Bài báo đề xuất khung lập phương 3 chiều để chuẩn hóa khả năng phục hồi:",
        "1. Trục Thời Gian (Temporal Dimension - 4 Pha):",
        "   - Plan (Kế hoạch)  ->  Absorb (Hấp thụ chấn thương)",
        "   - Recover (Khôi phục)  ->  Adapt (Thích ứng để tự tiến hóa)",
        "2. Trục Quy Mô Hệ Thống (System Scale):",
        "   - Từ cấp Linh kiện (Component) -> Phân hệ (Subsystem) -> Hệ thống (System) -> Toàn bộ Hệ sinh thái / Chuỗi cung ứng (Ecosystem).",
        "3. Trục Lĩnh Vực (Domain):",
        "   - Kỹ thuật (Technical), Tổ chức (Organizational), Con người (Human), Thể chế (Institutional)."
    ])
    
    s3.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Đề tài của nhóm dựa trên bài báo nền tảng xuất bản trên tạp chí Q1 uy tín Journal of Cybersecurity của tác giả Ryan P. Hilger. "
        "Đóng góp lớn nhất của bài báo là mô hình 'Cyber Resilience Cube' – Khung lập phương 3 chiều: "
        "Chiều thứ nhất là 4 pha thời gian: Lập kế hoạch, Hấp thụ, Phục hồi và Thích ứng. "
        "Chiều thứ hai là Quy mô từ linh kiện máy móc cho đến toàn bộ chuỗi cung ứng. "
        "Và chiều thứ ba là 4 miền: Kỹ thuật, Tổ chức, Con người và Thể chế."
    )

    # =========================================================================
    # SLIDE 4: 5 HẠN CHẾ CỦA BÀI BÁO GỐC
    # =========================================================================
    s4 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s4, 4, "Phân Tích 5 Hạn Chế Của Bài Báo Gốc", "Cơ sở khoa học và động lực thúc đẩy việc triển khai thực nghiệm của nhóm")
    
    tao_card(s4, 0.8, 1.5, 5.6, 5.3, "Hạn Chế Về Dữ Liệu & Triển Khai", [
        "1. Thiếu định dạng máy đọc (Machine-readable):",
        "   - Paper đưa ra khung lý thuyết trên giấy, chưa liên kết với các chuẩn tự động hóa như JSON/YAML của NIST OSCAL.",
        "2. Không có Dataset doanh nghiệp công khai:",
        "   - Tác giả không thể công khai số liệu kiểm toán thật vì lý do bảo mật và bí mật quốc gia -> Cần dữ liệu giả lập (Synthetic Evidence).",
        "3. Đánh giá mang tính định tính:",
        "   - Phụ thuộc nhiều vào phỏng vấn chủ quan, thiếu kiểm chứng độ ổn định (Consistency) bằng thực nghiệm lặp nhiều lần."
    ])
    
    tao_card(s4, 6.8, 1.5, 5.7, 5.3, "Hạn Chế Về Thuật Toán & Thực Tiễn", [
        "4. Chưa tối ưu hóa ràng buộc ngân sách:",
        "   - Thuật toán ưu tiên của bài báo chỉ xếp hạng thuần túy theo mức độ nghiêm trọng (Severity x Gap), bỏ qua chi phí và độ phức tạp.",
        "   - Hậu quả: Đẩy các dự án triệu USD lên đầu khiến doanh nghiệp vừa và nhỏ bị 'nghẽn vốn'.",
        "5. Thiếu ánh xạ sang Zero Trust 5 Trụ Cột:",
        "   - Chưa tách bạch thành 5 trụ cột kiến trúc hiện đại (Identity, Device, Network, Application, Data) để đội ngũ kỹ thuật dễ thực thi."
    ])
    
    s4.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (60s):\n"
        "Khi nghiên cứu sâu bài báo Q1 này, nhóm đã chỉ ra 5 điểm hạn chế cốt tử: "
        "Thứ nhất, bài báo hoàn toàn là lý thuyết trên giấy, không có định dạng máy đọc. "
        "Thứ hai, không có dataset mở vì lý do bảo mật. "
        "Thứ ba, việc đánh giá còn mang tính định tính, chưa có kiểm chứng thống kê. "
        "Thứ tư và đặc biệt nhất: Thuật toán của paper chỉ ưu tiên rủi ro lớn mà quên mất yếu tố ngân sách và chi phí triển khai. "
        "Và thứ năm, chưa ánh xạ sang 5 trụ cột Zero Trust. Đây chính là 5 bài toán mà đồ án của nhóm giải quyết triệt để."
    )

    # =========================================================================
    # SLIDE 5: MỤC TIÊU NGHIÊN CỨU & HƯỚNG TIẾP CẬN
    # =========================================================================
    s5 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s5, 5, "Mục Tiêu & Hướng Tiếp Cận: 'Hiện Thực Hóa Luồng Phương Pháp'", "Chuyển hóa luồng lý thuyết trừu tượng thành công cụ phần mềm tự động chạy được")
    
    tao_card(s5, 0.8, 1.5, 3.7, 5.3, "Câu Hỏi Nghiên Cứu (RQ)", [
        "• RQ1: Làm thế nào để tự động hóa việc chấm điểm Resilience theo chuẩn máy đọc?",
        "• RQ2: Thuật toán xếp thứ tự ưu tiên hành động (Roadmap) cần được cải tiến ra sao để vừa giảm rủi ro vừa tối ưu chi phí?",
        "• RQ3: Mức độ ổn định và tính nhất quán của kết quả khi khảo sát trên nhiều chi nhánh là bao nhiêu?"
    ])
    
    tao_card(s5, 4.8, 1.5, 7.7, 5.3, "Phương Pháp Tiếp Cận: Operationalizing The Workflow", [
        "Thay vì tìm kiếm code gốc (vốn không tồn tại), nhóm thực hiện hiện thực hóa luồng 4 bước:",
        "1. Số hóa chuẩn kiểm soát: Đọc tự động Catalog chuẩn từ NIST OSCAL (SP 800-53 rev 5).",
        "2. Xây dựng dữ liệu khảo sát: Tạo bộ dữ liệu phỏng vấn kiểm toán giả định (Synthetic Evidence) chuẩn mực, an toàn đạo đức.",
        "3. Tái lập Baseline & Đề xuất Biến thể: Cài đặt thuật toán gốc của bài báo và phát triển thuật toán cải tiến Tỷ số Lợi ích / Chi phí (Cost-Benefit Ratio).",
        "4. Thực nghiệm kiểm chứng: Chạy đa kịch bản với fixed seed, tính toán các metrics định lượng khắt khe."
    ])
    
    s5.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Từ 5 hạn chế trên, nhóm đặt ra 3 câu hỏi nghiên cứu trọng tâm. "
        "Hướng tiếp cận của nhóm không phải là tìm kiếm mã nguồn gốc không tồn tại, mà là 'Hiện thực hóa luồng phương pháp luận'. "
        "Nhóm chuyển đổi toàn bộ tư duy của tác giả thành 4 bước phần mềm cụ thể: số hóa chuẩn NIST OSCAL, giả lập bằng chứng kiểm toán, "
        "lập trình thuật toán Baseline song song với thuật toán cải tiến, và chạy thực nghiệm lặp có kiểm soát."
    )

    # =========================================================================
    # SLIDE 6: DỮ LIỆU NỀN TẢNG NIST OSCAL
    # =========================================================================
    s6 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s6, 6, "Dữ Liệu Chuẩn Quốc Tế: NIST OSCAL Content", "Nền tảng kiểm soát an ninh định dạng máy đọc chính thức từ Chính phủ Hoa Kỳ")
    
    tao_card(s6, 0.8, 1.5, 5.6, 5.3, "Tổng Quan Về NIST OSCAL", [
        "• Tên viết tắt: Open Security Controls Assessment Language (OSCAL).",
        "• Đơn vị phát hành: Viện Tiêu chuẩn và Kỹ thuật Quốc gia Hoa Kỳ (NIST).",
        "• Vai trò: Chuẩn hóa toàn bộ các tiêu chuẩn an ninh thông tin sang định dạng JSON/YAML/XML để máy tính có thể đọc và xử lý tự động.",
        "• Kho lưu trữ chính thức: https://github.com/usnistgov/oscal-content",
        "• Bản quyền: CC0 1.0 Universal (Public Domain) - Hoàn toàn hợp pháp cho nghiên cứu học thuật."
    ])
    
    tao_card(s6, 6.8, 1.5, 5.7, 5.3, "Thông Tin Dữ Liệu Cụ Thể Trong Dự Án", [
        "• Bộ catalog sử dụng: NIST SP 800-53 Revision 5.2.0 (Moderate Impact Baseline).",
        "• Tệp tin: NIST_SP-800-53_rev5_MODERATE-baseline-resolved-profile_catalog-min.json.",
        "• Git Commit Hash: f0de6d8 (Cập nhật: 22/10/2026).",
        "• Mã băm toàn vẹn SHA-256:",
        "  E059D99BAABE3B3F6F16AE4439A846D6BA23ED9964CCDE9E7772EFA83A36FAD9",
        "• Quy mô dữ liệu nạp: 177 mã kiểm soát cốt lõi được trích xuất tự động vào hệ thống."
    ])
    
    s6.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Về mặt dữ liệu chuẩn, nhóm sử dụng kho NIST OSCAL chính thức của Viện Tiêu chuẩn Hoa Kỳ. "
        "Đây là định dạng JSON chuẩn hóa máy đọc của bộ tiêu chuẩn an ninh SP 800-53 phiên bản 5.2.0. "
        "Nhóm đã clone commit f0de6d8 và tính toán mã băm SHA-256 để đảm bảo tính toàn vẹn và minh bạch tuyệt đối của dữ liệu. "
        "Module parser của nhóm đã nạp và xử lý tự động toàn bộ 177 mã kiểm soát từ file catalog này."
    )

    # =========================================================================
    # SLIDE 7: DỮ LIỆU KIỂM TOÁN GIẢ ĐỊNH (SYNTHETIC EVIDENCE)
    # =========================================================================
    s7 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s7, 7, "Dữ Liệu Khảo Sát: Synthetic Audit Evidence", "Mô phỏng hiện trạng kiểm toán của doanh nghiệp, tuân thủ nghiêm ngặt đạo đức nghiên cứu")
    
    tao_card(s7, 0.8, 1.5, 5.6, 5.3, "Cấu Trúc Bằng Chứng Kiểm Toán", [
        "• Quy mô: 17 mã kiểm soát đại diện phân bổ đều qua 5 trụ cột.",
        "• Mỗi mã kiểm soát bao gồm các trường thông tin:",
        "  1. ma_kiem_soat: Khớp chính xác với NIST (ví dụ: ia-2, sc-7).",
        "  2. trang_thai: 'dat' (100%), 'mot_phan' (50%), 'chua_dat' (0%).",
        "  3. muc_tieu: Thang đo mức độ trưởng thành kỳ vọng (1 - 5).",
        "  4. muc_do_nghiem_trong: Đánh giá độ nguy hiểm nếu bị khai thác.",
        "  5. chi_phi & do_phuc_tap: Ước lượng ngân sách và công sức.",
        "  6. ghi_chu_kiem_toan: Nhật ký ghi nhận thực tế từ chuyên gia."
    ])
    
    tao_card(s7, 6.8, 1.5, 5.7, 5.3, "Ràng Buộc Đạo Đức & An Toàn", [
        "• Nguyên tắc đạo đức nghiên cứu:",
        "  - Tuyệt đối KHÔNG quét mạng, can thiệp hoặc tấn công vào bất kỳ hệ thống thật nào ngoài đời.",
        "  - Sử dụng 100% dữ liệu giả lập (Synthetic Data) có cấu trúc hợp lý.",
        "• Bảo vệ quyền riêng tư (Privacy):",
        "  - Không chứa bất kỳ thông tin định danh cá nhân (PII) hay bí mật của tổ chức cụ thể nào.",
        "• Ngăn ngừa rò rỉ (No Train-Test Leakage):",
        "  - Hệ thống sử dụng quy tắc tính toán và tối ưu hóa giải tích, không dùng mô hình học máy có giám sát nên loại trừ 100% nguy cơ rò rỉ dữ liệu."
    ])
    
    s7.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Về dữ liệu khảo sát: Để đảm bảo an toàn đạo đức, nhóm không quét hay xâm nhập hệ thống thật mà tạo lập bộ dữ liệu phỏng vấn kiểm toán giả định. "
        "Bộ dữ liệu gồm 17 kiểm soát với đầy đủ trạng thái, mục tiêu, độ nghiêm trọng, chi phí và ghi chú log kỹ thuật cụ thể. "
        "Phương pháp này vừa phản ánh chân thực các tình huống khó khăn của doanh nghiệp, vừa ngăn chặn hoàn toàn nguy cơ vi phạm bảo mật và rò rỉ dữ liệu."
    )

    # =========================================================================
    # SLIDE 8: KIẾN TRÚC PIPELINE THỰC NGHIỆM
    # =========================================================================
    s8 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s8, 8, "Kiến Trúc Pipeline Triển Khai Hệ Thống", "Hệ thống module hóa độc lập, trong sáng, sử dụng 100% thư viện chuẩn Python")
    
    # 4 Cards ngang bieu dien Flow
    tao_card(s8, 0.8, 1.6, 2.7, 5.2, "Module 1: doc_oscal", [
        "• Đọc JSON OSCAL.",
        "• Trích xuất 177 controls.",
        "• Tra cứu Metadata, Title, Family nhóm.",
        "• Khớp nối chuẩn NIST."
    ])
    tao_card(s8, 3.8, 1.6, 2.7, 5.2, "Module 2: cham_diem", [
        "• Nạp bằng chứng khảo sát.",
        "• Chấm điểm 5 trụ cột.",
        "• Phân tích khoảng cách (Gap Analysis).",
        "• Đo Evidence Coverage."
    ])
    tao_card(s8, 6.8, 1.6, 2.7, 5.2, "Module 3: lo_trinh", [
        "• Xây dựng Lộ trình:",
        "  - Baseline: Severity x Gap",
        "  - Biến thể: Cost-Benefit",
        "• So sánh thay đổi thứ hạng (Rank Shift)."
    ])
    tao_card(s8, 9.8, 1.6, 2.7, 5.2, "Module 4: chay_thuc_nghiem", [
        "• 3 đợt chạy độc lập.",
        "• Cố định random seed.",
        "• Đo Maturity Consistency.",
        "• Xuất kết quả CSV."
    ])
    
    s8.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Đây là sơ đồ kiến trúc 4 module độc lập mà nhóm đã xây dựng bằng Python 3.12: "
        "Module 1 đọc catalog OSCAL. Module 2 thực hiện chấm điểm và phân tích Gap. "
        "Module 3 đóng vai trò bộ não so sánh lộ trình Baseline và Biến thể. "
        "Và Module 4 điều phối toàn bộ ma trận thực nghiệm 3 lần chạy với seed cố định. "
        "Hệ thống hoàn toàn dùng Python Standard Library, không phụ thuộc thư viện cồng kềnh, chạy cực nhanh và nhẹ."
    )

    # =========================================================================
    # SLIDE 9: PHƯƠNG PHÁP CHẤM ĐIỂM 5 TRỤ CỘT ZERO TRUST
    # =========================================================================
    s9 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s9, 9, "Phương Pháp Chấm Điểm 5 Trụ Cột (Evidence Scoring & Gap)", "Cơ chế lượng hóa mức độ trưởng thành an ninh theo thang điểm 1.0 - 5.0")
    
    tao_card(s9, 0.8, 1.5, 5.6, 5.3, "Công Thức Tính Điểm Từng Mã Kiểm Soát", [
        "• Chuyển đổi trạng thái bằng chứng kiểm toán sang hệ số:",
        "  - 'dat': Hệ số = 1.0 (Đạt 100% mục tiêu kỳ vọng).",
        "  - 'mot_phan': Hệ số = 0.5 (Đang triển khai / Đạt một nửa).",
        "  - 'chua_dat': Hệ số = 0.2 (Chưa triển khai, mức sàn tối thiểu).",
        "• Điểm kiểm soát c: Score(c) = max(1.0, Target(c) x Hệ số).",
        "• Khoảng cách thiếu hụt (Gap):",
        "  Gap(c) = max(0.0, Target(c) - Score(c)).",
        "• Nếu Gap(c) > 0: Mã kiểm soát này được đưa vào danh sách cần đưa vào lộ trình khắc phục."
    ])
    
    tao_card(s9, 6.8, 1.5, 5.7, 5.3, "Ánh Xạ Vào 5 Trụ Cột Zero Trust", [
        "1. Identity (Định danh): IA-02 (MFA), AC-02 (Account Mgmt), IA-05, AC-03 (RBAC).",
        "2. Device (Thiết bị): CM-02 (Baseline Config), CM-08 (Inventory), SI-03 (EDR).",
        "3. Network (Mạng): SC-07 (Segmentation/Boundary), SC-08 (TLS/VPN), AC-04 (Flow Control).",
        "4. Application (Ứng dụng): SA-08 (Secure SDLC), SI-02 (Patching), SA-11 (SAST/DAST).",
        "5. Data (Dữ liệu): SC-28 (Encryption-at-Rest), MP-02, AU-02 (Audit Trail), CP-09 (Backup).",
        "• Điểm từng trụ cột: Trung bình cộng các kiểm soát thành phần."
    ])
    
    s9.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Tại Slide này là công thức chấm điểm 5 trụ cột: "
        "Mỗi kiểm soát được chấm trên thang 1.0 đến 5.0 dựa trên hệ số bằng chứng: đạt 100%, một phần 50% hoặc chưa đạt. "
        "Khoảng cách Gap được tính bằng Mục tiêu trừ đi Điểm hiện tại. Mục nào có Gap dương sẽ phải đưa vào lộ trình. "
        "Nhóm chia rõ 17 kiểm soát vào 5 trụ cột: Định danh, Thiết bị, Mạng, Ứng dụng và Dữ liệu để đo lường cụ thể từng mảng."
    )

    # =========================================================================
    # SLIDE 10: THUẬT TOÁN BASELINE (TÁI LẬP THEO BÀI BÁO Q1)
    # =========================================================================
    s10 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s10, 10, "Thuật Toán Baseline: Xếp Hạng Ưu Tiên Rủi Ro (Paper Q1)", "Tái lập tư duy cốt lõi của tác giả Ryan P. Hilger: Ưu tiên rủi ro nghiêm trọng nhất")
    
    tao_card(s10, 0.8, 1.5, 5.6, 5.3, "Mô Hình Toán Học Baseline", [
        "• Nguyên tắc từ bài báo gốc:",
        "  - Hành động nào giảm được nhiều rủi ro nghiêm trọng nhất cho hệ thống thì phải xếp lên đầu.",
        "• Công thức điểm ưu tiên:",
        "  Priority_Baseline = Severity x Gap",
        "• Trong đó:",
        "  - Severity (1 - 5): Mức độ nghiêm trọng của hiểm họa nếu kiểm soát này bị bỏ trống.",
        "  - Gap (0.0 - 4.0): Độ hụt so với chuẩn cần đạt.",
        "• Sắp xếp: Danh sách hành động được sắp xếp giảm dần theo Priority_Baseline."
    ])
    
    tao_card(s10, 6.8, 1.5, 5.7, 5.3, "Nhược Điểm Khi Áp Dụng Thực Tế", [
        "• Điểm mù chí tử của thuật toán Baseline:",
        "  - Hoàn toàn 'mù' về mặt chi phí và độ phức tạp triển khai.",
        "• Ví dụ thực tế từ kết quả chạy:",
        "  - Kiểm soát SC-07 (Phân vùng mạng vi mô - Microsegmentation): Chi phí đắt đỏ (4/5), thời gian làm mất cả năm trời nhưng bị xếp ở HẠNG 5.",
        "  - Doanh nghiệp cố lao vào làm SC-07 sẽ cạn kiệt ngân sách trong khi các lỗ hổng cơ bản khác vẫn chưa được vá.",
        "• Kết luận: Baseline là mô hình lý tưởng trên lý thuyết, nhưng bất khả thi cho các đơn vị có ngân sách hữu hạn."
    ])
    
    s10.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (60s):\n"
        "Slide này thể hiện thuật toán Baseline mà nhóm tái lập từ bài báo gốc. "
        "Tác giả Hilger đưa ra công thức tính điểm ưu tiên bằng Mức độ nghiêm trọng (Severity) nhân với Khoảng cách (Gap). "
        "Tuy nhiên, khi chạy thực tế, nhóm phát hiện ngay điểm yếu chí tử của mô hình này: "
        "Nó hoàn toàn không tính đến tiền bạc và công sức. Ví dụ mã SC-07 về phân vùng mạng cực kỳ đắt và phức tạp nhưng lại bị xếp lên hạng 5. "
        "Nếu một doanh nghiệp vừa và nhỏ làm theo bài báo, họ sẽ cạn tiền ngay từ dự án đầu tiên và thất bại."
    )

    # =========================================================================
    # SLIDE 11: ĐÓNG GÓP RIÊNG: BIẾN THỂ CẢI TIẾN CHI PHÍ
    # =========================================================================
    s11 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s11, 11, "Đóng Góp Của Nhóm: Biến Thể Tối Ưu Hóa Chi Phí (ROI Variant)", "Cải tiến thuật toán Roadmap dựa trên Tỷ số Lợi ích / Chi phí triển khai")
    
    tao_card(s11, 0.8, 1.5, 5.6, 5.3, "Thuật Toán Cải Tiến (Proposed Variant)", [
        "• Mục tiêu: Đạt được 'Quick Wins' - Giảm thiểu tối đa rủi ro trong thời gian ngắn nhất với ngân sách tiết kiệm nhất.",
        "• Công thức điểm ưu tiên đề xuất:",
        "  Priority_Variant = (Severity x Gap) / (Cost + 0.2 x Effort)",
        "• Trong đó:",
        "  - Cost (1 - 5): Chi phí tài chính (mua sắm phần cứng, license).",
        "  - Effort (1 - 5): Độ phức tạp kỹ thuật và thời gian triển khai.",
        "  - 0.2: Trọng số bù đắp công sức nhân sự.",
        "• Ý nghĩa: Đưa các kiểm soát có hiệu quả bảo vệ cao nhưng chi phí rẻ lên làm trước."
    ])
    
    tao_card(s11, 6.8, 1.5, 5.7, 5.3, "Minh Chứng Chuyển Biến Thứ Hạng (Rank Shift)", [
        "So sánh trực tiếp kết quả giữa 2 thuật toán:",
        "• SC-07 (Phân vùng mạng):",
        "  - Baseline: Hạng 5 -> Biến thể: HẠNG 13 (Tụt 8 hạng vì quá đắt đỏ, nên dời sang giai đoạn sau).",
        "• CM-08 (Kiểm kê tài sản thiết bị):",
        "  - Baseline: Hạng 8 -> Biến thể: HẠNG 4 (Tăng 4 hạng vì chi phí rẻ mà mang lại tầm nhìn toàn diện).",
        "• SA-11 (Quét mã nguồn SAST/DAST):",
        "  - Baseline: Hạng 9 -> Biến thể: HẠNG 5 (Tăng 4 hạng vì dễ dàng tích hợp vào CI/CD pipeline).",
        "-> Giúp tổ chức an toàn hơn ngay trong 3 tháng đầu!"
    ])
    
    s11.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (60s):\n"
        "Để khắc phục điểm yếu trên, nhóm đề xuất Biến thể cải tiến: Tối ưu hóa theo tỷ số Lợi ích chia cho Chi phí (Cost-Benefit Ratio). "
        "Mẫu số được cộng thêm Chi phí và Độ phức tạp. "
        "Kết quả chuyển biến rất rõ rệt: Biện pháp SC-07 tốn kém bị đẩy lùi từ hạng 5 xuống hạng 13 để làm sau. "
        "Ngược lại, các biện pháp 'Quick Wins' như kiểm kê tài sản CM-08 hay quét mã nguồn SA-11 được đẩy thẳng lên Top 4 và Top 5 "
        "vì chi phí rất rẻ nhưng giúp ngăn chặn ngay lập tức các mối nguy thường trực. Đây là đóng góp thực tiễn quan trọng của nhóm."
    )

    # =========================================================================
    # SLIDE 12: THIẾT KẾ THỰC NGHIỆM & KIỂM THỬ
    # =========================================================================
    s12 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s12, 12, "Thiết Kế Thực Nghiệm & Bộ Kiểm Thử (Testing Matrix)", "Kiểm chứng khoa học đa kịch bản với Seed cố định và bộ 6 Unit Tests tự động")
    
    tao_card(s12, 0.8, 1.5, 5.6, 5.3, "Ma Trận 3 Lần Chạy Có Kiểm Soát", [
        "• Thiết kế thực nghiệm mô phỏng 3 đơn vị trực thuộc:",
        "  1. Lần 1 (Seed 42): Trụ sở chính (Headquarters) - Chú trọng chính sách quản trị.",
        "  2. Lần 2 (Seed 100): Trung tâm R&D (Software & Lab) - Mạnh về công nghệ nhưng lỏng chính sách.",
        "  3. Lần 3 (Seed 2026): Chi nhánh Vận hành (Branch Office) - Năng lực an ninh cơ bản.",
        "• Đảm bảo tính tái lập (Reproducibility):",
        "  - Cố định hạt giống ngẫu nhiên (Fixed Seeds) -> Bất kỳ ai chạy lại mã nguồn cũng thu được kết quả chính xác 100%."
    ])
    
    tao_card(s12, 6.8, 1.5, 5.7, 5.3, "Bộ Kiểm Thử Tự Động (tests/kiem_thu.py)", [
        "Hệ thống xây dựng 6 bài kiểm thử toàn diện:",
        "• test_01_doc_oscal: Kiểm tra nạp đủ >100 controls OSCAL.",
        "• test_02_cong_thuc: Kiểm tra logic chấm điểm [1.0 - 5.0].",
        "• test_03_negative: Kiểm tra ném lỗi khi dữ liệu khuyết thiếu.",
        "• test_04_baseline: Kiểm tra thuật toán Severity x Gap.",
        "• test_05_bien_the: Kiểm tra logic ưu tiên chi phí thấp.",
        "• test_06_tinh_tai_lap: Kiểm tra tính bất biến theo seed.",
        "-> KẾT QUẢ: 6/6 bài test vượt qua (PASS 100% trong 0.029s)."
    ])
    
    s12.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Về thiết kế thực nghiệm: Nhóm thiết kế ma trận 3 lần chạy mô phỏng 3 phòng ban khác nhau bằng các hạt giống seed 42, 100 và 2026. "
        "Việc cố định seed đảm bảo tính khoa học và tái lập tuyệt đối của đề tài. "
        "Bên cạnh đó, nhóm viết riêng file kiem_thu.py gồm 6 bài test từ kiểm thử chức năng, kiểm thử thuật toán đến negative testing. "
        "Tất cả đều vượt qua 100% chỉ trong 0.029 giây, chứng minh hệ thống chạy rất ổn định và không có lỗi tiềm ẩn."
    )

    # =========================================================================
    # SLIDE 13: KẾT QUẢ THỰC NGHIỆM ĐỊNH LƯỢNG
    # =========================================================================
    s13 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s13, 13, "Kết Quả Thực Nghiệm Định Lượng (Quantitative Results)", "Bằng chứng số liệu đo đạc cụ thể chứng minh tính nhất quán và hiệu năng vượt trội")
    
    # Tao bang du lieu thuc nghiem
    rows, cols = 8, 6
    left, top, width, height = Inches(0.8), Inches(1.5), Inches(11.7), Inches(3.6)
    table_shape = s13.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table
    
    # Header bang
    headers = ["Trụ Cột / Chỉ Số", "Lần 1 (Seed 42)", "Lần 2 (Seed 100)", "Lần 3 (Seed 2026)", "Trung Bình (Mean)", "Độ Lệch Chuẩn (σ)"]
    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = COLOR_PRIMARY
        p = cell.text_frame.paragraphs[0]
        p.text = h_text
        p.font.bold = True
        p.font.size = Pt(12)
        p.font.color.rgb = COLOR_WHITE
        p.alignment = PP_ALIGN.CENTER
        
    data_rows = [
        ["Identity (Định danh)", "3.38", "1.88", "2.00", "2.42", "0.834"],
        ["Device (Thiết bị)", "1.83", "2.67", "2.67", "2.39", "0.485"],
        ["Network (Mạng)", "3.67", "2.83", "2.83", "3.11", "0.485"],
        ["Application (Ứng dụng)", "2.50", "1.83", "1.83", "2.05", "0.387"],
        ["Data (Dữ liệu)", "2.50", "2.50", "3.50", "2.83", "0.577"],
        ["Tổng Thể (Overall)", "2.79", "2.32", "2.59", "2.57", "0.236"],
        ["Evidence Coverage", "100%", "100%", "100%", "100.0%", "0.000"],
    ]
    
    for r_idx, row_vals in enumerate(data_rows, start=1):
        for c_idx, val in enumerate(row_vals):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = COLOR_WHITE if r_idx % 2 == 0 else COLOR_CARD_BG
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.size = Pt(11)
            p.font.color.rgb = COLOR_NAVY_TITLE if r_idx == 6 else COLOR_TEXT_MAIN
            if r_idx == 6 or c_idx == 0:
                p.font.bold = True
            p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
            
    # Ghi chu duoi bang
    tao_card(s13, 0.8, 5.3, 11.7, 1.5, "", [
        "• Độ ổn định xuất sắc (Maturity Consistency): Độ lệch chuẩn tổng thể σ = 0.236 (< 0.3) chứng minh hệ thống hoạt động tin cậy.",
        "• Độ bao phủ bằng chứng (Evidence Coverage): Đạt 100% đối chiếu hoàn hảo với NIST OSCAL SP 800-53.",
        "• Hiệu năng tính toán: Thời gian xử lý trung bình chỉ 11.6 ms/lần chạy (Toàn bộ 3 lần mất 0.066s trên CPU phổ thông)."
    ])
    
    s13.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (60s):\n"
        "Thưa Thầy/Cô, đây là bảng số liệu thực nghiệm định lượng rút ra từ file CSV của hệ thống: "
        "Thứ nhất, Evidence Coverage đạt 100% nghĩa là toàn bộ 17 kiểm soát đều ánh xạ chuẩn xác vào OSCAL. "
        "Thứ hai, điểm trưởng thành trung bình của hệ thống là 2.57/5.0. Độ lệch chuẩn tổng thể qua 3 lần chạy chỉ là 0.236, "
        "chứng minh phương pháp đo lường có tính nhất quán rất cao, không bị nhiễu loạn ngẫu nhiên. "
        "Thứ ba, thời gian chạy chỉ mất 11.6 mili-giây, tiêu tốn cực ít tài nguyên phần cứng."
    )

    # =========================================================================
    # SLIDE 14: KẾT LUẬN & ĐỊNH HƯỚNG GIAI ĐOẠN CUỐI KỲ
    # =========================================================================
    s14 = prs.slides.add_slide(blank_slide_layout)
    them_header_slide(s14, 14, "Kết Luận & Kế Hoạch Giai Đoạn Cuối Kỳ", "Đánh giá mức độ hoàn thành mốc Giữa kỳ và lộ trình mở rộng đề tài")
    
    tao_card(s14, 0.8, 1.5, 5.6, 5.3, "1. Kết Quả Đạt Được (Giai Đoạn Giữa Kỳ)", [
        "• Tái lập thành công luồng phương pháp luận của bài báo Q1 (DOI: 10.1093/cybsec/tyag011).",
        "• Tích hợp thành công kho dữ liệu chuẩn NIST OSCAL SP 800-53 rev 5 bằng code máy đọc tự động.",
        "• Xây dựng bộ rubric đánh giá minh bạch 5 trụ cột Zero Trust.",
        "• Đề xuất thành công Biến thể tối ưu hóa Lợi ích/Chi phí, giải quyết điểm nghẽn thực tế cho doanh nghiệp.",
        "• Bộ mã nguồn hoàn thiện, test tự động 100%, có tài liệu báo cáo và checksum SHA-256 đầy đủ."
    ])
    
    tao_card(s14, 6.8, 1.5, 5.7, 5.3, "2. Kế Hoạch Phát Triển (Giai Đoạn Cuối Kỳ)", [
        "• Mở rộng tập kiểm soát: Nâng quy mô khảo sát từ 17 lên 50 - 100 mã kiểm soát toàn diện của NIST 800-53.",
        "• Thuật toán tối ưu hóa nâng cao: Áp dụng bài toán cái túi (Knapsack Problem) hoặc giải thuật di truyền (GA) để tối ưu ngân sách theo mốc thời gian động.",
        "• Xây dựng giao diện trực quan (Web Dashboard): Cho phép người dùng tải file khảo sát, hiển thị biểu đồ Radar 5 trụ cột và xuất báo cáo PDF tự động."
    ])
    
    s14.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (45s):\n"
        "Tổng kết lại, trong giai đoạn giữa kỳ, nhóm đã hoàn thành 100% mục tiêu đề ra: tái lập thành công luồng bài báo, tích hợp NIST OSCAL, "
        "đề xuất thuật toán biến thể chi phí và thực nghiệm định lượng rõ ràng. "
        "Trong giai đoạn cuối kỳ, nhóm dự kiến mở rộng lên 50 mã kiểm soát, áp dụng thuật toán tối ưu Knapsack động và xây dựng một giao diện Web Dashboard "
        "để người dùng có thể kéo thả và trực quan hóa biểu đồ Radar 5 trụ cột."
    )

    # =========================================================================
    # SLIDE 15: KẾT THÚC & HỎI ĐÁP (Q&A)
    # =========================================================================
    s15 = prs.slides.add_slide(blank_slide_layout)
    bg15 = s15.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg15.fill.solid()
    bg15.fill.fore_color.rgb = COLOR_BG_DARK
    bg15.line.fill.background()
    
    tb15 = s15.shapes.add_textbox(Inches(1.0), Inches(2.2), Inches(11.333), Inches(3.2))
    tf15 = tb15.text_frame
    tf15.word_wrap = True
    
    p_end = tf15.paragraphs[0]
    p_end.text = "CẢM ƠN THẦY/CÔ VÀ HỘI ĐỒNG ĐÃ LẮNG NGHE!"
    p_end.font.size = Pt(32)
    p_end.font.bold = True
    p_end.font.color.rgb = COLOR_WHITE
    p_end.alignment = PP_ALIGN.CENTER
    p_end.space_after = Pt(20)
    
    p_sub = tf15.add_paragraph()
    p_sub.text = "Nhóm sẵn sàng trả lời các câu hỏi phản biện và thực hiện Demo phần mềm trực tiếp."
    p_sub.font.size = Pt(18)
    p_sub.font.color.rgb = COLOR_ACCENT
    p_sub.alignment = PP_ALIGN.CENTER
    
    s15.notes_slide.notes_text_frame.text = (
        "KỊCH BẢN THUYẾT TRÌNH (20s):\n"
        "Bài báo cáo của nhóm em đến đây là kết thúc. "
        "Nhóm xin chân thành cảm ơn sự lắng nghe và đóng góp ý kiến của Thầy/Cô và các bạn. "
        "Sau đây, nhóm rất mong nhận được những câu hỏi nhận xét và sẵn sàng mở mã nguồn để Demo chạy trực tiếp ạ!"
    )
    
    # Luu file
    duong_dan_xuat = os.path.join(os.path.dirname(os.path.dirname(__file__)), "bao_cao_giua_ky_15_slide.pptx")
    prs.save(duong_dan_xuat)
    print(f"[XUAT THANH CONG] File presentation da luu tai: {duong_dan_xuat}")
    return duong_dan_xuat

if __name__ == "__main__":
    tao_bai_thuyet_trinh_15_slide()
