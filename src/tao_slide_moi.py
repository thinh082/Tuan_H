import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def tao_slide_do_an_chuan_12_slide():
    prs = Presentation()
    # Chuan man hinh rong 16:9
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Bang mau thiet ke chuyen nghiep
    COLOR_BG_WHITE = RGBColor(255, 255, 255)
    COLOR_BG_DARK = RGBColor(15, 23, 42)        # #0F172A
    COLOR_NAVY_TITLE = RGBColor(15, 23, 42)    # #0F172A
    COLOR_PRIMARY = RGBColor(14, 116, 144)     # #0E7490 (Teal Cyan)
    COLOR_ACCENT = RGBColor(2, 132, 199)       # #0284C7 (Blue Accent)
    COLOR_TEXT_MAIN = RGBColor(51, 65, 85)     # #334155 (Slate Dark)
    COLOR_TEXT_MUTED = RGBColor(100, 116, 139) # #64748B
    COLOR_WHITE = RGBColor(255, 255, 255)
    COLOR_CARD_BG = RGBColor(248, 250, 252)    # #F8FAFC
    COLOR_CARD_BORDER = RGBColor(226, 232, 240)# #E2E8F0
    COLOR_FORMULA_BG = RGBColor(238, 242, 255) # Light Indigo
    COLOR_FORMULA_BORDER = RGBColor(199, 210, 254)
    COLOR_ALERT_BG = RGBColor(254, 242, 242)   # Light Red
    COLOR_ALERT_BORDER = RGBColor(254, 202, 202)
    COLOR_ALERT_TEXT = RGBColor(185, 28, 28)
    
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
            p0.space_after = Pt(6)
            
        for idx, line in enumerate(noi_dung):
            p = tf.add_paragraph() if (tieu_de or idx > 0) else tf.paragraphs[0]
            p.text = line
            p.font.size = Pt(font_size)
            p.font.color.rgb = COLOR_TEXT_MAIN
            p.space_after = Pt(4)

    # =========================================================================
    # SLIDE 1: TRANG BÌA (NỀN TRẮNG HOÀN TOÀN)
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = COLOR_BG_WHITE
    bg1.line.fill.background()
    
    bar_top = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.18))
    bar_top.fill.solid()
    bar_top.fill.fore_color.rgb = COLOR_PRIMARY
    bar_top.line.fill.background()
    
    bar_left = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.4), Inches(0.15), Inches(4.8))
    bar_left.fill.solid()
    bar_left.fill.fore_color.rgb = COLOR_ACCENT
    bar_left.line.fill.background()

    tb_title = s1.shapes.add_textbox(Inches(1.2), Inches(1.3), Inches(11.3), Inches(2.8))
    tf_t = tb_title.text_frame
    tf_t.word_wrap = True
    
    p_tag = tf_t.paragraphs[0]
    p_tag.text = "BÁO CÁO TIỂU LUẬN / ĐỒ ÁN GIỮA KỲ"
    p_tag.font.size = Pt(14)
    p_tag.font.bold = True
    p_tag.font.color.rgb = COLOR_PRIMARY
    p_tag.space_after = Pt(12)
    
    p_main = tf_t.add_paragraph()
    p_main.text = "Zero Trust maturity assessment cho doanh nghiệp nhỏ giả lập"
    p_main.font.size = Pt(30)
    p_main.font.bold = True
    p_main.font.color.rgb = COLOR_NAVY_TITLE
    p_main.space_after = Pt(12)
    
    p_sub = tf_t.add_paragraph()
    p_sub.text = "Tái lập phương pháp luận bài báo Q1 (DOI: 10.1093/cybsec/tyag011) & Ứng dụng thực nghiệm"
    p_sub.font.size = Pt(15)
    p_sub.font.color.rgb = COLOR_TEXT_MUTED
    
    info_box = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.2), Inches(4.3), Inches(11.0), Inches(1.9))
    info_box.fill.solid()
    info_box.fill.fore_color.rgb = COLOR_CARD_BG
    info_box.line.color.rgb = COLOR_CARD_BORDER
    info_box.line.width = Pt(1)
    
    tb_info = s1.shapes.add_textbox(Inches(1.5), Inches(4.45), Inches(10.4), Inches(1.6))
    tf_i = tb_info.text_frame
    tf_i.word_wrap = True
    
    p_sv = tf_i.paragraphs[0]
    p_sv.text = "Sinh viên thực hiện: Nguyễn Hoàng Tuấn"
    p_sv.font.size = Pt(15)
    p_sv.font.bold = True
    p_sv.font.color.rgb = COLOR_NAVY_TITLE
    p_sv.space_after = Pt(4)
    
    p_mssv = tf_i.add_paragraph()
    p_mssv.text = "Mã số sinh viên: 1150070049"
    p_mssv.font.size = Pt(14)
    p_mssv.font.color.rgb = COLOR_TEXT_MAIN
    p_mssv.space_after = Pt(6)
    
    p_gvhd = tf_i.add_paragraph()
    p_gvhd.text = "Giảng viên hướng dẫn: ThS Phạm Trọng Huynh"
    p_gvhd.font.size = Pt(14)
    p_gvhd.font.bold = True
    p_gvhd.font.color.rgb = COLOR_PRIMARY
    
    s1.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (30s):\n"
        "Kính chào Thầy và các bạn! Em tên là Nguyễn Hoàng Tuấn, MSSV 1150070049. "
        "Hôm nay em xin đại diện nhóm trình bày báo cáo giữa kỳ đề tài: 'Zero Trust maturity assessment cho doanh nghiệp nhỏ giả lập', "
        "dưới sự hướng dẫn của Thầy ThS Phạm Trọng Huynh. "
        "Bài báo cáo của nhóm gồm hai phần: Phần đầu phân tích và tái lập phương pháp luận bài báo khoa học Q1, "
        "và phần thứ hai là triển khai mô hình thực nghiệm đánh giá Zero Trust cho doanh nghiệp nhỏ giả lập."
    )

    # =========================================================================
    # SLIDE 2: BỐI CẢNH NGHIÊN CỨU (1. THỰC TRẠNG & 2. BÀI TOÁN BÀI BÁO)
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    them_header(s2, 2, "Bối Cảnh Nghiên Cứu: Từ Bảo Mật Truyền Thống Sang Cyber Resilience", "Sự chuyển dịch tất yếu trong chiến lược phòng thủ an ninh thông tin", tag="LÝ THUYẾT")
    
    tao_hop(s2, 0.8, 1.5, 5.6, 5.4, "1. Thực trạng an ninh mạng", [
        "• Tư duy phòng thủ biên giới cũ:",
        "  - Tập trung tuyệt đối vào việc chặn kẻ tấn công ở cổng ranh giới bằng tường lửa và phần mềm diệt virus.",
        "• Tuân thủ mang tính đối phó:",
        "  - Doanh nghiệp chỉ tích bảng kiểm tra để đối phó kiểm toán thay vì rèn luyện khả năng thực chiến.",
        "• Thực tế từ các cuộc tấn công hiện đại:",
        "  - Kẻ tấn công luôn tìm được cách xâm nhập thông qua chuỗi cung ứng phần mềm hoặc lừa đảo con người.",
        "• Hậu quả nghiêm trọng:",
        "  - Khi bị chọc thủng lớp vỏ bảo vệ bên ngoài, toàn bộ hệ thống sụp đổ vì thiếu cơ chế tự bảo vệ bên trong."
    ])
    
    tao_hop(s2, 6.8, 1.5, 5.7, 5.4, "2. Bài toán mà bài báo đặt ra", [
        "• Bản chất của Cyber Resilience:",
        "  - Là năng lực dự đoán, hấp thụ chấn thương, duy trì dịch vụ cốt lõi và nhanh chóng thích ứng khi sự cố xảy ra.",
        "• Thay đổi câu hỏi cốt lõi:",
        "  - Thay vì hỏi 'Làm sao để không bao giờ bị đột nhập?' (điều bất khả thi).",
        "  - Phải hỏi: 'Khi kẻ tấn công đã lọt vào bên trong, hệ thống chịu đựng thế nào và tự khôi phục ra sao?'.",
        "• Mục tiêu của nghiên cứu:",
        "  - Xây dựng phương pháp lượng hóa khả năng chống chịu và lập lộ trình nâng cấp an toàn cho tổ chức."
    ])
    
    s2.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (45s):\n"
        "Về bối cảnh nghiên cứu: Mục 1 là Thực trạng an ninh mạng cũ chỉ tập trung xây tường ngăn chặn ở cửa, "
        "nhưng thực tế kẻ tấn công luôn tìm được cách xâm nhập. Khi lớp vỏ bị thủng, hệ thống sẽ sụp đổ hoàn toàn. "
        "Từ đó, Mục 2 là Bài toán mà bài báo đặt ra: Cần chuyển dịch sang tư duy Cyber Resilience, tập trung vào khả năng "
        "chịu đòn, duy trì dịch vụ cốt lõi và khôi phục thích ứng ngay cả khi kẻ địch đã vào bên trong."
    )

    # =========================================================================
    # SLIDE 3: CÁC GIẢ ĐỊNH KHOA HỌC CỦA TÁC GIẢ
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    them_header(s3, 3, "Các Giả Định Khoa Học Nền Tảng Của Bài Báo", "Ba nguyên lý tiên đề chi phối toàn bộ phương pháp luận đánh giá", tag="LÝ THUYẾT")
    
    tao_hop(s3, 0.8, 1.5, 3.7, 5.4, "Giả Định 1: Sự Cố Là Tất Yếu", [
        "• Chấp nhận sự cố xảy ra:",
        "  - Mọi hệ thống thông tin phức tạp đều tồn tại lỗ hổng chưa biết hoặc sai sót từ con người.",
        "• Ý nghĩa:",
        "  - Việc bị xâm nhập là một điều kiện hiển nhiên phải đưa vào mô hình thiết kế ngay từ đầu."
    ])
    
    tao_hop(s3, 4.8, 1.5, 3.7, 5.4, "Giả Định 2: Vòng Đời Bốn Pha", [
        "• Đo lường theo thời gian:",
        "  - Khả năng chống chịu không phải trạng thái tĩnh, mà phải đo lường xuyên suốt 4 pha:",
        "  1. Kế hoạch trước thảm họa.",
        "  2. Chịu đòn khi bị tấn công.",
        "  3. Khôi phục sau sự cố.",
        "  4. Thích ứng để không tái phạm."
    ])
    
    tao_hop(s3, 8.8, 1.5, 3.7, 5.4, "Giả Định 3: Rủi Ro Dây Chuyền", [
        "• Rủi ro từ chuỗi cung ứng:",
        "  - Tổ chức luôn kết nối với các đối tác và dịch vụ bên thứ ba.",
        "• Sự cố từ đối tác bên ngoài hoàn toàn có thể lây lan và kéo sập cả hệ thống nội bộ."
    ])
    
    s3.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (40s):\n"
        "Phương pháp của bài báo dựa trên 3 giả định khoa học: "
        "Thứ nhất, chấp nhận sự cố là điều tất yếu sẽ xảy ra. "
        "Thứ hai, đo lường năng lực qua 4 pha: Lập kế hoạch, Chịu đòn, Khôi phục và Thích ứng. "
        "Thứ ba, rủi ro phụ thuộc dây chuyền từ đối tác bên ngoài cũng nguy hiểm như lỗ hổng nội bộ."
    )

    # =========================================================================
    # SLIDE 4: MÔ HÌNH KHỐI LẬP PHƯƠNG CYBER RESILIENCE CUBE
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    them_header(s4, 4, "Mô Hình Đánh Giá: Khung Lập Phương Cyber Resilience Cube", "Mô hình khối lập phương 3 chiều chuẩn hóa toàn bộ năng lực bảo mật", tag="LÝ THUYẾT")
    
    tao_hop(s4, 0.8, 1.5, 3.7, 5.4, "Trục 1: Thời Gian", [
        "• Lập kế hoạch:",
        "  - Đánh giá rủi ro, sao lưu dự phòng, huấn luyện đội ngũ.",
        "• Chịu đòn chấn thương:",
        "  - Cô lập vùng lây nhiễm, duy trì dịch vụ cốt lõi khi bị tấn công.",
        "• Khôi phục:",
        "  - Phục hồi dữ liệu, sửa chữa hệ thống bị phá hủy.",
        "• Thích ứng tự tiến hóa:",
        "  - Rút kinh nghiệm từ sự cố để nâng cấp khả năng tự vệ."
    ])
    
    tao_hop(s4, 4.8, 1.5, 3.7, 5.4, "Trục 2: Quy Mô", [
        "• Cấp Linh kiện:",
        "  - Từng máy trạm, máy chủ, thiết bị mạng riêng lẻ.",
        "• Cấp Phân hệ:",
        "  - Cơ sở dữ liệu, mạng nội bộ phòng ban.",
        "• Cấp Toàn hệ thống:",
        "  - Toàn bộ hạ tầng công nghệ thông tin.",
        "• Cấp Hệ sinh thái:",
        "  - Toàn bộ chuỗi cung ứng và đối tác dịch vụ bên ngoài."
    ])
    
    tao_hop(s4, 8.8, 1.5, 3.7, 5.4, "Trục 3: Lĩnh Vực", [
        "• Kỹ thuật:",
        "  - Công nghệ, phần cứng, phần mềm, mã hóa.",
        "• Quy trình tổ chức:",
        "  - Chính sách vận hành, phân quyền nội bộ.",
        "• Con người:",
        "  - Nhận thức an toàn, kỹ năng ứng phó sự cố.",
        "• Thể chế:",
        "  - Quy định tuân thủ pháp luật nhà nước."
    ])
    
    s4.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (45s):\n"
        "Ở mô hình cốt lõi của bài báo, tác giả thiết lập khối lập phương 3 chiều: "
        "Chiều thời gian gồm 4 pha; Chiều quy mô từ linh kiện đến toàn chuỗi cung ứng; "
        "và Chiều lĩnh vực gồm kỹ thuật, quy trình, con người và thể chế."
    )

    # =========================================================================
    # SLIDE 5: CÔNG THỨC GAP VÀ LỘ TRÌNH BASELINE (KÈM VÍ DỤ SỐ HỌC)
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    them_header(s5, 5, "Công Thức Khoảng Cách Gap Và Xếp Hạng Ưu Tiên Baseline", "Mô hình toán học định lượng khoảng cách và thứ tự khắc phục từ bài báo", tag="LÝ THUYẾT")
    
    tao_hop(s5, 0.8, 1.5, 5.7, 2.5, "Công thức tính khoảng cách Gap", [
        "• Xác định độ hụt năng lực của từng biện pháp:",
        "        Gap = max( 0 , Mục tiêu - Điểm hiện tại )",
        "• Mục tiêu và Điểm hiện tại nằm trên thang 1.0 đến 5.0.",
        "• Ý nghĩa: Gap càng lớn thể hiện lỗ hổng càng nghiêm trọng (các điểm mù cần khắc phục)."
    ], bg=COLOR_FORMULA_BG, border=COLOR_FORMULA_BORDER, title_color=COLOR_ACCENT, font_size=11.5)
    
    tao_hop(s5, 6.8, 1.5, 5.7, 2.5, "Công thức xếp hạng ưu tiên Baseline", [
        "• Xếp thứ tự theo mức độ nghiêm trọng rủi ro:",
        "        Điểm ưu tiên = Mức độ nghiêm trọng × Gap",
        "• Mức độ nghiêm trọng được chấm từ 1 đến 5.",
        "• Quy tắc: Biện pháp có điểm ưu tiên cao nhất sẽ được xếp lên đầu lộ trình để làm trước."
    ], bg=COLOR_FORMULA_BG, border=COLOR_FORMULA_BORDER, title_color=COLOR_ACCENT, font_size=11.5)
    
    tao_hop(s5, 0.8, 4.2, 11.7, 2.8, "Ví dụ số học minh họa cách xếp hạng", [
        "• Xác thực hai bước cho Admin: Hiện tại 1.0, Mục tiêu 5.0 -> Gap = 4.0; Mức nghiêm trọng 5 -> Điểm ưu tiên = 20.0 -> HẠNG 1 (Làm ngay).",
        "• Phân vùng mạng: Hiện tại 2.0, Mục tiêu 5.0 -> Gap = 3.0; Mức nghiêm trọng 5 -> Điểm ưu tiên = 15.0 -> HẠNG 2.",
        "• Kiểm kê tài sản thiết bị: Hiện tại 1.0, Mục tiêu 4.0 -> Gap = 3.0; Mức nghiêm trọng 4 -> Điểm ưu tiên = 12.0 -> HẠNG 3.",
        "• Chính sách mật khẩu người dùng: Hiện tại 4.0, Mục tiêu 5.0 -> Gap = 1.0; Mức nghiêm trọng 3 -> Điểm ưu tiên = 3.0 -> HẠNG 4 (Làm sau).",
        "-> Nhận xét: Công thức phân tách rất rõ ràng việc nào cấp bách phải làm trước, việc nào làm sau."
    ])
    
    s5.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Slide này thể hiện hai công thức cốt lõi của bài báo: "
        "Công thức Gap bằng Mục tiêu trừ Hiện tại. Và Công thức điểm ưu tiên bằng Mức độ nghiêm trọng nhân với Gap. "
        "Nhìn vào ví dụ số học: Xác thực hai bước cho Admin có điểm ưu tiên cao nhất là 20.0, xếp Hạng 1 làm ngay. "
        "Chính sách mật khẩu đã gần đạt chuẩn nên xếp hạng 4 làm sau."
    )

    # =========================================================================
    # SLIDE 6: 5 HẠN CHẾ CỐT TỬ CỦA BÀI BÁO GỐC
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    them_header(s6, 6, "Năm Hạn Chế Cốt Tử Của Bài Báo Gốc", "Những điểm nghẽn phương pháp luận làm cơ sở cho việc triển khai đồ án", tag="LÝ THUYẾT")
    
    tao_hop(s6, 0.8, 1.5, 5.7, 2.5, "1. Hoàn toàn không có dữ liệu số", [
        "• Dữ liệu bài báo chỉ là khoảng 30 tệp tài liệu chính sách.",
        "• Không có file số liệu để kiểm chứng bằng phần mềm.",
        "• Mang tính phân tích văn bản định tính của tác giả."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11.5)
    
    tao_hop(s6, 6.8, 1.5, 5.7, 2.5, "2. Bỏ qua ràng buộc chi phí ngân sách", [
        "• ĐÂY LÀ NHƯỢC ĐIỂM LỚN NHẤT:",
        "• Công thức của bài báo chỉ nhìn rủi ro mà không tính tiền bạc.",
        "• Đẩy các dự án tốn kém triệu USD lên đầu làm doanh nghiệp nhỏ dễ bị cạn kiệt ngân sách trước khi an toàn."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11.5)
    
    tao_hop(s6, 0.8, 4.2, 3.7, 2.8, "3. Thiếu mã nguồn tự động", [
        "• Không có dòng mã nguồn phần mềm nào kèm theo.",
        "• Mọi quy trình chỉ mô tả trên giấy.",
        "• Người dùng phải tự lập trình nếu muốn dùng thực tế."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11)
    
    tao_hop(s6, 4.8, 4.2, 3.7, 2.8, "4. Chưa chuẩn hóa máy đọc", [
        "• Khung đánh giá chưa gắn kết với các chuẩn dữ liệu mở quốc tế như chuẩn mở NIST OSCAL.",
        "• Khó đưa vào hệ thống giám sát tự động của doanh nghiệp."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11)
    
    tao_hop(s6, 8.8, 4.2, 3.7, 2.8, "5. Thiếu kiểm chứng thống kê", [
        "• Đánh giá chỉ thực hiện 1 lần duy nhất.",
        "• Thiếu thực nghiệm lặp lại qua nhiều đợt khảo sát.",
        "• Chưa đo lường độ ổn định và độ lệch chuẩn của thang đo."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11)
    
    s6.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Từ bài báo gốc, nhóm chỉ ra đúng 5 hạn chế cốt tử: "
        "Một là không có dữ liệu số mở. Hai là bỏ qua chi phí ngân sách. Ba là thiếu mã nguồn tự động. "
        "Bốn là chưa chuẩn hóa máy đọc. Và năm là thiếu kiểm chứng thực nghiệm thống kê. "
        "Năm hạn chế này chính là cơ sở thúc đẩy nhóm xây dựng giải pháp đồ án thực tế."
    )

    # =========================================================================
    # SLIDE 7: MÔ HÌNH ĐỒ ÁN & NGUỒN DỮ LIỆU THỰC NGHIỆM (GỘP CẶP 1: SLIDE 7 & 8 CŨ)
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    them_header(s7, 7, "Mô Hình Đồ Án & Nguồn Dữ Liệu Thực Nghiệm", "Đánh giá Zero Trust cho doanh nghiệp nhỏ giả lập dựa trên chuẩn dữ liệu NIST OSCAL", tag="ĐỒ ÁN")
    
    tao_hop(s7, 0.8, 1.5, 5.6, 5.4, "1. Doanh Nghiệp Nhỏ Giả Lập", [
        "• Đặc thù của doanh nghiệp nhỏ:",
        "  - Ngân sách bảo mật rất eo hẹp, nhân sự kỹ thuật mỏng.",
        "  - Không thể triển khai ngay các giải pháp đắt đỏ triệu USD.",
        "  - Cần biết chính xác: Bỏ ít tiền nhất thì sửa cái gì trước để giảm rủi ro nhiều nhất?",
        "• Môi trường đánh giá giả lập:",
        "  - Doanh nghiệp trực tuyến gồm máy chủ ứng dụng, máy chủ cơ sở dữ liệu và hệ thống máy trạm nhân viên.",
        "• Cam kết an toàn đạo đức nghiên cứu:",
        "  - 100% dữ liệu phòng thí nghiệm, không quét mạng hay can thiệp vào bất kỳ hệ thống thật nào ngoài đời.",
        "  - Không lưu trữ dữ liệu cá nhân hay thông tin nhạy cảm."
    ])
    
    tao_hop(s7, 6.8, 1.5, 5.7, 5.4, "2. Nguồn Dữ Liệu Thực Nghiệm", [
        "• Dữ liệu chuẩn quốc tế NIST OSCAL:",
        "  - Định dạng chuẩn hóa JSON của Viện Tiêu chuẩn Hoa Kỳ.",
        "  - Bộ tiêu chuẩn: NIST SP 800-53 phiên bản 5.2.0.",
        "  - Kho chính thức: https://github.com/usnistgov/oscal-content.",
        "  - Mã băm toàn vẹn SHA-256:",
        "    E059D99BAABE3B3F6F16AE4439A846D6BA23ED9964CCDE9E7772EFA83A36FAD9.",
        "  - Hệ thống nạp tự động 177 mã kiểm soát chuẩn.",
        "• Dữ liệu khảo sát kiểm toán giả lập:",
        "  - 17 mã kiểm soát trọng yếu được khảo sát chi tiết.",
        "  - Phân loại rõ: Đạt, Một phần, Chưa đạt kèm chi phí và công sức triển khai cụ thể."
    ])
    
    s7.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Bước sang phần đồ án: Nhóm chọn đối tượng là Doanh nghiệp nhỏ giả lập. "
        "Doanh nghiệp nhỏ có đặc thù là tiền ít và người mỏng, họ rất cần biết bỏ ít tiền thì làm cái gì trước. "
        "Về dữ liệu: Nhóm tích hợp chuẩn quốc tế NIST OSCAL dạng JSON của Viện Tiêu chuẩn Mỹ với mã băm toàn vẹn SHA-256. "
        "Đồng thời xây dựng bộ khảo sát kiểm toán giả định gồm 17 mã kiểm soát then chốt, đảm bảo an toàn đạo đức tuyệt đối."
    )

    # =========================================================================
    # SLIDE 8: NĂM TRỤ CỘT ZERO TRUST ĐƯỢC ĐÁNH GIÁ
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    them_header(s8, 8, "Đánh Giá Năm Trụ Cột Zero Trust Cho Doanh Nghiệp Nhỏ", "Khung rubric đo lường mức độ trưởng thành an ninh toàn diện cho doanh nghiệp", tag="ĐỒ ÁN")
    
    tao_hop(s8, 0.8, 1.5, 5.7, 2.5, "1. Định danh người dùng", [
        "• Kiểm soát: Xác thực đa yếu tố, Quản lý tài khoản, Phân quyền vai trò.",
        "• Hiện trạng doanh nghiệp nhỏ: Đã bật xác thực hai bước cho Admin, nhưng nhân viên vẫn dùng mật khẩu đơn lẻ trên phần mềm kế toán cũ."
    ], font_size=11.5)
    
    tao_hop(s8, 6.8, 1.5, 5.7, 2.5, "2. Thiết bị đầu cuối", [
        "• Kiểm soát: Cấu hình chuẩn, Kiểm kê thiết bị, Phòng chống mã độc.",
        "• Hiện trạng doanh nghiệp nhỏ: Máy chủ có cài đặt bảo vệ, nhưng danh sách thiết bị máy tính vẫn quản lý thủ công bằng file bảng tính."
    ], font_size=11.5)
    
    tao_hop(s8, 0.8, 4.2, 3.7, 2.8, "3. Hạ tầng mạng", [
        "• Kiểm soát: Tường lửa phân vùng, Mã hóa đường truyền, Kiểm soát luồng kết nối.",
        "• Chưa có cơ chế ngăn chặn hacker di chuyển ngang giữa các máy chủ."
    ], font_size=11)
    
    tao_hop(s8, 4.8, 4.2, 3.7, 2.8, "4. Ứng dụng & Dịch vụ", [
        "• Kiểm soát: Quy trình phát triển phần mềm an toàn, Quét mã nguồn tự động.",
        "• Chưa tích hợp công cụ quét lỗ hổng tự động vào kho mã nguồn."
    ], font_size=11)
    
    tao_hop(s8, 8.8, 4.2, 3.7, 2.8, "5. Dữ liệu cốt lõi", [
        "• Kiểm soát: Mã hóa dữ liệu lưu trữ, Sao lưu dự phòng, Ghi nhật ký truy cập.",
        "• Đã có sao lưu dữ liệu nhưng chưa diễn tập khôi phục định kỳ."
    ], font_size=11)
    
    s8.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (45s):\n"
        "Đồ án phân chia việc đánh giá thành 5 trụ cột Zero Trust kinh điển: "
        "Định danh, Thiết bị, Mạng, Ứng dụng và Dữ liệu. "
        "Mỗi trụ cột đều phản ánh các tình huống thực tế thường gặp ở doanh nghiệp nhỏ, "
        "như nhân viên dùng mật khẩu yếu hay sao lưu dữ liệu mà chưa từng diễn tập khôi phục."
    )

    # =========================================================================
    # SLIDE 9: ĐÓNG GÓP CẢI TIẾN: THUẬT TOÁN TỐI ƯU HÓA CHI PHÍ
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    them_header(s9, 9, "Đóng Góp Của Đồ Án: Thuật Toán Lộ Trình Tối Ưu Chi Phí", "Giải pháp giúp doanh nghiệp nhỏ đạt hiệu quả bảo vệ cao nhất với ngân sách tiết kiệm nhất", tag="ĐỒ ÁN")
    
    tao_hop(s9, 0.8, 1.5, 11.7, 1.8, "CÔNG THỨC ĐỀ XUẤT CỦA ĐỒ ÁN", [
        "Đưa thêm yếu tố Chi phí tài chính và Công sức kỹ thuật vào mẫu số:",
        "                 Điểm ưu tiên cải tiến = ( Mức độ nghiêm trọng × Gap )  /  ( Chi phí + 0.2 × Công sức )",
        "• Chi phí và Công sức được đánh giá theo thang từ 1 đến 5.",
        "• Ý nghĩa: Đo lường tỷ số Lợi ích trên Chi phí -> Ưu tiên các giải pháp mang lại hiệu quả bảo vệ cao mà giá thành rẻ."
    ], bg=COLOR_FORMULA_BG, border=COLOR_FORMULA_BORDER, title_color=COLOR_ACCENT)
    
    tao_hop(s9, 0.8, 3.5, 5.6, 3.4, "Minh Chứng Chuyển Biến Thứ Hạng", [
        "• Biện pháp Phân vùng mạng:",
        "  - Chi phí cực đắt, cần nhiều công sức.",
        "  - Bài báo xếp Hạng 2 -> Đồ án đẩy lùi xuống Hạng 4 để làm sau.",
        "• Biện pháp Kiểm kê tài sản thiết bị:",
        "  - Chi phí rất rẻ nhưng mang lại tầm nhìn kiểm soát toàn diện.",
        "  - Bài báo xếp Hạng 3 -> Đồ án đẩy lên Hạng 2 làm ngay."
    ])
    
    tao_hop(s9, 6.8, 3.5, 5.7, 3.4, "Ý Nghĩa Thực Tiễn Cho Doanh Nghiệp Nhỏ", [
        "• Tránh tình trạng bị kẹt vốn khi dồn toàn bộ tiền vào một dự án quá đắt.",
        "• Giảm thiểu tối đa các rủi ro nguy hiểm ngay trong những tháng đầu tiên.",
        "• Tối ưu hóa nguồn lực tài chính trước khi tính đến các giải pháp dài hạn."
    ])
    
    s9.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Đóng góp lớn nhất của đồ án là đưa Chi phí và Công sức vào mẫu số để đo lường hiệu quả đầu tư. "
        "Nhờ đó, những biện pháp hiệu quả cao mà chi phí rẻ như kiểm kê tài sản hay quét mã nguồn tự động "
        "được đẩy lên làm ngay trong tháng đầu. Còn những biện pháp quá đắt tiền như phân vùng mạng vi mô "
        "sẽ được dời lại giai đoạn sau. Điều này giúp doanh nghiệp nhỏ an toàn hơn mà không lo bị kiệt quệ tài chính."
    )

    # =========================================================================
    # SLIDE 10: THIẾT KẾ & KẾT QUẢ THỰC NGHIỆM ĐỊNH LƯỢNG (GỘP CẶP 2: SLIDE 11 & 12 CŨ)
    # =========================================================================
    s10 = prs.slides.add_slide(blank_layout)
    them_header(s10, 10, "Thiết Kế & Kết Quả Thực Nghiệm Định Lượng", "Kiểm chứng khoa học ba đợt chạy độc lập và kết quả đo đạc độ ổn định thống kê", tag="ĐỒ ÁN")
    
    # Khối tóm tắt thiết kế thực nghiệm & kiểm thử ở trên
    tao_hop(s10, 0.8, 1.4, 11.7, 1.25, "", [
        "• Thiết kế thực nghiệm: Chạy kiểm chứng qua 3 đợt khảo sát độc lập với hạt giống cố định: Seed 42, 100 và 2026.",
        "• Bộ kiểm thử tự động toàn diện: Xây dựng 6 bài kiểm thử chức năng và bắt lỗi ngoại lệ -> Vượt qua 6/6 bài test trong 0.029 giây."
    ], bg=COLOR_FORMULA_BG, border=COLOR_FORMULA_BORDER, font_size=11.5)
    
    # Bảng số liệu thực nghiệm ở giữa
    rows, cols = 8, 6
    left, top, width, height = Inches(0.8), Inches(2.8), Inches(11.7), Inches(3.1)
    table_shape = s10.shapes.add_table(rows, cols, left, top, width, height)
    table = table_shape.table
    
    headers = ["Trụ Cột / Chỉ Số", "Lần 1 (Seed 42)", "Lần 2 (Seed 100)", "Lần 3 (Seed 2026)", "Trung Bình (Mean)", "Độ Lệch Chuẩn (σ)"]
    for c_idx, h_text in enumerate(headers):
        cell = table.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = COLOR_PRIMARY
        p = cell.text_frame.paragraphs[0]
        p.text = h_text
        p.font.bold = True
        p.font.size = Pt(11)
        p.font.color.rgb = COLOR_WHITE
        p.alignment = PP_ALIGN.CENTER
        
    data_rows = [
        ["Định danh người dùng", "3.38", "1.88", "2.00", "2.42", "0.834"],
        ["Thiết bị đầu cuối", "1.83", "2.67", "2.67", "2.39", "0.485"],
        ["Hạ tầng mạng", "3.67", "2.83", "2.83", "3.11", "0.485"],
        ["Ứng dụng & Dịch vụ", "2.50", "1.83", "1.83", "2.05", "0.387"],
        ["Dữ liệu cốt lõi", "2.50", "2.50", "3.50", "2.83", "0.577"],
        ["Điểm tổng thể", "2.79", "2.32", "2.59", "2.57", "0.236"],
        ["Độ bao phủ chuẩn OSCAL", "100%", "100%", "100%", "100.0%", "0.000"],
    ]
    
    for r_idx, row_vals in enumerate(data_rows, start=1):
        for c_idx, val in enumerate(row_vals):
            cell = table.cell(r_idx, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = COLOR_WHITE if r_idx % 2 == 0 else COLOR_CARD_BG
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.size = Pt(10.5)
            p.font.color.rgb = COLOR_NAVY_TITLE if r_idx == 6 else COLOR_TEXT_MAIN
            if r_idx == 6 or c_idx == 0:
                p.font.bold = True
            p.alignment = PP_ALIGN.CENTER if c_idx > 0 else PP_ALIGN.LEFT
            
    tao_hop(s10, 0.8, 6.05, 11.7, 1.1, "", [
        "• Độ ổn định cao: Độ lệch chuẩn tổng thể chỉ là 0.236 (< 0.3) chứng minh kết quả rất nhất quán, không bị phụ thuộc vào nhiễu ngẫu nhiên.",
        "• Hiệu năng xử lý: Thời gian thực thi trung bình chỉ mất 11.6 mili-giây, cực kỳ nhẹ và hoàn toàn khả thi trên máy tính cá nhân."
    ], font_size=11)
    
    s10.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Slide này thể hiện toàn bộ thiết kế và kết quả thực nghiệm: "
        "Nhóm thiết kế ma trận 3 lần chạy với hạt giống Seed 42, 100 và 2026, đồng thời vượt qua 6/6 bài kiểm thử tự động. "
        "Kết quả đo đạc trên bảng cho thấy: Điểm trưởng thành Zero Trust trung bình đạt 2.57 trên thang 5. "
        "Độ lệch chuẩn tổng thể chỉ là 0.236, chứng minh phương pháp đo lường rất ổn định và nhất quán. "
        "Độ bao phủ dữ liệu đạt 100% và thời gian tính toán chỉ mất 11.6 mili-giây."
    )

    # =========================================================================
    # SLIDE 11: KẾT LUẬN & ĐỊNH HƯỚNG GIAI ĐOẠN TIẾP THEO
    # =========================================================================
    s11 = prs.slides.add_slide(blank_layout)
    them_header(s11, 11, "Kết Luận & Kế Hoạch Phát Triển Giai Đoạn Cuối Kỳ", "Đánh giá mức độ hoàn thành giai đoạn giữa kỳ và lộ trình hoàn thiện đề tài", tag="TỔNG KẾT")
    
    tao_hop(s11, 0.8, 1.5, 5.6, 5.4, "1. Kết Quả Hoàn Thành Giữa Kỳ", [
        "• Phân tích sâu sắc phương pháp luận bài báo khoa học Q1.",
        "• Xây dựng thành công khung đánh giá Zero Trust 5 trụ cột cho doanh nghiệp nhỏ giả lập.",
        "• Tích hợp thành công dữ liệu máy đọc NIST OSCAL.",
        "• Đề xuất thuật toán cải tiến chi phí mang lại giá trị thực tiễn cao.",
        "• Hệ thống phần mềm hoàn chỉnh, vượt qua 100% các bài kiểm thử tự động, lưu trữ dữ liệu đo đạc minh bạch."
    ])
    
    tao_hop(s11, 6.8, 1.5, 5.7, 5.4, "2. Định Hướng Phát Triển Cuối Kỳ", [
        "• Mở rộng tập khảo sát lên 50 - 100 mã kiểm soát toàn diện.",
        "• Ứng dụng giải thuật tối ưu hóa bài toán cái túi để tự động phân bổ ngân sách theo từng quý.",
        "• Xây dựng giao diện web trực quan hiển thị biểu đồ mạng nhện 5 trụ cột và tự động xuất báo cáo tư vấn cho doanh nghiệp."
    ])
    
    s11.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (40s):\n"
        "Tổng kết lại, nhóm đã hoàn thành trọn vẹn mục tiêu giữa kỳ: mổ xẻ bài báo lý thuyết, "
        "xây dựng thành công khung đánh giá Zero Trust cho doanh nghiệp nhỏ giả lập, "
        "đề xuất thuật toán cải tiến chi phí và có kết quả thực nghiệm vững chắc. "
        "Trong giai đoạn cuối kỳ, nhóm sẽ mở rộng thêm số lượng kiểm soát và xây dựng giao diện web trực quan."
    )

    # =========================================================================
    # SLIDE 12: LỜI CẢM ƠN & HỎI ĐÁP
    # =========================================================================
    s12 = prs.slides.add_slide(blank_layout)
    bg12 = s12.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg12.fill.solid()
    bg12.fill.fore_color.rgb = COLOR_BG_DARK
    bg12.line.fill.background()
    
    tb12 = s12.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.333), Inches(3.8))
    tf12 = tb12.text_frame
    tf12.word_wrap = True
    
    p_end = tf12.paragraphs[0]
    p_end.text = "TỔNG KẾT BÁO CÁO GIỮA KỲ"
    p_end.font.size = Pt(16)
    p_end.font.bold = True
    p_end.font.color.rgb = COLOR_ACCENT
    p_end.space_after = Pt(10)
    
    p_main = tf12.add_paragraph()
    p_main.text = "CẢM ƠN THẦY VÀ HỘI ĐỒNG ĐÃ LẮNG NGHE!"
    p_main.font.size = Pt(28)
    p_main.font.bold = True
    p_main.font.color.rgb = COLOR_WHITE
    p_main.space_after = Pt(16)
    
    p_sub = tf12.add_paragraph()
    p_sub.text = (
        "Đề tài: Zero Trust maturity assessment cho doanh nghiệp nhỏ giả lập\n"
        "Sinh viên: Nguyễn Hoàng Tuấn  •  MSSV: 1150070049  •  GVHD: ThS Phạm Trọng Huynh\n"
        "Nhóm sẵn sàng trả lời các câu hỏi phản biện và thực hiện chạy minh họa phần mềm trực tiếp."
    )
    p_sub.font.size = Pt(14)
    p_sub.font.color.rgb = RGBColor(203, 213, 225)
    
    s12.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (25s):\n"
        "Bài báo cáo của em xin được kết thúc tại đây. "
        "Em xin chân thành cảm ơn Thầy và các bạn đã chú ý lắng nghe. "
        "Em rất mong nhận được những góp ý quý báu từ Thầy và sẵn sàng trả lời câu hỏi cũng như chạy minh họa phần mềm trực tiếp ạ!"
    )
    
    # Luu file PowerPoint 12 slide
    duong_dan_xuat = os.path.join(os.path.dirname(os.path.dirname(__file__)), "bao_cao_giua_ky_12_slide.pptx")
    prs.save(duong_dan_xuat)
    print(f"[XUAT THANH CONG] File presentation chuan 12 slide da luu tai: {duong_dan_xuat}")
    return duong_dan_xuat

if __name__ == "__main__":
    tao_slide_do_an_chuan_12_slide()
