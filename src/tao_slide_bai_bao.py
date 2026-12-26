import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def tao_slide_bai_bao_chuyen_sau():
    prs = Presentation()
    # Chuan man hinh rong 16:9
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    
    # Bang mau hoc thuat trang nha, ro rang
    COLOR_BG_DARK = RGBColor(15, 23, 42)       # #0F172A (Deep Slate Dark)
    COLOR_NAVY_TITLE = RGBColor(30, 41, 59)    # #1E293B
    COLOR_PRIMARY = RGBColor(14, 116, 144)     # #0E7490 (Teal Cyan)
    COLOR_ACCENT = RGBColor(2, 132, 199)       # #0284C7 (Blue Accent)
    COLOR_TEXT_MAIN = RGBColor(51, 65, 85)     # #334155 (Slate Dark)
    COLOR_TEXT_MUTED = RGBColor(100, 116, 139) # #64748B
    COLOR_WHITE = RGBColor(255, 255, 255)
    COLOR_CARD_BG = RGBColor(248, 250, 252)    # #F8FAFC
    COLOR_CARD_BORDER = RGBColor(226, 232, 240)# #E2E8F0
    COLOR_FORMULA_BG = RGBColor(238, 242, 255) # Light Indigo for formulas
    COLOR_FORMULA_BORDER = RGBColor(199, 210, 254)
    COLOR_ALERT_BG = RGBColor(254, 242, 242)   # Light Red for Limitations
    COLOR_ALERT_BORDER = RGBColor(254, 202, 202)
    COLOR_ALERT_TEXT = RGBColor(185, 28, 28)
    
    blank_layout = prs.slide_layouts[6]
    
    def them_header(slide, so_trang, tieu_de, phu_de=""):
        # Top accent bar
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
        bar.fill.solid()
        bar.fill.fore_color.rgb = COLOR_PRIMARY
        bar.line.fill.background()
        
        # Slide number badge
        badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.8), Inches(0.35), Inches(1.2), Inches(0.4))
        badge.fill.solid()
        badge.fill.fore_color.rgb = COLOR_CARD_BG
        badge.line.color.rgb = COLOR_CARD_BORDER
        tf_b = badge.text_frame
        p_b = tf_b.paragraphs[0]
        p_b.text = f"PHẦN {so_trang:02d}" if so_trang > 1 else "BÁO CÁO"
        p_b.font.size = Pt(11)
        p_b.font.bold = True
        p_b.font.color.rgb = COLOR_PRIMARY
        p_b.alignment = PP_ALIGN.CENTER
        
        # Title text
        tb = slide.shapes.add_textbox(Inches(2.2), Inches(0.25), Inches(10.4), Inches(0.85))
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

    def tao_hop_noi_dung(slide, left, top, width, height, tieu_de="", noi_dung=[], bg=COLOR_CARD_BG, border=COLOR_CARD_BORDER, title_color=COLOR_PRIMARY, font_size=12.5):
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
            p0.font.size = Pt(font_size + 2)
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
    # SLIDE 1: TRANG BÌA (KHÔNG LIỆT KÊ TÁC GIẢ BÀI BÁO)
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    bg1 = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg1.fill.solid()
    bg1.fill.fore_color.rgb = COLOR_BG_DARK
    bg1.line.fill.background()
    
    tb1 = s1.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.333), Inches(3.6))
    tf1 = tb1.text_frame
    tf1.word_wrap = True
    
    p = tf1.paragraphs[0]
    p.text = "BÁO CÁO TIỂU LUẬN / ĐỒ ÁN GIỮA KỲ"
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = COLOR_ACCENT
    p.space_after = Pt(14)
    
    p2 = tf1.add_paragraph()
    p2.text = "PHÂN TÍCH & TÁI LẬP PHƯƠNG PHÁP LUẬN\nBÀI BÁO KHOA HỌC: FROM CYBERSECURITY TO CYBER RESILIENCE"
    p2.font.size = Pt(27)
    p2.font.bold = True
    p2.font.color.rgb = COLOR_WHITE
    p2.space_after = Pt(14)
    
    p3 = tf1.add_paragraph()
    p3.text = "Tạp chí: Journal of Cybersecurity (Oxford Academic, Q1)  •  Mã định danh DOI: 10.1093/cybsec/tyag011"
    p3.font.size = Pt(15)
    p3.font.color.rgb = RGBColor(203, 213, 225)
    
    tb_bot = s1.shapes.add_textbox(Inches(1.0), Inches(5.6), Inches(11.333), Inches(1.2))
    p_bot = tb_bot.text_frame.paragraphs[0]
    p_bot.text = "Chủ đề: Đánh giá khả năng chống chịu, phân tích khoảng cách (Gap) và xếp lộ trình ưu tiên (Roadmap)"
    p_bot.font.size = Pt(13)
    p_bot.font.color.rgb = COLOR_TEXT_MUTED
    
    s1.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (30s):\n"
        "Kính chào Thầy/Cô và các bạn! Hôm nay em xin đại diện nhóm trình bày báo cáo giữa kỳ với nội dung: "
        "'Phân tích và tái lập phương pháp luận bài báo khoa học: From cybersecurity to cyber resilience'. "
        "Bài báo được xuất bản trên tạp chí chuyên ngành Q1 uy tín Journal of Cybersecurity của Oxford Academic. "
        "Nội dung trọng tâm hôm nay nhóm sẽ đi sâu vào bài toán nghiên cứu, các giả định khoa học, luồng xử lý 4 bước, "
        "các công thức toán học cốt lõi và phân tích 5 hạn chế lớn của bài báo."
    )

    # =========================================================================
    # SLIDE 2: BÀI TOÁN NGHIÊN CỨU & BỐI CẢNH
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    them_header(s2, 2, "Bài Toán Nghiên Cứu: Sự Bất Lực Của Cybersecurity Truyền Thống", "Tại sao phải chuyển dịch trọng tâm sang Khả năng phục hồi không gian mạng (Cyber Resilience)?")
    
    tao_hop_noi_dung(s2, 0.8, 1.5, 5.6, 5.4, "1. Thực Trạng An Ninh Mạng Cũ", [
        "• Tư duy 'Phòng thủ tường thành' (Castle-and-Moat):",
        "  - Chỉ tập trung vào việc chặn kẻ tấn công ở cổng biên giới (Firewall, IPS, Antivirus).",
        "• Tuân thủ mang tính đối phó (Compliance-driven):",
        "  - Doanh nghiệp chỉ tích checklist để đối phó kiểm toán thay vì rèn luyện khả năng thực chiến.",
        "• Thực tế chấn động từ các cuộc tấn công gần đây:",
        "  - Vụ SolarWinds (tấn công chuỗi cung ứng phần mềm) và Colonial Pipeline (khóa đường ống dẫn dầu) chứng minh: Kẻ tấn công CHẮC CHẮN sẽ vượt qua được lớp phòng thủ biên giới.",
        "• Khi bị chọc thủng vỏ bọc, hệ thống sụp đổ hoàn toàn vì không có khả năng chống đỡ bên trong."
    ])
    
    tao_hop_noi_dung(s2, 6.8, 1.5, 5.7, 5.4, "2. Bài Toán Bài Báo Đặt Ra", [
        "• Định nghĩa Cyber Resilience (Khả năng phục hồi):",
        "  - Là năng lực dự đoán, chống chịu chấn thương, duy trì vận hành liên tục và nhanh chóng thích ứng khi sự cố xảy ra.",
        "• Chuyển dịch câu hỏi trọng tâm:",
        "  - Cũ: 'Làm thế nào để 100% không bị hacker đột nhập?' (Bất khả thi).",
        "  - Mới: 'Khi hacker đã lọt vào bên trong, hệ thống chịu đòn thế nào và khôi phục dịch vụ cốt lõi ra sao?'.",
        "• Mục tiêu của bài báo:",
        "  - Xây dựng một phương pháp luận có tính hệ thống (systemic) và mở rộng được (scalable) để lượng hóa khả năng phục hồi của tổ chức."
    ])
    
    s2.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (45s):\n"
        "Đầu tiên là bài toán nghiên cứu: Bài báo chỉ ra rằng lối làm an ninh mạng truyền thống chỉ chăm chăm dựng tường thành ngăn chặn ở cửa "
        "và tích checklist đối phó. Nhưng các vụ tấn công chuỗi cung ứng gần đây chứng minh rằng không có hệ thống nào an toàn tuyệt đối. "
        "Vì vậy, bài toán sống còn hiện nay là phải chuyển dịch sang Cyber Resilience – tức là khả năng chịu đòn, duy trì hoạt động cốt lõi "
        "và khôi phục thích ứng ngay cả khi kẻ địch đã vào bên trong hệ thống."
    )

    # =========================================================================
    # SLIDE 3: CÁC GIẢ ĐỊNH KHOA HỌC CỦA TÁC GIẢ
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    them_header(s3, 3, "Các Giả Định Khoa Học Nền Tảng Của Bài Báo", "Ba giả định mang tính nguyên lý chi phối toàn bộ phương pháp luận")
    
    tao_hop_noi_dung(s3, 0.8, 1.5, 3.7, 5.4, "Giả Định 1: Sự Cố Là Tất Yếu", [
        "• 'Assumed Breach' Principle:",
        "  - Mọi hệ thống thông tin phức tạp đều tồn tại lỗ hổng chưa biết (Zero-day) hoặc sai sót từ con người.",
        "• Ý nghĩa phương pháp luận:",
        "  - Việc bị xâm nhập không còn là một biến cố bất ngờ mà là một ĐIỀU KIỆN TIÊN ĐỀ bắt buộc phải đưa vào mô hình thiết kế."
    ])
    
    tao_hop_noi_dung(s3, 4.8, 1.5, 3.7, 5.4, "Giả Định 2: Vòng Đời 4 Pha", [
        "• Khả năng phục hồi không phải là một trạng thái tĩnh tại một thời điểm.",
        "• Nó phải được đo lường xuyên suốt 4 pha thời gian sinh mệnh:",
        "  1. Plan: Lập kế hoạch trước thảm họa.",
        "  2. Absorb: Chịu đòn trong thảm họa.",
        "  3. Recover: Khôi phục sau thảm họa.",
        "  4. Adapt: Tiến hóa để không tái phạm."
    ])
    
    tao_hop_noi_dung(s3, 8.8, 1.5, 3.7, 5.4, "Giả Định 3: Rủi Ro Dây Chuyền", [
        "• 'Systemic & Supply Chain Risk':",
        "  - Một tổ chức không tồn tại cô lập mà nằm trong một hệ sinh thái kết nối chằng chịt.",
        "• Rủi ro từ nhà cung cấp bên thứ ba hoặc hạ tầng chia sẻ có thể kéo sập toàn bộ tổ chức cho dù hệ thống nội bộ của họ được bảo mật rất tốt."
    ])
    
    s3.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (45s):\n"
        "Toàn bộ nghiên cứu của bài báo được xây dựng trên 3 giả định khoa học then chốt: "
        "Giả định thứ nhất: Sự cố an ninh mạng là điều tất yếu sẽ xảy ra, phải chấp nhận tiền đề bị xâm nhập để thiết kế hệ thống. "
        "Giả định thứ hai: Năng lực phục hồi phải được đo lường xuyên suốt vòng đời 4 pha: Lập kế hoạch, Hấp thụ chấn thương, Khôi phục và Thích ứng. "
        "Giả định thứ ba: Rủi ro phụ thuộc dây chuyền từ chuỗi cung ứng bên ngoài nguy hiểm không kém lỗ hổng nội bộ."
    )

    # =========================================================================
    # SLIDE 4: TỔNG QUAN LUỒNG XỬ LÝ 4 BƯỚC CỦA BÀI BÁO
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    them_header(s4, 4, "Tổng Quan Luồng Phương Pháp Luận 4 Bước", "Quy trình chuyển đổi từ lý thuyết trừu tượng sang kế hoạch hành động cụ thể")
    
    tao_hop_noi_dung(s4, 0.8, 1.6, 2.7, 5.2, "BƯỚC 1\nKhung Phân Loại", [
        "• Thiết lập ma trận đánh giá:",
        "• Áp dụng Khối lập phương Cyber Resilience Cube.",
        "• Chuẩn hóa các chiều không gian năng lực cần khảo sát."
    ])
    
    tao_hop_noi_dung(s4, 3.8, 1.6, 2.7, 5.2, "BƯỚC 2\nĐánh Giá Hiện Trạng", [
        "• Khảo sát & thu thập bằng chứng kiểm toán.",
        "• Định lượng năng lực thực tế của tổ chức.",
        "• Xác định mức độ hoàn thiện ở từng pha."
    ])
    
    tao_hop_noi_dung(s4, 6.8, 1.6, 2.7, 5.2, "BƯỚC 3\nPhân Tích Gap", [
        "• So sánh Thực tế vs Mục tiêu chuẩn.",
        "• Áp dụng công thức tính khoảng cách.",
        "• Bộc lộ các 'Điểm mù' (Blind Spots) nguy hiểm."
    ])
    
    tao_hop_noi_dung(s4, 9.8, 1.6, 2.7, 5.2, "BƯỚC 4\nLộ Trình Ưu Tiên", [
        "• Thuật toán Action Prioritization.",
        "• Xếp hạng việc cần khắc phục theo rủi ro.",
        "• Xuất bản Roadmap hành động từng bước."
    ])
    
    s4.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (35s):\n"
        "Đây là bức tranh tổng quan về luồng phương pháp luận 4 bước mà bài báo đề xuất: "
        "Bước 1 là thiết lập khung phân loại 3 chiều để định vị năng lực. "
        "Bước 2 là thu thập dữ liệu để đánh giá hiện trạng thực tế. "
        "Bước 3 là phân tích khoảng cách Gap giữa hiện trạng và mục tiêu để tìm ra điểm mù. "
        "Và Bước 4 là chạy thuật toán xếp thứ tự ưu tiên các hành động để tạo ra lộ trình Roadmap. "
        "Sau đây nhóm xin đi chi tiết vào từng bước một."
    )

    # =========================================================================
    # SLIDE 5: BƯỚC 1: KHUNG CYBER RESILIENCE CUBE
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    them_header(s5, 5, "Bước 1: Thiết Lập Khung Đánh Giá - Cyber Resilience Cube", "Mô hình khối lập phương 3 chiều chuẩn hóa toàn bộ năng lực an ninh mạng")
    
    tao_hop_noi_dung(s5, 0.8, 1.5, 3.7, 5.4, "Trục 1: Thời Gian (4 Pha)", [
        "• Plan (Kế hoạch):",
        "  - Đánh giá rủi ro, sao lưu dự phòng, huấn luyện đội ngũ.",
        "• Absorb (Hấp thụ chấn thương):",
        "  - Cô lập vùng lây nhiễm, duy trì dịch vụ tối thiểu khi bị tấn công.",
        "• Recover (Khôi phục):",
        "  - Khôi phục cơ sở dữ liệu, sửa chữa hệ thống bị phá hủy.",
        "• Adapt (Thích ứng - Quan trọng nhất):",
        "  - Học hỏi từ cuộc tấn công để tự cải tiến quy trình phòng thủ."
    ])
    
    tao_hop_noi_dung(s5, 4.8, 1.5, 3.7, 5.4, "Trục 2: Quy Mô (System Scale)", [
        "• Cấp Linh kiện (Component):",
        "  - Từng con chip, máy trạm, thiết bị mạng riêng lẻ.",
        "• Cấp Phân hệ (Subsystem):",
        "  - Cụm máy chủ cơ sở dữ liệu, mạng nội bộ phòng ban.",
        "• Cấp Hệ thống (System):",
        "  - Toàn bộ hạ tầng công nghệ thông tin của tổ chức.",
        "• Cấp Hệ sinh thái (Ecosystem):",
        "  - Chuỗi cung ứng, đối tác phần mềm đám mây bên thứ ba."
    ])
    
    tao_hop_noi_dung(s5, 8.8, 1.5, 3.7, 5.4, "Trục 3: Lĩnh Vực (Domain)", [
        "• Kỹ thuật (Technical):",
        "  - Công nghệ, phần cứng, phần mềm, mã hóa.",
        "• Quy trình tổ chức (Organizational):",
        "  - Chính sách vận hành, phân quyền nội bộ.",
        "• Con người (Human):",
        "  - Nhận thức an toàn, kỹ năng ứng phó sự cố.",
        "• Thể chế (Institutional):",
        "  - Pháp luật, quy định tuân thủ của nhà nước."
    ])
    
    s5.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Ở Bước 1, tác giả phát minh ra mô hình Cyber Resilience Cube gồm 3 chiều không gian: "
        "Chiều thứ nhất là 4 pha thời gian: Chuẩn bị, Chịu đòn, Khôi phục và Thích ứng. "
        "Chiều thứ hai là Quy mô: mở rộng từ từng linh kiện máy tính, phân hệ, cho đến toàn bộ chuỗi cung ứng. "
        "Chiều thứ ba là 4 lĩnh vực: không chỉ có Kỹ thuật, mà còn có Quy trình, Con người và Thể chế. "
        "Mô hình này giúp tổ chức nhìn thấy bức tranh phòng thủ toàn diện thay vì chỉ nhìn vào một chiếc tường lửa."
    )

    # =========================================================================
    # SLIDE 6: BƯỚC 2: ĐÁNH GIÁ HIỆN TRẠNG NĂNG LỰC
    # =========================================================================
    s6 = prs.slides.add_slide(blank_layout)
    them_header(s6, 6, "Bước 2: Thu Thập Bằng Chứng & Đánh Giá Hiện Trạng", "Lượng hóa hiện trạng của từng biện pháp an ninh dựa trên bằng chứng kiểm toán")
    
    tao_hop_noi_dung(s6, 0.8, 1.5, 5.6, 5.4, "1. Phương Pháp Thu Thập Bằng Chứng", [
        "• Tác giả yêu cầu kiểm toán từng biện pháp an ninh:",
        "  - Không chấp nhận câu trả lời chung chung 'có' hoặc 'không'.",
        "  - Phải có bằng chứng xác thực (Audit Evidence): nhật ký cấu hình, biên bản diễn tập, hợp đồng dịch vụ.",
        "• Phân loại 3 trạng thái thực thi:",
        "  1. Đạt (Satisfied): Đã triển khai đầy đủ và có kiểm thử định kỳ.",
        "  2. Một phần (Partially Satisfied): Đang triển khai dở dang hoặc chỉ áp dụng cho một số phòng ban.",
        "  3. Chưa đạt (Not Satisfied): Chưa có chính sách hoặc hoàn toàn bỏ trống."
    ])
    
    tao_hop_noi_dung(s6, 6.8, 1.5, 5.7, 5.4, "2. Quy Đổi Sang Thang Điểm Trưởng Thành", [
        "• Thang đo mức độ trưởng thành (Maturity Levels):",
        "  - Thang điểm chuẩn hóa từ 1.0 đến 5.0:",
        "    + Mức 1: Sơ khai, hoàn toàn bị động (Initial).",
        "    + Mức 2: Có quy trình tự phát, quản lý cục bộ.",
        "    + Mức 3: Đã chuẩn hóa quy trình toàn đơn vị.",
        "    + Mức 4: Được đo lường và giám sát tự động.",
        "    + Mức 5: Tối ưu hóa, có năng lực tự thích ứng cao nhất.",
        "• Điểm hiện tại (Current Score) phản ánh đúng năng lực chịu đựng thực tế của biện pháp kiểm soát."
    ])
    
    s6.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (45s):\n"
        "Sau khi có khung phân loại, Bước 2 là thu thập bằng chứng kiểm toán để đánh giá hiện trạng. "
        "Tác giả yêu cầu mọi đánh giá phải dựa trên bằng chứng cụ thể và chia thành 3 mức độ thực thi: Đạt hoàn toàn, Đạt một phần và Chưa đạt. "
        "Từ đó quy đổi sang thang điểm mức độ trưởng thành từ 1.0 đến 5.0. Điểm này phản ánh chân thực năng lực chịu đòn "
        "của tổ chức trước các cuộc tấn công."
    )

    # =========================================================================
    # SLIDE 7: BƯỚC 3: PHÂN TÍCH KHOẢNG CÁCH (GAP ANALYSIS)
    # =========================================================================
    s7 = prs.slides.add_slide(blank_layout)
    them_header(s7, 7, "Bước 3: Phân Tích Khoảng Cách Năng Lực (Gap Analysis)", "Công thức xác định độ hụt và nhận diện các 'Điểm mù' (Blind Spots) nguy hiểm")
    
    tao_hop_noi_dung(s7, 0.8, 1.5, 11.7, 1.8, "CÔNG THỨC TOÁN HỌC TÍNH KHOẢNG CÁCH (GAP)", [
        "Độ thiếu hụt năng lực của một biện pháp kiểm soát an ninh i được tính bằng:",
        "                           Gap(i) = max( 0 ,  Target(i) - Current(i) )",
        "• Trong đó: Target(i) là điểm mục tiêu kỳ vọng (1 - 5); Current(i) là điểm thực tế hiện tại (1 - 5).",
        "• Ý nghĩa: Nếu Gap(i) = 0 nghĩa là đã đạt chuẩn; Nếu Gap(i) > 0 nghĩa là tồn tại lỗ hổng bắt buộc phải đưa vào lộ trình xử lý."
    ], bg=COLOR_FORMULA_BG, border=COLOR_FORMULA_BORDER, title_color=COLOR_ACCENT)
    
    tao_hop_noi_dung(s7, 0.8, 3.5, 5.6, 3.4, "Khái Niệm 'Điểm Mù' (Blind Spots)", [
        "• Bài báo định nghĩa 'Điểm mù' là những vùng năng lực có Gap cực lớn nhưng bị tổ chức phớt lờ trong thời gian dài.",
        "• Phát hiện cốt lõi của tác giả:",
        "  - Các tổ chức thường có Gap = 0 ở pha Plan (kỹ thuật mua sắm).",
        "  - Nhưng Gap cực lớn (Gap > 3.0) ở pha Adapt (học hỏi kinh nghiệm) và pha Absorb (cô lập khi bị hack)."
    ])
    
    tao_hop_noi_dung(s7, 6.8, 3.5, 5.7, 3.4, "Ý Nghĩa Của Việc Lượng Hóa Gap", [
        "• Chuyển từ nhận định cảm tính sang con số đo đạc rõ ràng.",
        "• Giúp ban lãnh đạo nhìn thấy ngay:",
        "  - Lỗ hổng nào đang cách mục tiêu an toàn xa nhất.",
        "  - Đâu là mắt xích yếu nhất trong chuỗi vận hành dịch vụ cốt lõi của tổ chức."
    ])
    
    s7.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Bước 3 là bước mấu chốt: Phân tích khoảng cách Gap. "
        "Công thức của tác giả rất ngắn gọn nhưng chặt chẽ: Gap bằng Điểm mục tiêu trừ đi Điểm hiện tại. "
        "Mục nào có Gap lớn hơn 0 tức là tồn tại lỗ hổng. "
        "Thông qua công thức này, tác giả đã chỉ ra các 'Điểm mù' chí tử: Doanh nghiệp thường chuẩn bị rất tốt trước cuộc tấn công, "
        "nhưng khoảng cách thiếu hụt (Gap) ở khâu thích ứng và chuỗi cung ứng lại cực kỳ lớn, dẫn đến việc bị đánh trúng là gục ngã."
    )

    # =========================================================================
    # SLIDE 8: BƯỚC 4: THUẬT TOÁN XẾP LỘ TRÌNH ƯU TIÊN
    # =========================================================================
    s8 = prs.slides.add_slide(blank_layout)
    them_header(s8, 8, "Bước 4: Thuật Toán Xếp Lộ Trình Ưu Tiên (Action Prioritization)", "Công thức xếp hạng Baseline của tác giả: Ưu tiên theo Mức độ nghiêm trọng của rủi ro")
    
    tao_hop_noi_dung(s8, 0.8, 1.5, 11.7, 1.8, "CÔNG THỨC XẾP HẠNG ƯU TIÊN BASELINE CỦA BÀI BÁO", [
        "Điểm ưu tiên của biện pháp khắc phục i được tính theo nguyên lý rủi ro:",
        "                           Priority_Baseline(i) = Severity(i)  ×  Gap(i)",
        "• Severity(i) ∈ [1, 5]: Mức độ nghiêm trọng của hiểm họa nếu lỗ hổng này bị đối phương khai thác.",
        "• Gap(i) ∈ [0, 4]: Độ thiếu hụt năng lực đã tính toán ở Bước 3.",
        "• Quy tắc xếp hạng: Toàn bộ danh sách hành động được sắp xếp GIẢM DẦN theo điểm Priority."
    ], bg=COLOR_FORMULA_BG, border=COLOR_FORMULA_BORDER, title_color=COLOR_ACCENT)
    
    tao_hop_noi_dung(s8, 0.8, 3.5, 5.6, 3.4, "Nguyên Lý Thiết Kế Của Tác Giả", [
        "• 'Risk-First Philosophy':",
        "  - Tập trung giải quyết những rủi ro đe dọa trực tiếp đến sự sống còn của sứ mệnh tổ chức.",
        "• Kết hợp hai yếu tố cốt lõi:",
        "  - Hiểm họa nguy hiểm nhất (Severity cao).",
        "  - Khoảng cách bị hổng nặng nhất (Gap lớn).",
        "  -> Tích số hai yếu tố này sẽ đẩy biện pháp đó lên đầu hàng đợi."
    ])
    
    tao_hop_noi_dung(s8, 6.8, 3.5, 5.7, 3.4, "Đầu Ra Của Thuật Toán: Lộ Trình Roadmap", [
        "• Danh sách thứ tự hành động rõ ràng:",
        "  - Hạng 1, 2, 3: Phải khắc phục ngay lập tức (Giai đoạn khẩn cấp).",
        "  - Hạng trung bình: Thực hiện trong kế hoạch trung hạn.",
        "  - Hạng thấp: Duy trì và theo dõi định kỳ.",
        "• Tránh tình trạng ban lãnh đạo làm theo cảm tính hoặc làm việc dễ trước việc khó sau."
    ])
    
    s8.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Sau khi có Gap, Bước 4 là chạy thuật toán xếp lộ trình ưu tiên. "
        "Tác giả đưa ra công thức Baseline: Điểm ưu tiên bằng Mức độ nghiêm trọng (Severity) nhân với Khoảng cách (Gap). "
        "Triết lý của tác giả là 'Risk-First' – việc nào hiểm họa càng lớn và khoảng cách hụt càng nhiều thì bắt buộc phải làm trước. "
        "Danh sách sau đó được xếp từ cao xuống thấp để tạo ra một lộ trình Roadmap hành động từng bước cho doanh nghiệp."
    )

    # =========================================================================
    # SLIDE 9: VÍ DỤ MINH HỌA ÁP DỤNG CÔNG THỨC
    # =========================================================================
    s9 = prs.slides.add_slide(blank_layout)
    them_header(s9, 9, "Ví Dụ Số Học Minh Họa Hoạt Động Của Công Thức", "Mô phỏng từng bước tính toán cho 4 biện pháp kiểm soát an ninh cụ thể")
    
    rows, cols = 5, 7
    left, top, width, height = Inches(0.8), Inches(1.5), Inches(11.7), Inches(3.2)
    t_shape = s9.shapes.add_table(rows, cols, left, top, width, height)
    tbl = t_shape.table
    
    headers = ["Biện pháp kiểm soát", "Hiện tại (C)", "Mục tiêu (T)", "Gap (T - C)", "Severity (S)", "Điểm (S × Gap)", "Thứ Hạng"]
    for c_i, h in enumerate(headers):
        c = tbl.cell(0, c_i)
        c.fill.solid()
        c.fill.fore_color.rgb = COLOR_PRIMARY
        p = c.text_frame.paragraphs[0]
        p.text = h
        p.font.bold = True
        p.font.size = Pt(11)
        p.font.color.rgb = COLOR_WHITE
        p.alignment = PP_ALIGN.CENTER
        
    sample_data = [
        ["Xác thực đa yếu tố (MFA cho Admin)", "1.0", "5.0", "4.0", "5", "20.0", "HẠNG 1 (Làm ngay)"],
        ["Phân vùng mạng (Microsegmentation)", "2.0", "5.0", "3.0", "5", "15.0", "HẠNG 2"],
        ["Kiểm kê tài sản thiết bị tự động", "1.0", "4.0", "3.0", "4", "12.0", "HẠNG 3"],
        ["Chính sách mật khẩu người dùng", "4.0", "5.0", "1.0", "3", "3.0", "HẠNG 4 (Làm sau)"],
    ]
    
    for r_i, r_vals in enumerate(sample_data, start=1):
        for c_i, val in enumerate(r_vals):
            c = tbl.cell(r_i, c_i)
            c.fill.solid()
            c.fill.fore_color.rgb = COLOR_WHITE if r_i % 2 == 0 else COLOR_CARD_BG
            p = c.text_frame.paragraphs[0]
            p.text = val
            p.font.size = Pt(11)
            p.font.color.rgb = COLOR_NAVY_TITLE if c_i == 6 else COLOR_TEXT_MAIN
            if c_i == 6:
                p.font.bold = True
            p.alignment = PP_ALIGN.CENTER if c_i > 0 else PP_ALIGN.LEFT

    tao_hop_noi_dung(s9, 0.8, 5.0, 11.7, 1.9, "Nhận Xét Về Kết Quả Minh Họa", [
        "• MFA cho Admin đạt điểm ưu tiên cao nhất (20.0): Do Severity = 5 (cực kỳ nghiêm trọng) và Gap = 4.0 (chưa triển khai).",
        "• Chính sách mật khẩu có Severity = 3 nhưng Gap chỉ bằng 1.0 -> Điểm ưu tiên chỉ đạt 3.0 -> Xếp cuối bảng (Hạng 4).",
        "• Kết luận: Công thức của tác giả hoạt động rất logic và minh bạch trong việc tách bạch thứ tự ưu tiên."
    ])
    
    s9.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Để Thầy/Cô dễ hình dung, nhóm đã đưa ra bảng số học minh họa cách công thức vận hành: "
        "Ví dụ biện pháp Bật MFA cho Admin: điểm hiện tại mới đạt 1.0, mục tiêu là 5.0 -> Gap là 4.0. Nhân với mức độ nghiêm trọng 5 "
        "thì điểm ưu tiên lên tới 20.0, đứng vị trí Hạng 1 bắt buộc phải làm ngay. "
        "Trong khi đó, chính sách mật khẩu đã làm gần xong (Gap = 1.0) nên điểm ưu tiên chỉ là 3.0, xếp hạng 4 để làm sau. "
        "Ví dụ này chứng minh công thức của tác giả hoạt động rất rõ ràng và định lượng."
    )

    # =========================================================================
    # SLIDE 10: 5 HẠN CHẾ CỐT TỬ CỦA BÀI BÁO GỐC (CHUẨN 5 HẠN CHẾ ĐỀ BÀI)
    # =========================================================================
    s10 = prs.slides.add_slide(blank_layout)
    them_header(s10, 10, "Năm Hạn Chế Cốt Tử Của Bài Báo Gốc", "Phân tích 5 điểm nghẽn phương pháp luận làm cơ sở cho việc cải tiến")
    
    # Hàng trên: 2 Hộp lớn (Trọng tâm dữ liệu & Chi phí)
    tao_hop_noi_dung(s10, 0.8, 1.5, 5.7, 2.5, "1. Hoàn Toàn Không Có Dataset Số Mở", [
        "• Dữ liệu bài báo chỉ là ~30 tệp PDF văn bản chính sách.",
        "• Không có file CSV/JSON hay số liệu máy đo để kiểm chứng thực nghiệm.",
        "• Hoàn toàn mang tính phân tích định tính chủ quan của tác giả."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11.5)
    
    tao_hop_noi_dung(s10, 6.8, 1.5, 5.7, 2.5, "2. Bỏ Qua Ràng Buộc Ngân Sách (Chi Phí)", [
        "• ĐÂY LÀ NHƯỢC ĐIỂM CHÍ TỬ CỦA BÀI BÁO:",
        "• Công thức Baseline chỉ nhìn rủi ro mà 'mù' về mặt chi phí và công sức.",
        "• Đẩy các dự án tốn kém triệu USD lên đầu -> Doanh nghiệp vừa và nhỏ sẽ cạn kiệt ngân sách trước khi đạt trạng thái an toàn."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11.5)
    
    # Hàng dưới: 3 Hộp nhỏ (Công cụ, Chuẩn hóa, Thống kê)
    tao_hop_noi_dung(s10, 0.8, 4.2, 3.7, 2.8, "3. Thiếu Mã Nguồn & Tự Động Hóa", [
        "• Tác giả không cung cấp bất kỳ dòng code Python hay script phần mềm nào.",
        "• Mọi quy trình chỉ mô tả bằng lời văn trên giấy.",
        "• Người dùng phải tính toán thủ công bằng tay nếu không tự lập trình lại."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11)
    
    tao_hop_noi_dung(s10, 4.8, 4.2, 3.7, 2.8, "4. Chưa Chuẩn Hóa Máy Đọc", [
        "• Khung đánh giá chưa liên kết với các chuẩn dữ liệu mở quốc tế (như NIST OSCAL JSON).",
        "• Khó tích hợp trực tiếp vào hệ thống giám sát SIEM/SOAR hiện đại của doanh nghiệp."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11)
    
    tao_hop_noi_dung(s10, 8.8, 4.2, 3.7, 2.8, "5. Thiếu Kiểm Chứng Thống Kê", [
        "• Kết luận chỉ dựa trên đánh giá 1 lần duy nhất.",
        "• Thiếu thực nghiệm lặp lại qua nhiều chu kỳ hoặc nhiều phòng ban.",
        "• Chưa đo lường độ ổn định (Consistency) và độ lệch chuẩn của thang đo."
    ], bg=COLOR_ALERT_BG, border=COLOR_ALERT_BORDER, title_color=COLOR_ALERT_TEXT, font_size=11)
    
    s10.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (60s):\n"
        "Tuy bài báo rất xuất sắc về mặt tư duy, nhóm đã chỉ ra đúng 5 hạn chế cốt tử: "
        "Thứ nhất, bài báo hoàn toàn không có dataset số mở để kiểm chứng. "
        "Thứ hai, nhược điểm lớn nhất: Thuật toán của tác giả bỏ qua yếu tố ngân sách và chi phí triển khai, "
        "dễ khiến doanh nghiệp cạn tiền khi làm việc đắt đỏ trước. "
        "Thứ ba, không có mã nguồn phần mềm tự động hóa. "
        "Thứ tư, chưa chuẩn hóa theo các định dạng máy đọc như NIST OSCAL. "
        "Và thứ năm, thiếu các kiểm chứng thống kê lặp lại để đo lường độ ổn định của kết quả."
    )

    # =========================================================================
    # SLIDE 11: ĐỀ XUẤT HƯỚNG CẢI TIẾN (BIẾN THỂ CHI PHÍ)
    # =========================================================================
    s11 = prs.slides.add_slide(blank_layout)
    them_header(s11, 11, "Đề Xuất Hướng Hoàn Thiện: Biến Thể Tối Ưu Hóa Chi Phí", "Giải pháp của nhóm khắc phục nhược điểm bỏ qua ngân sách của bài báo gốc")
    
    tao_hop_noi_dung(s11, 0.8, 1.5, 11.7, 1.8, "CÔNG THỨC ĐỀ XUẤT CẢI TIẾN (PROPOSED VARIANT)", [
        "Đưa thêm yếu tố Chi phí tài chính (Cost) và Công sức triển khai (Effort) vào mẫu số:",
        "                      Priority_Variant(i) =  ( Severity(i) × Gap(i) )  /  ( Cost(i) + 0.2 × Effort(i) )",
        "• Cost(i) ∈ [1, 5]: Chi phí mua bản quyền, trang thiết bị.",
        "• Effort(i) ∈ [1, 5]: Độ phức tạp kỹ thuật và số ngày công nhân sự.",
        "• Ý nghĩa: Tối ưu hóa Tỷ số Lợi ích / Chi phí (ROI) -> Đưa các 'Quick Wins' (hiệu quả cao, giá rẻ) lên làm trước."
    ], bg=COLOR_FORMULA_BG, border=COLOR_FORMULA_BORDER, title_color=COLOR_ACCENT)
    
    tao_hop_noi_dung(s11, 0.8, 3.5, 5.6, 3.4, "Minh Chứng Chuyển Biến Thực Tế", [
        "• Đối với biện pháp Phân vùng mạng (SC-07):",
        "  - Chi phí cực đắt (4/5), tốn 1 năm triển khai.",
        "  - Baseline: Xếp Hạng 2 -> Biến thể: LÙI XUỐNG HẠNG 4 để làm sau khi đã ổn định.",
        "• Đối với biện pháp Kiểm kê tài sản (CM-08):",
        "  - Chi phí rất rẻ (2/5) nhưng mang lại tầm nhìn toàn diện.",
        "  - Baseline: Xếp Hạng 3 -> Biến thể: ĐẨY LÊN HẠNG 2 làm ngay."
    ])
    
    tao_hop_noi_dung(s11, 6.8, 3.5, 5.7, 3.4, "Ý Nghĩa Thực Tiễn Của Cải Tiến", [
        "• Giúp các doanh nghiệp vừa và nhỏ có thể bắt tay vào làm an ninh mạng ngay với số tiền hạn chế.",
        "• Giảm thiểu rủi ro nhanh nhất trong 3 tháng đầu tiên.",
        "• Tận dụng tối đa nguồn lực trước khi xin thêm ngân sách lớn cho các dự án dài hơi."
    ])
    
    s11.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (50s):\n"
        "Từ 5 hạn chế trên, nhóm đề xuất một hướng cải tiến toán học: Thêm Chi phí và Công sức vào mẫu số. "
        "Công thức mới này đo lường Tỷ số Lợi ích trên Chi phí (ROI). "
        "Nhờ đó, những việc 'ngon - bổ - rẻ' như kiểm kê tài sản hay quét mã nguồn tự động được đẩy lên làm ngay trong tháng đầu. "
        "Còn những việc quá đắt tiền và tốn cả năm trời sẽ được lùi lại giai đoạn sau. "
        "Đây là đóng góp rất thực tiễn, giúp doanh nghiệp an toàn hơn mà không lo bị kiệt quệ tài chính."
    )

    # =========================================================================
    # SLIDE 12: KẾT LUẬN & HỎI ĐÁP (Q&A)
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
    p_main.text = "CẢM ƠN THẦY/CÔ VÀ HỘI ĐỒNG ĐÃ LẮNG NGHE!"
    p_main.font.size = Pt(28)
    p_main.font.bold = True
    p_main.font.color.rgb = COLOR_WHITE
    p_main.space_after = Pt(16)
    
    p_sub = tf12.add_paragraph()
    p_sub.text = (
        "• Nhóm đã hoàn thành trọn vẹn việc phân tích lý thuyết, các giả định và luồng 4 bước của bài báo Q1.\n"
        "• Đã chỉ rõ 5 hạn chế cốt tử và đề xuất mô hình toán học cải tiến theo chi phí triển khai.\n"
        "• Nhóm rất mong nhận được những câu hỏi góp ý và phản biện từ Thầy/Cô!"
    )
    p_sub.font.size = Pt(14)
    p_sub.font.color.rgb = RGBColor(203, 213, 225)
    
    s12.notes_slide.notes_text_frame.text = (
        "LỜI THOẠI THUYẾT TRÌNH (25s):\n"
        "Bài báo cáo giữa kỳ của nhóm em xin được khép lại tại đây. "
        "Nhóm đã hoàn thành việc mổ xẻ tường minh bài toán, các giả định khoa học, luồng xử lý và công thức của bài báo Q1, "
        "đồng thời đề xuất hướng cải tiến chi phí thiết thực. "
        "Em xin chân thành cảm ơn Thầy/Cô và rất mong nhận được những câu hỏi nhận xét ạ!"
    )
    
    # Luu file PowerPoint
    duong_dan_xuat = os.path.join(os.path.dirname(os.path.dirname(__file__)), "bao_cao_tai_lap_bai_bao.pptx")
    prs.save(duong_dan_xuat)
    print(f"[XUAT THANH CONG] File presentation da luu tai: {duong_dan_xuat}")
    return duong_dan_xuat

if __name__ == "__main__":
    tao_slide_bai_bao_chuyen_sau()
