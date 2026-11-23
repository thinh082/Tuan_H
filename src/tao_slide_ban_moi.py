import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR

GOC = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NGUON = os.path.join(GOC, "output", "cyber_resilience_huong_cuoi_ky_cap_nhat.pptx")
DICH = os.path.join(GOC, "output", "cyber_resilience_ban_moi.pptx")
HINH_CUBE = "D:/mon hoc/BaiBao/hinh-3.jpg"

DEN = RGBColor(0x18, 0x18, 0x18)
XAM = RGBColor(0x66, 0x66, 0x66)
XAM_NHAT = RGBColor(0x77, 0x77, 0x77)
VIEN = RGBColor(0xD9, 0xD9, 0xD9)
NEN_NHE = RGBColor(0xF4, 0xF4, 0xF4)


def chu(slide, x, y, w, h, doan, co=17.5, dam=False, mau=DEN, giua=False):
    """doan: chuỗi hoặc danh sách đoạn; mỗi đoạn có thể là (chuỗi, co, dam, mau)."""
    o = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = o.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = Inches(0.03)
    if giua:
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    for i, d in enumerate([doan] if isinstance(doan, (str, tuple)) else doan):
        t, c, b, m = (d, co, dam, mau) if isinstance(d, str) else d
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(6)
        r = p.add_run()
        r.text = t
        r.font.size, r.font.bold, r.font.color.rgb = Pt(c), b, m
    return o


def khung(slide, x, y, w, h, nen=None):
    o = slide.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(h))
    if nen:
        o.fill.solid()
        o.fill.fore_color.rgb = nen
    else:
        o.fill.background()
    o.line.color.rgb = VIEN
    o.line.width = Pt(1)
    o.shadow.inherit = False
    return o


def ke(slide, y, x=0.73, w=11.3):
    o = slide.shapes.add_connector(1, Inches(x), Inches(y), Inches(x + w), Inches(y))
    o.line.color.rgb = VIEN
    o.line.width = Pt(1)


def trang(prs, so, tieu_de, phu_de=None):
    s = prs.slides.add_slide(prs.slide_layouts[5])
    chu(s, 0.68, 0.7, 11.88, 0.7, tieu_de, 29.5, True)
    chu(s, 12.1, 7.0, 0.66, 0.3, f"{so:02d}", 10.5, True, XAM_NHAT)
    if phu_de:
        chu(s, 0.73, 1.45, 11.3, 0.4, phu_de, 16, True, XAM)
    return s


def bang_hang(s, hang, y0=2.05, cao=1.0, rong_nhan=3.3, co_nhan=18, co_mo_ta=17):
    for i, (nhan, mo_ta) in enumerate(hang):
        y = y0 + i * cao
        if i:
            ke(s, y - 0.12)
        chu(s, 0.73, y, rong_nhan, cao - 0.2, nhan, co_nhan, True)
        chu(s, 0.73 + rong_nhan + 0.15, y, 11.3 - rong_nhan - 0.15, cao - 0.2, mo_ta, co_mo_ta)


def xoa_slide_tu(prs, vi_tri):
    ds = prs.slides._sldIdLst
    for sld in list(ds)[vi_tri:]:
        prs.part.drop_rel(sld.rId)
        ds.remove(sld)


def tao():
    prs = Presentation(NGUON)
    xoa_slide_tu(prs, 1)

    # 2. Gộp vấn đề và hai cách nhìn
    s = trang(prs, 2, "Bài báo muốn nói điều gì?")
    chu(s, 0.73, 1.6, 11.3, 0.9,
        "Ngày nay, một sự cố mạng không còn dừng lại ở một chiếc máy. Nó có thể lan sang "
        "hoạt động của cả tổ chức, rồi tới khách hàng và các đối tác liên quan.", 20)
    for x, ten, y_nghia, vi_du in (
        (0.73, "An ninh mạng", "Tập trung ngăn chặn và bảo vệ hệ thống, dữ liệu trước các mối đe dọa.",
         "Ví dụ: xác thực người dùng, phân quyền truy cập, vá lỗi phần mềm."),
        (6.48, "Khả năng chống chịu", "Chấp nhận rằng sự cố vẫn có thể xảy ra, nên phải biết chuẩn bị, "
         "chịu đựng, phục hồi và thích nghi.", "Mục tiêu: giữ cho những chức năng quan trọng vẫn chạy."),
    ):
        khung(s, x, 2.75, 5.55, 2.75)
        chu(s, x + 0.25, 2.9, 5.1, 0.5, ten, 20, True)
        chu(s, x + 0.25, 3.45, 5.1, 2.0, [y_nghia, (vi_du, 16, False, XAM)], 17)
    chu(s, 0.73, 5.85, 11.3, 0.9,
        "Tác giả cho rằng cần chuyển từ chỗ chỉ lo bảo vệ sang chỗ xây dựng khả năng chống chịu, "
        "và đề xuất mô hình Cyber Resilience Cube để hỗ trợ việc đó.", 17, True)

    # 3. Gộp bốn sự cố và bài học chung
    s = trang(prs, 3, "Vì sao phải thay đổi cách nhìn?", "BỐN SỰ CỐ ĐƯỢC BÀI BÁO NHẮC ĐẾN")
    bang_hang(s, [
        ("SolarWinds, 2020", "Bản cập nhật phần mềm bị cài mã độc, ảnh hưởng tới hàng nghìn khách hàng, trong đó có các cơ quan chính phủ."),
        ("Colonial Pipeline, 2021", "Mã độc tống tiền tấn công hệ thống kinh doanh, làm gián đoạn việc cung cấp nhiên liệu ở miền Đông nước Mỹ."),
        ("Storm-0558, 2023", "Hạ tầng xác thực của Microsoft bị lợi dụng để giả mạo mã truy cập và đọc thư điện tử của cơ quan chính phủ."),
        ("XZ Utils, 2024", "Mã độc được cài vào một thư viện nén mã nguồn mở dùng rộng rãi trên Linux."),
    ], y0=2.0, cao=0.95, rong_nhan=3.1, co_mo_ta=16.5)
    khung(s, 0.73, 5.85, 11.3, 0.95, NEN_NHE)
    chu(s, 0.95, 5.9, 10.9, 0.85,
        "Điểm chung theo tác giả: các sự cố đều vượt ra ngoài ranh giới một tổ chức, lợi dụng chính "
        "những thành phần được tin cậy, và cần nhiều bên cùng phối hợp mới khắc phục được.", 16.5, giua=True)

    # 4. Tổng quan Cube
    s = trang(prs, 4, "Cyber Resilience Cube: ba chiều, 64 ô")
    if os.path.exists(HINH_CUBE):
        s.shapes.add_picture(HINH_CUBE, Inches(0.73), Inches(1.65), height=Inches(4.6))
        chu(s, 0.73, 6.3, 4.6, 0.6, "Hình 3 trong bài báo (trang 4)", 12, False, XAM)
    chu(s, 5.75, 1.65, 6.3, 3.2, [
        ("Tác giả xem khả năng chống chịu theo ba câu hỏi:", 18, True, DEN),
        "Khi nào cần năng lực này? Đó là chiều giai đoạn.",
        "Đang xét ở phạm vi nào? Đó là chiều quy mô.",
        "Cần loại năng lực gì? Đó là chiều lĩnh vực.",
        "Mỗi chiều có bốn mức, ghép lại thành 64 ô. Mỗi ô là một chỗ cụ thể để hỏi: "
        "ở đây mình đã làm đủ chưa?",
    ], 17)
    khung(s, 5.75, 5.0, 6.3, 1.5, NEN_NHE)
    chu(s, 5.95, 5.05, 5.9, 1.4,
        "Tác giả nhấn mạnh không cần chấm hết cả 64 ô. Mục đích là chia nhỏ vấn đề để thấy chỗ nào "
        "còn trống và nên đầu tư vào đâu trước.", 15.5, giua=True)
    chu(s, 5.75, 6.6, 6.3, 0.5,
        "Lưu ý: nhãn in trên hình gốc khác phần mô tả bằng chữ. Các slide sau dùng theo phần mô tả ở trang 4 và 5.",
        11, False, XAM)

    # 5–7. Ba chiều theo định nghĩa của tác giả
    s = trang(prs, 5, "Chiều thứ nhất: Giai đoạn", "KHI NÀO CẦN NĂNG LỰC NÀY?")
    bang_hang(s, [
        ("Chuẩn bị", "Lường trước mối đe dọa và xây dựng năng lực từ trước khi sự cố xảy ra, chẳng hạn sao lưu dữ liệu và phân công người xử lý."),
        ("Chống chịu", "Đứng vững khi bị tấn công, để các chức năng quan trọng không bị suy giảm nhiều."),
        ("Phục hồi", "Đưa hoạt động trở lại trạng thái mong muốn, càng nhanh và càng hiệu quả càng tốt."),
        ("Thích nghi", "Rút kinh nghiệm từ sự cố và thay đổi một cách có hệ thống để giảm rủi ro về sau."),
    ])
    chu(s, 0.73, 6.25, 11.3, 0.6,
        "Theo tác giả, các văn bản hiện nay nói nhiều về chuẩn bị và chống chịu, còn thích nghi là giai đoạn ít được quan tâm nhất.",
        15, False, XAM)

    s = trang(prs, 6, "Chiều thứ hai: Quy mô", "ĐANG XEM XÉT Ở PHẠM VI NÀO?")
    bang_hang(s, [
        ("Thành phần", "Một thiết bị, một mô-đun phần mềm hay một dịch vụ nhỏ."),
        ("Hệ thống", "Một hệ thống có ranh giới rõ ràng, như mạng nội bộ của doanh nghiệp, cùng những người trực tiếp vận hành nó."),
        ("Tổ chức", "Đơn vị sở hữu, vận hành hoặc quản lý hệ thống, với chính sách, quy trình và bộ máy lãnh đạo riêng."),
        ("Hệ sinh thái", "Mạng lưới rộng hơn gồm đối tác, nhà cung cấp, cơ quan quản lý và người dùng phụ thuộc lẫn nhau."),
    ])
    chu(s, 0.73, 6.25, 11.3, 0.6,
        "Theo tác giả, quy mô hệ sinh thái là phần ít được các văn bản hướng dẫn đề cập nhất.",
        15, False, XAM)

    s = trang(prs, 7, "Chiều thứ ba: Lĩnh vực năng lực", "CẦN LOẠI NĂNG LỰC GÌ?")
    bang_hang(s, [
        ("Kỹ thuật", "Các biện pháp bảo mật, hạ tầng dự phòng và gia cố hệ thống."),
        ("Con người", "Kỹ năng, đào tạo và khả năng ra quyết định khi đang chịu áp lực."),
        ("Tổ chức", "Cách quản trị, phân bổ ngân sách và kế hoạch duy trì hoạt động."),
        ("Xã hội và thể chế", "Quan hệ tin cậy, khung pháp lý và những chuẩn mực chung giữa các bên."),
    ])
    chu(s, 0.73, 6.25, 11.3, 0.6,
        "Theo tác giả, phần lớn văn bản nghiêng hẳn về kỹ thuật, còn con người và xã hội, thể chế ít được đi sâu.",
        15, False, XAM)

    # 8. Gộp hai tình huống tác giả phân tích
    s = trang(prs, 8, "Tác giả áp dụng Cube vào hai sự cố", "THEO PHÂN TÍCH CỦA TÁC GIẢ, TRANG 6. MỖI Ô GHI THEO THỨ TỰ GIAI ĐOẠN, QUY MÔ, LĨNH VỰC")
    for x, ten, cac_o, nhan_xet in (
        (0.73, "Storm-0558 (2023)", [
            ("Chống chịu, thành phần, kỹ thuật", "Hạ tầng xác thực then chốt bị hỏng."),
            ("Phục hồi, tổ chức, con người", "Các cơ quan phải phối hợp với Microsoft để thay thông tin xác thực và lấy lại lòng tin."),
            ("Thích nghi, hệ sinh thái, xã hội và thể chế", "Lộ ra rủi ro khi quá phụ thuộc vào một nhà cung cấp đám mây, dẫn tới đòi hỏi minh bạch hơn."),
         ], "Nhận xét: việc khắc phục chủ yếu là sửa kỹ thuật, còn thay đổi ở tầm hệ sinh thái vẫn còn yếu."),
        (6.48, "XZ Utils (2024)", [
            ("Chuẩn bị, hệ sinh thái, kỹ thuật", "Thiếu biện pháp chủ động để kiểm tra các thư viện phụ thuộc."),
            ("Chống chịu, hệ thống, con người", "Mã độc bị phát hiện nhờ một cá nhân tình cờ để ý khi gỡ lỗi, chứ không nhờ cơ chế có sẵn."),
            ("Thích nghi, tổ chức, tổ chức", "Nhiều cơ quan rà soát lại cách quản lý phần mềm mã nguồn mở."),
         ], "Nhận xét: cần chuẩn bị và thích nghi tốt hơn trong việc bảo đảm phần mềm mã nguồn mở."),
    ):
        khung(s, x, 1.95, 5.55, 5.0)
        chu(s, x + 0.25, 2.05, 5.1, 0.45, ten, 19, True)
        y = 2.6
        for o, mo_ta in cac_o:
            chu(s, x + 0.25, y, 5.1, 1.0, [(o, 13.5, True, XAM), (mo_ta, 14.5, False, DEN)])
            y += 1.0
        chu(s, x + 0.25, 5.75, 5.1, 1.1, nhan_xet, 14, True)

    # 9. Cầu nối: giới hạn của bài báo
    s = trang(prs, 9, "Bài báo dừng lại ở đâu?", "ĐIỀU TÁC GIẢ ĐÃ LÀM VÀ CHƯA LÀM")
    bang_hang(s, [
        ("Đã có", "Một khung ba chiều để chia khả năng chống chịu thành 64 ô, cùng vài câu hỏi mẫu và ví dụ cách ưu tiên."),
        ("Chưa có", "Tác giả nói rõ bài báo không đưa ra tiêu chí đánh giá cho từng ô trong 64 ô, và một chuẩn chung cũng khó hợp với mọi tổ chức."),
        ("Tác giả gợi ý", "Hướng nghiên cứu tiếp theo gồm xây dựng chỉ số đo cho các ô quan trọng, và làm công cụ hỗ trợ ra quyết định dựa trên Cube."),
    ], y0=2.1, cao=1.25)
    khung(s, 0.73, 5.95, 11.3, 0.85, NEN_NHE)
    chu(s, 0.95, 6.0, 10.9, 0.75,
        "Đây chính là chỗ nhóm muốn phát triển tiếp ở cuối kỳ.", 17, True, giua=True)

    # 10. Hướng cuối kỳ
    s = trang(prs, 10, "Hướng cuối kỳ: Cube kết hợp Hệ hỗ trợ ra quyết định",
              "PHẦN NÀY DO NHÓM ĐỀ XUẤT, CHƯA CÓ TRONG BÀI BÁO")
    chu(s, 0.73, 1.95, 11.3, 0.8,
        "Cube giúp thấy năng lực nào còn thiếu. Hệ hỗ trợ ra quyết định giúp trả lời câu hỏi tiếp theo: "
        "trong những việc còn thiếu, việc nào nên làm trước?", 18)
    for i, (ten, mo_ta) in enumerate((
        ("Bộ câu hỏi", "Mỗi câu hỏi được gắn sẵn với một ô của Cube."),
        ("Người dùng trả lời", "Chọn đáp án phù hợp với tình hình đơn vị mình."),
        ("Đánh giá", "Xem mỗi ô đang thiếu nhiều hay ít, và quan trọng đến mức nào."),
        ("Xếp hạng và gợi ý", "Sắp các việc theo thứ tự nên làm, kèm hướng xử lý."),
    )):
        x = 0.73 + i * 2.87
        khung(s, x, 3.1, 2.7, 2.6)
        chu(s, x + 0.2, 3.2, 2.3, 0.5, f"Bước {i + 1}", 14, True, XAM)
        chu(s, x + 0.2, 3.65, 2.3, 0.6, ten, 17, True)
        chu(s, x + 0.2, 4.3, 2.3, 1.35, mo_ta, 15)
    chu(s, 0.73, 6.0, 11.3, 0.8,
        "Mục tiêu là giúp người đánh giá biết nên cải thiện chỗ nào trước, chứ không thay thế quyết định của họ.",
        15.5, False, XAM)

    # 11. Ví dụ một câu hỏi
    s = trang(prs, 11, "Ví dụ: từ một câu hỏi đến một gợi ý",
              "Ô ĐANG XÉT: GIAI ĐOẠN PHỤC HỒI, QUY MÔ HỆ THỐNG, LĨNH VỰC KỸ THUẬT")
    bang_hang(s, [
        ("Câu hỏi", "Đơn vị đã từng thử khôi phục hệ thống từ bản sao lưu hay chưa?"),
        ("Người dùng chọn", "Chưa từng thử. Hệ thống ghi nhận đây là một chỗ còn thiếu."),
        ("Gợi ý", "Lập quy trình khôi phục và tổ chức diễn tập khôi phục định kỳ."),
    ], y0=2.1, cao=1.1)
    khung(s, 0.73, 5.6, 11.3, 1.2, NEN_NHE)
    chu(s, 0.95, 5.65, 10.9, 1.1,
        "Câu hỏi này được nhóm cụ thể hóa từ câu hỏi mẫu của tác giả ở trang 5: dịch vụ cốt lõi đã có cơ chế "
        "chuyển dự phòng và quy trình phục hồi được kiểm thử hay chưa?", 15, giua=True)

    # 12. Xếp hạng nhiều việc
    s = trang(prs, 12, "Khi có nhiều việc, làm việc nào trước?",
              "VÍ DỤ MINH HỌA VỚI TÌNH HUỐNG GIẢ ĐỊNH. Ô GHI THEO THỨ TỰ GIAI ĐOẠN, QUY MÔ, LĨNH VỰC")
    cot = (0.73, 4.4, 7.2, 8.6, 10.7)
    rong = (3.6, 2.7, 1.3, 2.0, 1.33)
    tieu_de = ("Việc cần làm", "Thuộc ô", "Mức thiếu", "Mức quan trọng", "Thứ tự")
    for x, w, t in zip(cot, rong, tieu_de):
        chu(s, x, 1.95, w, 0.5, t, 14, True, XAM)
    ke(s, 2.45)
    hang = (
        ("Diễn tập khôi phục từ bản sao lưu", "Phục hồi, hệ thống, kỹ thuật", "Nhiều", "Rất cao", "1"),
        ("Thống nhất với nhà cung cấp cách báo tin khi có sự cố", "Chống chịu, hệ sinh thái, xã hội và thể chế", "Nhiều", "Cao", "2"),
        ("Tập huấn nhân viên nhận diện thư lừa đảo", "Chuẩn bị, tổ chức, con người", "Vừa", "Cao", "3"),
        ("Họp rút kinh nghiệm sau mỗi sự cố", "Thích nghi, tổ chức, tổ chức", "Ít", "Vừa", "4"),
    )
    for i, h in enumerate(hang):
        y = 2.6 + i * 0.82
        for x, w, t in zip(cot, rong, h):
            chu(s, x, y, w, 0.75, t, 14.5, x == cot[-1] or x == cot[0])
        ke(s, y + 0.75)
    chu(s, 0.73, 5.95, 11.3, 1.0, [
        "Nguyên tắc: ô nào vừa thiếu nhiều vừa quan trọng thì làm trước. Hai việc cùng thiếu nhiều thì việc ảnh hưởng lớn hơn đứng trên.",
        ("Cách tính và trọng số do nhóm tự xây dựng, sẽ kiểm thử và xin ý kiến chuyên gia.", 13.5, False, XAM),
    ], 15)

    prs.save(DICH)
    print("Da luu:", DICH, "-", len(prs.slides), "slide")


if __name__ == "__main__":
    tao()
