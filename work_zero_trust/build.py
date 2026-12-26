from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

src='output/cyber_resilience_9_slides_v3.pptx'
out='output/cyber_resilience_zero_trust_bo_sung.pptx'
p=Presentation(src)
black=RGBColor(22,22,22); grey=RGBColor(102,102,102)

def text(slide, x,y,w,h, value, size=18, bold=False, color=black):
    box=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf=box.text_frame; tf.clear(); tf.word_wrap=True
    tf.margin_left=tf.margin_right=Inches(0.02); tf.margin_top=tf.margin_bottom=Inches(0.02)
    para=tf.paragraphs[0]; para.text=value
    para.font.name='Arial'; para.font.size=Pt(size); para.font.bold=bold; para.font.color.rgb=color
    return box

def slide(title, sections, foot, notes):
    s=p.slides.add_slide(p.slide_layouts[0]); n=len(p.slides)
    text(s,.68,.33,10,.27,'ĐỒ ÁN ZERO TRUST',10.5,True,grey)
    text(s,.68,.85,12,.63,title,29,True)
    line=s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(.7), Inches(1.57), Inches(11.8), Inches(.012))
    line.fill.solid(); line.fill.fore_color.rgb=black; line.line.fill.background()
    for x,y,w,head,body in sections:
        text(s,x,y,w,.34,head,18,True)
        text(s,x,y+.42,w,1.23,body,17)
    text(s,.73,6.4,11.7,.42,foot,11.5,False,grey)
    text(s,.68,7.03,10,.22,'ĐỀ XUẤT CỦA NHÓM  ·  DOANH NGHIỆP GIẢ LẬP',9,False,grey)
    text(s,12.24,7.0,.55,.26,f'{n:02}',10.5,False,grey)
    s.notes_slide.notes_text_frame.text=notes

cisa='CISA Zero Trust Maturity Model v2.0: https://www.cisa.gov/sites/default/files/2023-04/CISA_Zero_Trust_Maturity_Model_Version_2_508c.pdf'
nist='NIST SP 800-207: https://csrc.nist.gov/pubs/sp/800/207/final'
oscal='NIST OSCAL profile: https://pages.nist.gov/OSCAL/learn/concepts/layer/control/profile/'
slide('Từ Cyber Resilience đến đồ án Zero Trust',[(.73,1.92,5.35,'BÀI BÁO CỦA HILGER','Cube giúp nhìn sự cố theo giai đoạn, quy mô và lĩnh vực.'),(6.65,1.92,5.7,'PHẦN NHÓM ĐỀ XUẤT','Xây rubric Zero Trust, chấm bằng chứng và đề xuất lộ trình cho SME giả lập.'),(.73,4.05,11.4,'CÁCH KẾT HỢP','Chọn một khoảng trống Zero Trust, sau đó dùng Cube để hỏi thêm về phục hồi, con người và phối hợp.')], 'Cube là cách phân tích bổ sung. Rubric không có sẵn trong bài báo.',nist)
slide('Năm trụ cột Zero Trust',[(.73,1.89,5.5,'01  IDENTITY','Ai đang yêu cầu truy cập?'),(6.65,1.89,5.5,'02  DEVICE','Thiết bị có được quản lý và đủ an toàn?'),(.73,3.25,5.5,'03  NETWORK','Kết nối đến tài nguyên có được kiểm soát?'),(6.65,3.25,5.5,'04  APPLICATION / WORKLOAD','Ứng dụng và dịch vụ cấp quyền thế nào?'),(.73,4.62,10.5,'05  DATA','Dữ liệu quan trọng được bảo vệ và phục hồi ra sao?')], 'Năm trụ cột tham chiếu CISA. Câu hỏi và cách đánh giá do nhóm đề xuất.',cisa+'\n'+nist)
slide('01  Identity: danh tính và quyền',[(.73,1.9,5.55,'TIÊU CHÍ ĐỀ XUẤT','Tài khoản có chủ sở hữu và vòng đời rõ ràng.\nMFA cho tài khoản quan trọng.\nQuyền theo vai trò và rà soát định kỳ.'),(6.7,1.9,5.5,'BẰNG CHỨNG GIẢ LẬP','Danh sách tài khoản và vai trò.\nChính sách MFA, log đăng nhập.\nBiên bản thu hồi hoặc rà soát quyền.'),(.73,4.35,11.5,'CÂU HỎI KIỂM TRA','Khi nhân viên nghỉ việc, ai khóa tài khoản và mất bao lâu?')], 'Ví dụ tham chiếu kiểm soát: AC-2, IA-2. Ánh xạ cần giải thích theo phạm vi.',cisa+'\n'+oscal)
slide('02  Device: thiết bị truy cập',[(.73,1.9,5.55,'TIÊU CHÍ ĐỀ XUẤT','Kiểm kê thiết bị và người dùng.\nCập nhật, bảo vệ đầu cuối.\nKiểm tra tình trạng trước khi truy cập.'),(6.7,1.9,5.5,'BẰNG CHỨNG GIẢ LẬP','Danh sách laptop và máy chủ.\nBáo cáo bản vá hoặc bảo vệ đầu cuối.\nQuy định xử lý thiết bị không đạt.'),(.73,4.35,11.5,'CÂU HỎI KIỂM TRA','Thiết bị chưa cập nhật có bị hạn chế truy cập dữ liệu quan trọng?')], 'Ví dụ tham chiếu kiểm soát: CM-8, SI-2. Tiêu chí do nhóm chọn.',cisa+'\n'+oscal)
slide('03  Network: kết nối và phân vùng',[(.73,1.9,5.55,'TIÊU CHÍ ĐỀ XUẤT','Phân biệt mạng người dùng và máy chủ.\nHạn chế kết nối theo nhu cầu.\nTheo dõi kết nối và truy cập từ xa.'),(6.7,1.9,5.5,'BẰNG CHỨNG GIẢ LẬP','Sơ đồ mạng và luồng truy cập.\nQuy tắc firewall hoặc VPN.\nNhật ký kết nối và cảnh báo.'),(.73,4.35,11.5,'CÂU HỎI KIỂM TRA','Một máy nhân viên bị nhiễm có thể kết nối trực tiếp đến máy chủ nào?')], 'Ví dụ tham chiếu kiểm soát: SC-7, AC-4. Cần kiểm tra cấu hình thực tế giả lập.',cisa+'\n'+oscal)
slide('04  Application / Workload',[(.73,1.9,5.55,'TIÊU CHÍ ĐỀ XUẤT','Kiểm kê ứng dụng và tài khoản dịch vụ.\nQuyền theo vai trò, tách quyền quản trị.\nVá lỗi và ghi nhận sự kiện ứng dụng.'),(6.7,1.9,5.5,'BẰNG CHỨNG GIẢ LẬP','Danh sách ứng dụng và người phụ trách.\nMa trận quyền, cấu hình đăng nhập.\nNhật ký ứng dụng, báo cáo cập nhật.'),(.73,4.35,11.5,'CÂU HỎI KIỂM TRA','Người dùng thông thường có sửa được dữ liệu ngoài vai trò của mình?')], 'Ví dụ tham chiếu kiểm soát: AC-3, SI-2. Một kiểm soát có thể liên quan nhiều trụ cột.',cisa+'\n'+oscal)
slide('05  Data: dữ liệu và phục hồi',[(.73,1.9,5.55,'TIÊU CHÍ ĐỀ XUẤT','Nhận diện và phân loại dữ liệu.\nGiới hạn quyền, bảo vệ khi truyền và lưu.\nSao lưu và thử khôi phục định kỳ.'),(6.7,1.9,5.5,'BẰNG CHỨNG GIẢ LẬP','Danh mục dữ liệu và mức nhạy cảm.\nDanh sách quyền, cấu hình mã hóa.\nLịch sao lưu và biên bản khôi phục.'),(.73,4.35,11.5,'CÂU HỎI KIỂM TRA','Nếu dữ liệu khách hàng bị mã hóa, bản sao lưu có phục hồi được không?')], 'Ví dụ tham chiếu: AC-3, SC-8, CP-9. Sao lưu bổ sung góc nhìn chống chịu.',cisa+'\n'+oscal)
slide('Baseline: doanh nghiệp và bộ kiểm soát',[(.73,1.88,5.5,'BỐI CẢNH GIẢ LẬP','SME 20 nhân viên, 20 laptop.\nEmail đám mây, ứng dụng bán hàng, dữ liệu khách hàng và một máy chủ nội bộ.'),(6.7,1.88,5.5,'PHẠM VI ĐÁNH GIÁ','Năm trụ cột, mỗi trụ cột 3 tiêu chí.\nThu thập danh mục tài sản, phỏng vấn và bằng chứng cấu hình hoặc nhật ký.'),(.73,4.35,11.5,'NGUỒN KIỂM SOÁT','Chọn các control SP 800-53 từ nội dung OSCAL, tạo profile nhóm và lưu mã control, phiên bản, lý do chọn.')], 'Baseline là đề xuất thiết kế ban đầu, không phải kết quả đã đo.',oscal+'\nhttps://csrc.nist.gov/projects/risk-management/sp800-53-controls')
slide('Baseline: chấm điểm theo bằng chứng',[(.73,1.88,5.5,'THANG ĐIỂM NHÓM ĐỀ XUẤT','0: có bằng chứng chưa triển khai.\n1: triển khai một phần.\n2: triển khai tương đối đầy đủ.\n3: đầy đủ và có kiểm tra định kỳ.'),(6.7,1.88,5.5,'QUY TẮC CHẤM','Mỗi tiêu chí lưu bằng chứng, phạm vi và lý do chấm. Thiếu bằng chứng: ghi “chưa xác định”, không tự gán 0.'),(.73,4.5,11.5,'TỔNG HỢP','Điểm trụ cột = trung bình tiêu chí đã chấm. Công bố thêm số tiêu chí đã chấm / tổng số tiêu chí.')], 'Ví dụ: 2/3 tiêu chí được chấm nghĩa là độ bao phủ bằng chứng 67%.',oscal)
slide('Thực nghiệm: baseline và biến thể',[(.73,1.86,5.55,'A  BASELINE','Tạo bộ dữ liệu giả lập ban đầu: tài sản, câu trả lời phỏng vấn và bằng chứng cho 15 tiêu chí.'),(6.7,1.86,5.55,'B  BIẾN THỂ','Giữ nguyên các đầu vào khác. Bổ sung MFA cho tài khoản quản trị và bằng chứng tương ứng.'),(.73,4.1,11.4,'SO SÁNH VÀ TÁI LẬP','Chấm lại bằng cùng rubric. Hai người chấm độc lập cùng bộ bằng chứng, so sánh điểm từng tiêu chí và ghi lại bất đồng.')], 'Lưu phiên bản profile, rubric, dữ liệu và kết quả. Đây là kiểm tra nhất quán, chưa chứng minh hiệu quả bảo mật.',oscal)
slide('Từ khoảng trống đến roadmap',[(.73,1.86,5.5,'1  GAP ANALYSIS','So điểm hiện tại với mục tiêu nhóm đặt, ví dụ mức 2. Ghi rõ tiêu chí thiếu bằng chứng.'),(6.7,1.86,5.5,'2  ƯU TIÊN','Xét mức ảnh hưởng, tính cấp thiết, chi phí và phụ thuộc. Ví dụ: MFA quản trị trước.'),(.73,4.1,11.4,'3  BỔ SUNG GÓC NHÌN CUBE','Ví dụ dữ liệu bị mã hóa: Recover + Organization + Human. Kiểm tra người chịu trách nhiệm và diễn tập khôi phục.')], 'Ví dụ Cube và roadmap do nhóm đề xuất, dựa trên cách phân tích của Hilger.', 'Hilger (2026), DOI: https://doi.org/10.1093/cybsec/tyag011\n'+cisa)
p.save(out)
print(out, len(p.slides))
