from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_THEME_COLOR

out=r'demo_giua_ky/Cyber_Resilience_Cube_tom_luoc_tai_lap.pptx'
prs=Presentation(); prs.slide_width= Inches(13.333); prs.slide_height= Inches(7.5)
BG=RGBColor(9,22,37); PANEL=RGBColor(19,39,57); TEAL=RGBColor(65,219,196); WHITE=RGBColor(240,247,250); MUTED=RGBColor(170,190,202); GOLD=RGBColor(255,190,93); BLUE=RGBColor(79,147,232)

def base(title, kicker=None):
 s=prs.slides.add_slide(prs.slide_layouts[6]); s.background.fill.solid(); s.background.fill.fore_color.rgb=BG
 if kicker: txt(s,.65,.32,8,.3,kicker.upper(),12,TEAL,True)
 txt(s,.65,.72,12, .65,title,30,WHITE,True)
 # thin rule
 shape=s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(.65), Inches(1.48), Inches(12), Inches(.025)); shape.fill.solid(); shape.fill.fore_color.rgb=TEAL; shape.line.fill.background()
 txt(s,.65,7.13,9,.2,'CYBER RESILIENCE CUBE  •  TÓM LƯỢC & TÁI LẬP LÝ THUYẾT',9,MUTED)
 txt(s,12.1,7.08,.55,.25,f'{len(prs.slides):02d}',10,TEAL,True,PP_ALIGN.RIGHT)
 return s

def txt(s,x,y,w,h,text,size=18,color=WHITE,bold=False,align=PP_ALIGN.LEFT):
 sh=s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf=sh.text_frame; tf.clear(); tf.word_wrap=True
 tf.margin_left=Inches(.02); tf.margin_right=Inches(.02); tf.margin_top=Inches(.02); tf.margin_bottom=Inches(.02)
 p=tf.paragraphs[0]; p.text=text; p.alignment=align
 for r in p.runs: r.font.name='Aptos'; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=color
 return sh

def block(s,x,y,w,h,heading,body,accent=TEAL,hs=20,bs=16):
 sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)); sh.fill.solid(); sh.fill.fore_color.rgb=PANEL; sh.line.color.rgb=RGBColor(39,70,88)
 txt(s,x+.22,y+.18,w-.44,.38,heading,hs,accent,True); txt(s,x+.22,y+.65,w-.44,h-.76,body,bs,WHITE)

# 1 cover
s=prs.slides.add_slide(prs.slide_layouts[6]); s.background.fill.solid(); s.background.fill.fore_color.rgb=BG
# editable abstract cube motif
for x,y,c in [(9.1,2.15,TEAL),(10.25,2.8,BLUE),(9.1,3.45,GOLD)]:
 sh=s.shapes.add_shape(MSO_SHAPE.HEXAGON, Inches(x), Inches(y), Inches(1.7), Inches(1.45)); sh.fill.solid(); sh.fill.fore_color.rgb=PANEL; sh.line.color.rgb=c; sh.line.width=Pt(2)
txt(s,.8,.72,6,.35,'TÓM LƯỢC & TÁI LẬP LÝ THUYẾT',13,TEAL,True)
txt(s,.8,1.55,7.9,1.75,'Cyber Resilience\nCube',36,WHITE,True)
txt(s,.82,3.65,7.6,.9,'Một khung nhìn hệ thống để chuẩn bị, ứng phó, phục hồi và thích nghi trước sự cố mạng',21,MUTED)
txt(s,.82,6.55,7,.35,'Dựa trên bài báo của Ryan P. Hilger  |  Journal of Cybersecurity (2026)',12,MUTED)

# 2
s=base('Bài báo đặt ra vấn đề gì?','01 / Bài toán nghiên cứu')
txt(s,.9,1.9,5.5,.5,'Cách tiếp cận thường thấy',22,MUTED,True)
txt(s,.9,2.55,5.35,1.55,'Tập trung bảo vệ hệ thống\nvà ngăn chặn tấn công',28,WHITE,True)
txt(s,6.8,1.9,5.6,.5,'Khoảng trống được nêu',22,TEAL,True)
txt(s,6.8,2.55,5.55,1.8,'Ít chú ý hơn đến phục hồi,\nhọc hỏi và phối hợp giữa\nnhiều bên',27,WHITE,True)
txt(s,.9,5.25,11.4,.8,'Câu hỏi trung tâm: Làm sao tổ chức tiếp tục thực hiện nhiệm vụ khi sự cố vẫn xảy ra?',22,GOLD,True)
txt(s,.9,6.25,11.5,.45,'Tác giả đề xuất một khung chung để nhìn khả năng chống chịu theo nhiều chiều.',16,MUTED)
#3
s=base('Cơ sở và phương pháp của tác giả','02 / Nền tảng nghiên cứu')
block(s,.8,1.9,3.75,3.8,'Khái niệm nền','Khả năng chống chịu gồm bốn năng lực: chuẩn bị, chịu đựng, phục hồi và thích nghi.',TEAL,20,19)
block(s,4.8,1.9,3.75,3.8,'Cách tiếp cận','Kết hợp lý thuyết về khả năng chống chịu, tư duy hệ thống và phân tích tài liệu chính sách.',BLUE,20,19)
block(s,8.8,1.9,3.75,3.8,'Cơ sở phân tích','Nghiên cứu trước đó của tác giả phân tích 49 tài liệu về an ninh mạng và khả năng chống chịu.',GOLD,20,19)
txt(s,.95,6.05,11.5,.55,'Phát hiện dẫn đến mô hình: tài liệu thường nghiêng về kỹ thuật và ứng phó trước mắt; thích nghi dài hạn ít được đề cập.',16,MUTED)
#4
s=base('Mô hình Cyber Resilience Cube','03 / Mô hình đề xuất')
cols=[('THỜI GIAN',['Chuẩn bị','Chịu đựng','Phục hồi','Thích nghi'],TEAL),('QUY MÔ',['Thành phần','Hệ thống','Tổ chức','Hệ sinh thái'],BLUE),('NĂNG LỰC',['Kỹ thuật','Con người','Tổ chức','Xã hội / thể chế'],GOLD)]
for i,(h,items,c) in enumerate(cols):
 x=.85+i*4.15; txt(s,x,2.05,3.7,.45,h,17,c,True)
 for j,it in enumerate(items):
  txt(s,x,2.72+j*.76,3.55,.55,it,23,WHITE,j==0)
txt(s,.9,6.08,11.4,.65,'Ba chiều kết hợp thành 4 × 4 × 4 = 64 giao điểm để tổ chức xác định khoảng trống cần xem xét.',20,TEAL,True)
#5
s=base('Cách đọc và tái lập mô hình','04 / Tái lập Cube')
txt(s,.9,1.92,11.4,.45,'Mỗi giao điểm ghép một giai đoạn + một quy mô + một lĩnh vực năng lực',21,TEAL,True)
block(s,.9,2.65,5.4,2.8,'Ví dụ 1 · Phục hồi / Hệ thống / Kỹ thuật','Có phương án khôi phục dịch vụ sau khi hệ thống ngừng hoạt động?',TEAL,19,19)
block(s,6.85,2.65,5.4,2.8,'Ví dụ 2 · Thích nghi / Tổ chức / Con người','Nhân viên có rút kinh nghiệm và cập nhật cách làm sau sự cố?',GOLD,19,19)
txt(s,.95,5.85,11.2,.65,'Tái lập: dựng lại ba chiều, rồi diễn giải các giao điểm bằng câu hỏi đánh giá dễ hiểu.',18,WHITE)
#6
s=base('Áp dụng lại Cube: sự cố XZ Utils','05 / Ca phân tích trong bài')
txt(s,.9,1.85,11.5,.85,'Mã độc được cài vào thư viện phần mềm nguồn mở được dùng rộng rãi; sự việc được phát hiện khi một kỹ sư kiểm tra hành vi bất thường.',19,WHITE)
items=[('CHUẨN BỊ · HỆ SINH THÁI · KỸ THUẬT','Thiếu kiểm tra chủ động với phần mềm phụ thuộc.'),('CHỊU ĐỰNG · HỆ THỐNG · CON NGƯỜI','Sự cảnh giác cá nhân góp phần phát hiện bất thường.'),('THÍCH NGHI · TỔ CHỨC · TỔ CHỨC','Sự cố đặt ra yêu cầu xem xét lại cách quản lý phần mềm nguồn mở.')]
for i,(h,b) in enumerate(items):
 y=3.0+i*1.02; txt(s,.95,y,5.4,.34,h,14,[TEAL,BLUE,GOLD][i],True); txt(s,6.15,y,6.0,.62,b,17,WHITE)
#7
s=base('Đóng góp chính của bài báo','06 / Kết quả')
block(s,.9,2.0,3.65,3.55,'Lập kế hoạch','Giúp xác định năng lực cần phát triển theo nhiệm vụ và rủi ro.',TEAL,20,19)
block(s,4.85,2.0,3.65,3.55,'Trao đổi','Tạo ngôn ngữ chung cho nhóm kỹ thuật, quản lý và đối tác.',BLUE,20,19)
block(s,8.8,2.0,3.65,3.55,'Tìm khoảng trống','Làm lộ các phần ít được quan tâm như thích nghi và phối hợp hệ sinh thái.',GOLD,20,19)
txt(s,.95,6.0,11.3,.65,'Cube bổ sung góc nhìn cho các khung an ninh hiện có; bài báo chưa đưa ra thang điểm chuẩn cho 64 ô.',17,MUTED)
#8
s=base('Kết luận, giới hạn và phạm vi tái lập','07 / Kết luận')
txt(s,.95,1.95,5.4,.42,'THÔNG ĐIỆP',15,TEAL,True)
txt(s,.95,2.45,5.25,1.6,'Đánh giá cả khả năng chuẩn bị, phục hồi và thay đổi sau sự cố.',25,WHITE,True)
txt(s,6.85,1.95,5.3,.42,'GIỚI HẠN',15,GOLD,True)
txt(s,6.85,2.45,5.4,1.7,'Mô hình cần thêm tiêu chí đo lường và kiểm chứng trong nhiều tổ chức.',23,WHITE,True)
txt(s,.95,5.15,11.4,.35,'Phạm vi tái lập của nhóm',16,TEAL,True)
txt(s,.95,5.62,11.2,.95,'Dựng lại mô hình và diễn giải ca XZ Utils theo bài báo; chưa tái phân tích toàn bộ 49 tài liệu.',20,WHITE)

# notes/citations
for i,sl in enumerate(prs.slides):
 notes=sl.notes_slide.notes_text_frame
 notes.text='Nguồn nội dung: Ryan P. Hilger, “From cybersecurity to cyber resilience: a systemic and scalable approach for improving resilience and adaptive capacity”, Journal of Cybersecurity (2026), https://doi.org/10.1093/cybsec/tyag011. Slide 6 diễn giải ca XZ Utils theo bài báo.'
prs.save(out)
print(out)
