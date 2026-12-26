# KỊCH BẢN LỜI THOẠI THUYẾT TRÌNH BÁO CÁO GIỮA KỲ (12 SLIDE CHUẨN)

> **Tệp PowerPoint chính thức:** [bao_cao_giua_ky_12_slide.pptx](file:///c:/Users/ADMIN/Documents/antigravity/beautiful-faraday/bao_cao_giua_ky_12_slide.pptx)  
> **Đề tài:** Zero Trust maturity assessment cho doanh nghiệp nhỏ giả lập  
> **Sinh viên:** Nguyễn Hoàng Tuấn  •  **MSSV:** 1150070049  •  **GVHD:** ThS Phạm Trọng Huynh  
> **Thời lượng thuyết trình:** ~7 đến 8 phút (Rất vừa vặn, mạch lạc).

---

### PHẦN I: TÁI LẬP PHƯƠNG PHÁP LUẬN BÀI BÁO KHOA HỌC Q1 (Slide 1 - 6)

#### SLIDE 01: TRANG BÌA (NỀN TRẮNG) (30 giây)
* **Nội dung trên slide:** Tiêu đề đề tài, Họ tên sinh viên Nguyễn Hoàng Tuấn, MSSV 1150070049, GVHD ThS Phạm Trọng Huynh.
* **Lời thoại của bạn:**
  > *"Kính chào Thầy và các bạn! Em tên là Nguyễn Hoàng Tuấn, MSSV 1150070049. Hôm nay em xin đại diện nhóm trình bày báo cáo giữa kỳ đề tài: **'Zero Trust maturity assessment cho doanh nghiệp nhỏ giả lập'**, dưới sự hướng dẫn của Thầy ThS Phạm Trọng Huynh. Bài báo cáo của nhóm gồm hai phần chính: Phần đầu phân tích và tái lập phương pháp luận từ bài báo khoa học chuẩn Q1; Phần thứ hai là triển khai mô hình thực nghiệm đánh giá Zero Trust cho doanh nghiệp nhỏ giả lập."*

---

#### SLIDE 02: BỐI CẢNH NGHIÊN CỨU (45 giây)
* **Nội dung trên slide:** 1. Thực trạng an ninh mạng & 2. Bài toán mà bài báo đặt ra.
* **Lời thoại của bạn:**
  > *"Về bối cảnh nghiên cứu: Mục 1 là Thực trạng an ninh mạng cũ chỉ tập trung xây tường ngăn chặn ở cửa, nhưng thực tế kẻ tấn công luôn tìm được cách xâm nhập. Khi lớp vỏ bảo vệ bị chọc thủng, toàn bộ hệ thống sẽ sụp đổ hoàn toàn. Từ đó, Mục 2 là Bài toán mà bài báo đặt ra: Cần chuyển dịch sang tư duy Cyber Resilience, tập trung vào khả năng chịu đòn, duy trì dịch vụ cốt lõi và khôi phục thích ứng ngay cả khi kẻ địch đã lọt vào bên trong."*

---

#### SLIDE 03: CÁC GIẢ ĐỊNH KHOA HỌC CỦA TÁC GIẢ (40 giây)
* **Nội dung trên slide:** 3 giả định: Sự cố là tất yếu, Vòng đời 4 pha, Rủi ro chuỗi cung ứng.
* **Lời thoại của bạn:**
  > *"Phương pháp của bài báo dựa trên 3 giả định khoa học then chốt:  
  > Thứ nhất, chấp nhận sự cố là điều tất yếu sẽ xảy ra trong các hệ thống phức tạp.  
  > Thứ hai, năng lực bảo vệ phải được đo lường qua 4 pha: Lập kế hoạch, Chịu đòn, Khôi phục và Thích ứng.  
  > Thứ ba, rủi ro phụ thuộc dây chuyền từ đối tác bên ngoài cũng nguy hiểm không kém lỗ hổng nội bộ."*

---

#### SLIDE 04: KHUNG CYBER RESILIENCE CUBE 3 CHIỀU (45 giây)
* **Nội dung trên slide:** Khối lập phương 3 chiều: Thời gian (4 pha), Quy mô (Linh kiện đến Chuỗi cung ứng), Lĩnh vực (Kỹ thuật, Con người, Quy trình, Thể chế).
* **Lời thoại của bạn:**
  > *"Ở mô hình cốt lõi của bài báo, tác giả thiết lập khối lập phương 3 chiều: Chiều thời gian gồm 4 pha; Chiều quy mô từ linh kiện đến toàn chuỗi cung ứng; và Chiều lĩnh vực gồm kỹ thuật, quy trình, con người và thể chế. Mô hình này giúp tổ chức nhìn thấy bức tranh phòng thủ toàn diện thay vì chỉ nhìn vào một chiếc tường lửa."*

---

#### SLIDE 05: CÔNG THỨC GAP VÀ LỘ TRÌNH BASELINE (50 giây)
* **Nội dung trên slide:** Công thức Gap, Công thức Điểm ưu tiên Baseline (Severity $\times$ Gap) và Ví dụ số học 4 biện pháp.
* **Lời thoại của bạn:**
  > *"Slide này thể hiện hai công thức toán học cốt lõi của bài báo:  
  > Công thức Gap bằng Mục tiêu trừ Điểm hiện tại.  
  > Và Công thức điểm ưu tiên bằng Mức độ nghiêm trọng nhân với Gap.  
  > Nhìn vào ví dụ số học: Biện pháp Xác thực hai bước cho Admin có điểm ưu tiên cao nhất là 20.0, xếp Hạng 1 bắt buộc phải làm ngay. Trong khi đó, chính sách mật khẩu người dùng đã làm gần xong nên chỉ đạt 3.0 điểm, xếp Hạng 4 để làm sau. Công thức của tác giả phân tách rất rõ ràng thứ tự việc cần làm."*

---

#### SLIDE 06: 5 HẠN CHẾ CỐT TỬ CỦA BÀI BÁO GỐC (50 giây)
* **Nội dung trên slide:** 5 hộp cảnh báo: (1) Không có dữ liệu số; (2) Bỏ qua ràng buộc ngân sách & chi phí; (3) Thiếu mã nguồn tự động; (4) Chưa chuẩn hóa máy đọc; (5) Thiếu kiểm chứng thống kê.
* **Lời thoại của bạn:**
  > *"Từ bài báo gốc, nhóm chỉ ra đúng 5 hạn chế cốt tử:  
  > Một là hoàn toàn không có dữ liệu số mở.  
  > Hai là bỏ qua chi phí ngân sách – đây là điểm yếu lớn nhất vì đẩy dự án triệu đô lên đầu khiến doanh nghiệp nhỏ dễ bị kiệt quệ tài chính.  
  > Ba là không có mã nguồn tự động hóa.  
  > Bốn là chưa chuẩn hóa theo các định dạng máy đọc như NIST OSCAL.  
  > Và năm là thiếu kiểm chứng thống kê lặp lại. Năm hạn chế này chính là cơ sở để nhóm xây dựng đồ án thực tế."*

---

### PHẦN II: TRIỂN KHAI ĐỒ ÁN ZERO TRUST THỰC TẾ (Slide 7 - 12)

#### SLIDE 07: MÔ HÌNH ĐỒ ÁN & NGUỒN DỮ LIỆU THỰC NGHIỆM (GỘP) (50 giây)
* **Nội dung trên slide:** Doanh nghiệp nhỏ giả lập (ít tiền, người mỏng) & Dữ liệu chuẩn NIST OSCAL (SP 800-53 rev 5, SHA-256) cùng 17 mã khảo sát kiểm toán giả lập.
* **Lời thoại của bạn:**
  > *"Bước sang phần đồ án: Nhóm chọn đối tượng là Doanh nghiệp nhỏ giả lập. Doanh nghiệp nhỏ có đặc thù là tiền ít và người mỏng, họ rất cần biết bỏ ít tiền thì làm cái gì trước để an toàn nhất.  
  > Về dữ liệu: Nhóm tích hợp chuẩn quốc tế NIST OSCAL dạng JSON của Viện Tiêu chuẩn Hoa Kỳ với mã băm toàn vẹn SHA-256. Đồng thời nhóm xây dựng bộ khảo sát kiểm toán giả định gồm 17 mã kiểm soát then chốt, đảm bảo an toàn đạo đức tuyệt đối, không can thiệp hay tấn công hệ thống thật ngoài đời."*

---

#### SLIDE 08: ĐÁNH GIÁ NĂM TRỤ CỘT ZERO TRUST (45 giây)
* **Nội dung trên slide:** 5 trụ cột: Định danh, Thiết bị, Mạng, Ứng dụng, Dữ liệu kèm thực trạng doanh nghiệp nhỏ.
* **Lời thoại của bạn:**
  > *"Đồ án phân chia việc đánh giá thành 5 trụ cột Zero Trust kinh điển: Định danh, Thiết bị, Mạng, Ứng dụng và Dữ liệu. Mỗi trụ cột đều phản ánh các tình huống thực tế thường gặp ở doanh nghiệp nhỏ, như nhân viên dùng mật khẩu yếu hay sao lưu dữ liệu mà chưa từng diễn tập khôi phục."*

---

#### SLIDE 09: ĐÓNG GÓP CỦA ĐỒ ÁN: THUẬT TOÁN TỐI ƯU CHI PHÍ (50 giây)
* **Nội dung trên slide:** Công thức đề xuất: $\text{Priority} = \frac{\text{Severity} \times \text{Gap}}{\text{Cost} + 0.2 \times \text{Effort}}$ & Bảng minh chứng chuyển biến thứ hạng.
* **Lời thoại của bạn:**
  > *"Đóng góp lớn nhất của đồ án là đưa Chi phí và Công sức vào mẫu số để đo lường hiệu quả đầu tư. Nhờ đó, những biện pháp hiệu quả cao mà chi phí rẻ như kiểm kê tài sản hay quét mã nguồn tự động được đẩy lên làm ngay trong tháng đầu. Còn những biện pháp quá đắt tiền như phân vùng mạng vi mô sẽ được dời lại giai đoạn sau. Điều này giúp doanh nghiệp nhỏ an toàn hơn mà không lo bị kiệt quệ tài chính."*

---

#### SLIDE 10: THIẾT KẾ & KẾT QUẢ THỰC NGHIỆM ĐỊNH LƯỢNG (GỘP) (50 giây)
* **Nội dung trên slide:** Ma trận 3 đợt chạy (Seed 42, 100, 2026), Vượt qua 6/6 bài kiểm thử tự động (0.029s) & Bảng số liệu thực nghiệm 5 trụ cột ($\sigma = 0.236$, 11.6ms).
* **Lời thoại của bạn:**
  > *"Slide này thể hiện toàn bộ thiết kế và kết quả thực nghiệm: Nhóm thiết kế ma trận 3 lần chạy với hạt giống Seed 42, 100 và 2026, đồng thời hệ thống vượt qua 6/6 bài kiểm thử tự động. Kết quả đo đạc trên bảng cho thấy: Điểm trưởng thành Zero Trust trung bình đạt 2.57 trên thang 5. Độ lệch chuẩn tổng thể chỉ là 0.236, chứng minh phương pháp đo lường rất ổn định và nhất quán. Độ bao phủ dữ liệu đạt 100% và thời gian tính toán chỉ mất 11.6 mili-giây."*

---

#### SLIDE 11: KẾT LUẬN & ĐỊNH HƯỚNG CUỐI KỲ (35 giây)
* **Nội dung trên slide:** Đánh giá kết quả giữa kỳ và 3 định hướng mở rộng cuối kỳ.
* **Lời thoại của bạn:**
  > *"Tổng kết lại, nhóm đã hoàn thành trọn vẹn mục tiêu giữa kỳ: mổ xẻ bài báo lý thuyết, xây dựng thành công khung đánh giá Zero Trust cho doanh nghiệp nhỏ giả lập, đề xuất thuật toán cải tiến chi phí và có kết quả thực nghiệm vững chắc. Trong giai đoạn cuối kỳ, nhóm sẽ mở rộng thêm số lượng kiểm soát và xây dựng giao diện web trực quan."*

---

#### SLIDE 12: LỜI CẢM ƠN & HỎI ĐÁP (20 giây)
* **Nội dung trên slide:** Lời cảm ơn Thầy và Hội đồng, sẵn sàng trả lời phản biện và demo phần mềm.
* **Lời thoại của bạn:**
  > *"Bài báo cáo của em xin được kết thúc tại đây. Em xin chân thành cảm ơn Thầy và các bạn đã chú ý lắng nghe. Em rất mong nhận được những góp ý quý báu từ Thầy và sẵn sàng trả lời câu hỏi cũng như chạy minh họa phần mềm trực tiếp ạ!"*
