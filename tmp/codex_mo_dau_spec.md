Cập nhật thêm một yêu cầu mới từ người dùng trên `C:\Users\ADMIN\Documents\antigravity\beautiful-faraday\src\build_bao_cao_tieu_luan_docx.py` và chạy lại để cập nhật tệp Word `C:\Users\ADMIN\Documents\antigravity\beautiful-faraday\output\1150070049_NguyenHoangTuan_11TTMT_BaoCaoTieuLuan.docx`:

1. **Thêm phần `MỞ ĐẦU` làm trang `1` của phần đánh số (giống đúng mẫu báo cáo HCMUNRE):**
   - Trong phần thủ tục đầu (Section 2, không đánh số trang): chuyển nội dung trang `TÓM TẮT TIỂU LUẬN` (và lược bỏ trang Tóm tắt riêng để phần thủ tục đầu có đúng **8 trang chẵn**: 1 Bìa chính, 2 Bìa phụ, 3 Lời cảm ơn, 4 Lời cam đoan, 5 Mục lục, 6 Danh mục bảng, 7 Danh mục hình, 8 Danh mục từ viết tắt — giúp loại bỏ hoàn toàn trang trắng phát sinh trước Section 3!).
   - Bắt đầu Section 3 (đánh số trang từ `1`, có đầu trang và chân trang) bằng mục **`MỞ ĐẦU`** (style `Heading 1`, cỡ chữ `14pt` in đậm, căn giữa, `page_break=False`), nội dung khoảng 1 trang trình bày gọn gàng: đặt vấn đề thực tế, mục tiêu và phạm vi bài tiểu luận, cách tiếp cận cốt lõi (mô hình Cyber Resilience Cube + AHP + xếp hạng 8 ô) và tóm tắt cấu trúc 7 chương.
   - Sau `MỞ ĐẦU`, **`CHƯƠNG 1: GIỚI THIỆU ĐỀ TÀI`** bắt đầu sang trang mới (`page_break=True`, tức bắt đầu từ trang `2` hoặc `3`), giữ nguyên đủ 7 chương và `TÀI LIỆU THAM KHẢO`.
   - Trong **`MỤC LỤC`**, dòng đầu tiên phải là **`MỞ ĐẦU ........................................................ 1`**, tiếp theo mới tới `CHƯƠNG 1: GIỚI THIỆU ĐỀ TÀI` (với số trang mới tương ứng) đến hết `TÀI LIỆU THAM KHẢO`.

2. **Giữ nguyên toàn bộ các chuẩn đã đạt ở bước trước:**
   - **0 bảng** ở Bìa chính, Bìa phụ và đầu/chân trang.
   - Toàn bộ cỡ chữ trong tệp nằm đúng trong **`13pt` – `14pt`** (bé nhất `13pt`, cao nhất `14pt` cho tiêu đề chương/Mở đầu/tiêu đề lớn).
   - **0 trang trắng thừa** giữa `DANH MỤC TỪ VIẾT TẮT` và `MỞ ĐẦU`.
   - Tổng số trang thực tế sau kết xuất ONLYOFFICE **≤ 45 trang** (có thể giảm nhẹ quanh 38–41 trang đều được, người dùng đã duyệt).
   - Cập nhật lại chính xác 100% số trang cho toàn bộ các dòng trong **Mục lục**, **Danh mục bảng** và **Danh mục hình** theo đúng kết xuất thực tế ONLYOFFICE.
   - Văn phong tiếng Việt nghiệp vụ tự nhiên (0 từ coding, 0 ký tự `=>`/`->`/`$$`/`—`/`**`, 0 cụm văn mẫu AI), sạch metadata XML, giữ duy nhất 1 tài liệu tham khảo DOI `10.1093/cybsec/tyag011`.

3. **Kiểm chứng và báo cáo:**
   - Chạy tạo file Word, kiểm tra kết xuất thực tế (tổng số trang, xác nhận `MỞ ĐẦU` ở trang đánh số `1`, không có trang trắng giữa phần thủ tục đầu và `MỞ ĐẦU`, 100% run trong `13–14pt`, 0 lỗi audit) và báo cáo lại kết quả.

Placement: this machine (local), the user named it.
