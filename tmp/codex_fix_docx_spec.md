Sửa file `C:\Users\ADMIN\Documents\antigravity\beautiful-faraday\src\build_bao_cao_tieu_luan_docx.py` và chạy lại để tạo file Word mới `C:\Users\ADMIN\Documents\antigravity\beautiful-faraday\output\1150070049_NguyenHoangTuan_11TTMT_BaoCaoTieuLuan.docx` theo đúng 2 yêu cầu mới từ người dùng:

1. **KHÔNG dùng table ở trang bìa chính và trang bìa phụ (`add_cover_content`):**
   - Hiện tại khối thông tin (`Giảng viên hướng dẫn`, `Sinh viên thực hiện`, `Mã số sinh viên`, `Lớp`, `Khóa`) đang dùng `doc.add_table(rows=5, cols=2)` nên mở trên ONLYOFFICE hiện khung lưới table rất xấu.
   - Bỏ hoàn toàn `info_tbl` trong `add_cover_content(doc)` và thay bằng 5 đoạn văn thường (`add_paragraph`) dùng tab stop căn trái (ví dụ `left_indent = Cm(2.4)` và `tab_stops.add_tab_stop(Cm(7.8), WD_TAB_ALIGNMENT.LEFT)`) để cột nhãn in đậm và cột giá trị thẳng hàng nhau mà không có bất kỳ table nào trên trang bìa/bìa phụ.
   - Tương tự, kiểm tra `setup_running_header_footer`: thay bảng không viền trong header/footer bằng 1 đoạn văn dùng right-aligned tab stop tại `Cm(16.0)` kèm viền dưới/trên đoạn văn (`w:pBdr`) để mở trên ONLYOFFICE cũng không hiện đường lưới table mờ ở đầu/chân trang.

2. **Chuẩn hóa cỡ chữ toàn báo cáo: bé nhất là `13pt`, cao nhất là `14pt` (tiêu đề chương):**
   - Tất cả cỡ chữ nội dung trong báo cáo (trang bìa, bìa phụ, tóm tắt, lời cảm ơn, lời cam đoan, mục lục, danh mục bảng, danh mục hình, danh mục từ viết tắt, đoạn văn chính, công thức, chú thích bảng/hình, nội dung ô trong toàn bộ các bảng) **bé nhất là `13pt` và cao nhất là `14pt`**:
     - `14pt` (in đậm): Tiêu đề chương (`CHƯƠNG 1` đến `CHƯƠNG 7`, `TÀI LIỆU THAM KHẢO`), tiêu đề lớn trang thủ tục đầu (`LỜI CẢM ƠN`, `LỜI CAM ĐOAN`, `TÓM TẮT TIỂU LUẬN`, `MỤC LỤC`, `DANH MỤC BẢNG`, `DANH MỤC HÌNH`, `DANH MỤC TỪ VIẾT TẮT`) và tiêu đề chính trên bìa/bìa phụ (`TRƯỜNG...`, `KHOA...`, `BÁO CÁO TIỂU LUẬN CUỐI KỲ`, `HỌC PHẦN...`, tên đề tài). Không còn bất kỳ chỗ nào dùng `14.5pt`, `15pt`, `15.5pt`, hay `16pt`.
     - `13pt`: Toàn bộ văn bản chính, `Heading 2` (`13pt` in đậm), thông tin trên bìa/bìa phụ, mục lục, danh mục bảng/hình, chú thích bảng/hình, chữ trong các bảng dữ liệu. Không còn cỡ chữ `10.2pt`, `10.5pt`, `11pt`, `11.5pt`, `12pt`, `12.5pt` trong thân bài và bảng.
     - (Riêng header/footer nếu để `13pt` bị xuống dòng thì rút gọn chữ header thành `"Tiểu luận ATHTTT"` và `"GVHD: TS. Phạm Trọng Huỳnh"` để vừa 1 dòng ở `13pt` hoặc giữ gọn không tràn.)
   - **Ràng buộc cứng về tổng số trang:** Khi nâng bảng và danh mục lên `13pt`, số trang sẽ tăng mạnh. BẮT BUỘC giữ tổng số trang toàn tệp **từ 40 đến 44 trang (tuyệt đối không vượt quá 45 trang — thầy không chấm nếu quá 45 trang)**.
   - Nếu tăng cỡ chữ lên `13pt` làm vượt quá 45 trang, hãy tối ưu bố cục gọn hợp lý: giảm `cell_pad` bảng xuống `25–35`, `line_spacing` trong bảng xuống `1.05`, giảm nhẹ `space_after` đoạn văn (`4–5pt`) và `line_spacing` thân bài (`1.25–1.30`), thu gọn kích thước ảnh minh họa vừa mắt (`13.5–14.8 cm`), hoặc rút gọn nhẹ câu chữ dài ở các bảng/đoạn trùng ý nhưng **giữ nguyên đủ 7 chương, đủ số liệu AHP (`CR = 0,0115`, `CR lỗi = 1,7619`, top 3 `Ô1/Ô5/Ô3`, dịch chuyển `Ô8`), các bảng hình chính và duy nhất 1 tài liệu tham khảo DOI `10.1093/cybsec/tyag011`**.

3. **Kiểm định và xử lý khóa file:**
   - Giữ sạch tuyệt đối văn phong tiếng Việt nghiệp vụ (0 từ coding, 0 ký tự `=>`, `->`, `$$`, `—`, `**`, 0 văn mẫu AI), sạch metadata XML (`core.xml`, `app.xml`).
   - Chạy `python C:\Users\ADMIN\Documents\antigravity\beautiful-faraday\src\build_bao_cao_tieu_luan_docx.py`.
   - Lưu ý: Người dùng có thể đang mở file `1150070049_NguyenHoangTuan_11TTMT_BaoCaoTieuLuan.docx` trong ONLYOFFICE nên ghi đè trực tiếp có thể gặp `PermissionError`. Nếu gặp `PermissionError`, hãy lưu thêm bản xuất ra `C:\Users\ADMIN\Documents\antigravity\beautiful-faraday\output\1150070049_NguyenHoangTuan_11TTMT_BaoCaoTieuLuan_13_14pt.docx` để kiểm định và báo rõ tên file cho điều phối viên.
   - Chạy kiểm tra tự động: kiểm tra mọi `run.font.size` trong toàn bộ đoạn văn và bảng của tệp `.docx` đầu ra đều nằm trong `[13pt, 14pt]`, xác nhận trang bìa/bìa phụ có `0` table, chạy `python C:\Users\ADMIN\Documents\antigravity\beautiful-faraday\tmp\audit_docx.py` (nếu lưu file mới thì chạy kiểm tra tương đương trên file mới), ước lượng/xác nhận số trang <= 45 và báo cáo kết quả chi tiết.

Placement: this machine (local), the user named it.
