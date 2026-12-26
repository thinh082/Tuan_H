# KẾ HOẠCH XÂY DỰNG BÁO CÁO TIỂU LUẬN CUỐI MÔN (7 CHƯƠNG)

*Đồng thiết kế bởi Antigravity + Codex CLI (`gpt-6.2-sol`, mức suy luận `medium`)*

## 1. Thông tin chung & định dạng chuẩn
* **Trường / Khoa:** Trường Đại học Tài nguyên và Môi trường TP.HCM — Khoa Công nghệ Thông tin
* **Học phần:** An toàn hệ thống thông tin
* **Tên đề tài:** *Ứng dụng Hệ hỗ trợ ra quyết định đánh giá và xếp hạng ưu tiên khả năng chống chịu mạng theo mô hình Cyber Resilience Cube*
* **Sinh viên thực hiện:** Nguyễn Hoàng Tuấn — MSSV: `1150070049` — Lớp: `11TTMT`
* **Giảng viên hướng dẫn:** TS. Phạm Trọng Huỳnh
* **Quy mô dự kiến:** **~24–28 trang A4** *(bắt buộc **≤ 45 trang** — quá 45 trang sẽ không được chấm; quy mô ~26 trang nằm rất an toàn dưới giới hạn)*
* **Ràng buộc văn phong (chống văn mẫu AI):**
  * Viết hoàn toàn tự nhiên như bài làm của sinh viên: câu văn ngắn gọn, trực diện, viết đoạn văn xuôi liền mạch thay vì gạch đầu dòng tràn lan.
  * **Tuyệt đối không dùng** các ký tự đặc trưng AI/Markdown/LaTeX như `=>`, `->`, `-->`, `$$`, `$`, `**`, `###`, icon/emoji, hoặc lạm dụng dấu gạch ngang dài `—`.
  * Tránh các cụm sáo rỗng kiểu AI (*"trong bối cảnh chuyển đổi số mạnh mẽ..."*, *"đóng vai trò then chốt..."*, *"không chỉ... mà còn..."*).
  * Công thức toán trình bày sạch sẽ bằng ký hiệu chuẩn trong Word, không để cú pháp LaTeX thô.
* **Định dạng trình bày (khớp mẫu Khoa CNTT – HCMUNRE):**
  * Khổ giấy A4, font **Times New Roman 13 pt** (tiếng Việt chuẩn, không coding hóa rườm rà), giãn dòng `1,3–1,5`, căn đều 2 bên.
  * Lề trang: Trái `3,0 cm` (hoặc `3,5 cm` nếu đóng gáy), Phải `2,0 cm`, Trên `2,5 cm`, Dưới `2,5–3,0 cm`.
  * Bìa chính (khung viền kép) + Bìa phụ có Logo HCMUNRE ở chính giữa (giống mẫu báo cáo chuẩn của Khoa).
  * Tiêu đề bảng đặt **phía trên** bảng; tiêu đề hình/sơ đồ đặt **phía dưới** hình; đánh số theo chương (`Bảng 3.1`, `Hình 4.1`).
  * Ẩn số trang ở bìa, đánh số La Mã (`i, ii...`) ở phần mở đầu thủ tục, đánh số Ả Rập bắt đầu từ **trang 1** tại Chương 1.
* **Nguồn số liệu thống nhất 100%:** Toàn bộ bảng biểu, công thức và hình minh họa khớp tuyệt đối với [cube-dss-cli](file:///C:/Users/ADMIN/Documents/antigravity/beautiful-faraday/cube-dss-cli) và slide [1150070049_NguyenHoangTuan_11TTMT_BCCK_DoAn.pptx](file:///C:/Users/ADMIN/Documents/antigravity/beautiful-faraday/output/1150070049_NguyenHoangTuan_11TTMT_BCCK_DoAn.pptx).

---

## 2. Kết cấu chi tiết 7 chương & phân bổ số trang (~28 trang)

### Phần đầu thủ tục (~7 trang)
* Trang bìa chính (có khung viền kép & Logo HCMUNRE) — 1 trang
* Trang bìa phụ (không khung viền) — 1 trang
* Lời cảm ơn — 1 trang
* Lời cam đoan *(nêu rõ dữ liệu 8 ô là kịch bản doanh nghiệp giả lập có kiểm soát, trích dẫn nguồn gốc rõ ràng)* — 1 trang
* Mục lục tự động — 1 trang
* Danh mục bảng & Danh mục hình/sơ đồ — 1 trang *(hoặc tách 2 trang nếu cần)*
* Danh mục từ viết tắt *(AHP, CI, CR, RI, NIST, QR... giải thích ngắn bằng tiếng Việt nghiệp vụ)* — 1 trang

### Chương 1: Giới thiệu đề tài (~2 trang)
* **1.1. Bối cảnh và lý do chọn đề tài:** Chuyển dịch từ phòng ngừa cục bộ sang khả năng chống chịu mạng; dẫn chứng sự cố chuỗi cung ứng (SolarWinds, XZ Utils) theo Hilger (2026) để minh họa tính lan truyền.
* **1.2. Bài toán ưu tiên trong điều kiện nguồn lực hạn chế:** Mô hình 64 ô của Hilger chưa có thang chấm điểm cụ thể cho từng ô; tổ chức cần cách chọn lọc ô trọng yếu và xếp hạng ô yếu, nguy hiểm nhất.
* **1.3. Đối tượng, phạm vi và đóng góp của tiểu luận:** Kịch bản doanh nghiệp dịch vụ trực tuyến giả lập, chọn 8/64 ô đại diện, 4 tiêu chí đánh giá, quy trình AHP + tổng điểm có trọng số và chương trình hỗ trợ chạy thử.

### Chương 2: Mục tiêu nghiên cứu (~1 trang)
* **2.1. Mục tiêu tổng quát:** Xây dựng quy trình đánh giá và xếp hạng ưu tiên các ô yếu, nguy hiểm nhất trong mô hình khối chống chịu mạng một cách minh bạch, có cơ sở định lượng.
* **2.2. Mục tiêu cụ thể:**
  1. Chọn lọc 8 ô trọng yếu (đủ 4 giai đoạn) và thiết lập 4 tiêu chí chấm điểm thang 1–5.
  2. Áp dụng phương pháp phân tích thứ bậc AHP để xác định trọng số tiêu chí và kiểm tra độ hợp lý (`CR < 0,10`).
  3. Tính tổng điểm có trọng số để xếp hạng ưu tiên, đối chiếu với phương án trung bình đều và chạy kiểm chứng trên chương trình hỗ trợ.
* **2.3. Câu hỏi nghiên cứu định hướng:** Trọng số đánh giá có nhất quán không? Những ô nào nguy hiểm nhất và thứ hạng thay đổi thế nào khi dùng trọng số? Hệ thống phản hồi ra sao trước đánh giá mâu thuẫn hoặc sai thang điểm?

### Chương 3: Dữ liệu và phương pháp (~6 trang)
* **3.1. Cơ sở lý thuyết mô hình Cyber Resilience Cube (Hilger, 2026):** 3 chiều (`4 giai đoạn × 4 quy mô × 4 lĩnh vực = 64 ô`); giải thích rõ nhãn *"Đối tác"* trong báo cáo là phần cụ thể hóa của miền *Xã hội/Thể chế (Social/Institutional)* trong bài báo gốc, và phân biệt quy mô *Tổ chức* với lĩnh vực *Quản trị tổ chức*.
* **3.2. Kịch bản doanh nghiệp mẫu và lý do chọn 8 ô trọng yếu:** Giải thích lý do chọn 2 ô cho mỗi giai đoạn (`Ô1`–`Ô8`) gắn với dịch vụ cốt lõi, phụ thuộc nhà cung cấp và con người; trình bày đầy đủ 8 ô và bảng 32 điểm đánh giá khớp Slide 7.
* **3.3. Bộ 4 tiêu chí và thang chấm điểm hiện trạng (thang 1–5):** Thuyết minh rõ `C1` (Ảnh hưởng hoạt động cốt lõi), `C2` (Mức độ thiếu hụt hiện tại), `C3` (Nguy cơ lan truyền sự cố), `C4` (Tính khả thi triển khai) kèm bảng mô tả mốc điểm 1 – 3 – 5 (ghi rõ là quy ước minh họa cho kịch bản giả lập).
* **3.4. Phương pháp phân tích thứ bậc AHP và kiểm định nhất quán (`CR < 0,10`):** Trình bày tự nhiên 3 bước (so sánh 6 cặp theo thang Saaty 1–9 → chuẩn hóa cột và trung bình hàng tìm trọng số → tính $\lambda_{\max}$, $CI = (\lambda_{\max}-4)/3$, $RI = 0,90$, $CR = CI/RI$). Giải thích điều kiện bắt buộc `CR < 0,10` và phân biệt rõ thang so sánh cặp (1–9) với thang chấm điểm ô (1–5).
* **3.5. Phương pháp tính tổng điểm có trọng số và phân nhóm ưu tiên:** Cách tính giống điểm có hệ số; 3 mức phân nhóm (`Ưu tiên cao ≥ 4,20`; `Ưu tiên trung bình: 3,60 – < 4,20`; `Theo dõi < 3,60`) và quy tắc xử lý đồng điểm; đối chiếu với phương án trung bình đều (`25%` mỗi tiêu chí).
* **3.6. Quy trình vận hành hệ hỗ trợ và thiết kế kiểm tra:** Sơ đồ 4 bước (có nhánh quay lại khi `CR ≥ 0,10`) và 3 tình huống kiểm tra (đánh giá hợp lý, đánh giá mâu thuẫn, nhập sai thang điểm).

### Chương 4: Kết quả thực nghiệm (~5 trang)
* **4.1. Kết quả so sánh tiêu chí và kiểm định nhất quán AHP:** Ma trận $4 \times 4$, trọng số thu được (`C1 = 46,6%`, `C2 = 27,7%`, `C3 = 16,1%`, `C4 = 9,6%`), $\lambda_{\max} = 4,0310$, $CI = 0,0103$, $RI = 0,90$, **$CR = 0,0115 < 0,10$ (Hợp lệ)**. Trình bày ví dụ giải tay từng bước cho 1 cột chuẩn hóa để người đọc tự kiểm chứng được.
* **4.2. Kết quả tính điểm và xếp hạng 8 ô trọng yếu:** Minh họa phép tính chi tiết của `Ô1` ($5 \times 0,466 + 5 \times 0,277 + 5 \times 0,161 + 2 \times 0,096 \approx 4,712$); bảng đầy đủ 8 ô theo thứ hạng (`#1 Ô1: 4,712`, `#2 Ô5: 4,466`, `#3 Ô3: 4,435`, `#4 Ô8: 4,150`, `#5 Ô7: 4,116`, `#6 Ô2: 3,935`, `#7 Ô4: 3,381`, `#8 Ô6: 3,000`) cùng mức ưu tiên (3 Cao – 3 Trung bình – 2 Theo dõi) và đề xuất xử lý.
* **4.3. Đối chiếu kết quả AHP với phương án tính trung bình đều:** Biểu đồ cột ghép 8 ô; phân tích hiện tượng đồng điểm ở trung bình đều (`Ô1/Ô5 = 4,25`; `Ô3/Ô7/Ô2 = 4,00`) và sự dịch chuyển nổi bật của **`Ô8`** từ vị trí thứ 6 (`3,75`) lên hạng 4 (`4,150`).
* **4.4. Kết quả kiểm tra dữ liệu không hợp lệ trên chương trình hỗ trợ:** Bảng tổng hợp 3 tình huống (`CR = 0,0115` chấp nhận; ma trận mâu thuẫn `CI = 1,5857`, `CR = 1,7619 ≥ 0,10` bị cảnh báo và chặn xếp hạng; nhập giá trị `10` ngoài thang 1/9–9 bị yêu cầu nhập lại) kèm ảnh chụp kết quả chạy thực tế (đã cắt sạch đường dẫn/tên máy cá nhân).

### Chương 5: Thảo luận (~3 trang)
* **5.1. Phân tích nhóm 3 ô ưu tiên cao nhất (`Ô1`, `Ô5`, `Ô3`):** Giải thích vì sao `Ô1` dẫn đầu tuyệt đối (đạt 5 điểm ở cả `C1, C2, C3`), và phân tích tinh tế khoảng cách sít sao `0,031` điểm giữa `Ô5 (4,466)` và `Ô3 (4,435)` (cùng `C1=5, C2=4`, nhưng `Ô5` hơn 2 điểm khả thi bù cho 1 điểm lan truyền) → lưu ý nhà quản lý nên xem cả 3 ô này thuộc cùng nhóm cần hành động ngay.
* **5.2. Vai trò và tác động của trọng số AHP đối với điểm mù hệ sinh thái:** Phân tích trường hợp `Ô8` (`C2=5, C3=5, C4=1`): vì trọng số `C4` chỉ `9,6%` thay vì `25%` ở trung bình đều, điểm khả thi thấp không còn "dìm" một rủi ro đối tác nghiêm trọng xuống cuối bảng.
* **5.3. Chuyển hóa kết quả xếp hạng thành kế hoạch hành động quản trị:** Bảng kế hoạch triển khai đề xuất cho 3 ô đứng đầu và `Ô8` (gồm: *việc làm trước mắt*, *bộ phận chủ trì đề xuất*, *dấu hiệu hoàn thành nghiệp vụ* — ghi rõ đây là gợi ý quản trị minh họa).

### Chương 6: Giới hạn nghiên cứu (~2 trang)
* **6.1. Giới hạn về dữ liệu và phạm vi:** Dữ liệu 8 ô thuộc kịch bản doanh nghiệp mẫu (giả lập có kiểm soát), chưa khảo sát thực địa nhiều doanh nghiệp và mới đại diện 8/64 ô của mô hình gốc.
* **6.2. Giới hạn về mô hình tính điểm:** `CR < 0,10` kiểm tra tính nhất quán nội bộ của đánh giá, không tự chứng minh tính đúng tuyệt đối của điểm khảo sát; mô hình cộng tuyến tính giả định các tiêu chí bù trừ được cho nhau và chưa mô hình hóa tương tác chéo giữa các ô hay chi phí đầu tư cụ thể bằng tiền.
* **6.3. Điều kiện áp dụng và hướng hoàn thiện thực tế:** Cần thu thập bằng chứng vận hành thật, lấy ý kiến nhiều chuyên gia (tổng hợp đánh giá nhóm) và hiệu chỉnh ngưỡng phân nhóm theo từng loại hình doanh nghiệp.

### Chương 7: Kết luận (~1 trang)
* **7.1. Tổng kết kết quả đạt được theo 3 mục tiêu:** Khẳng định đã hoàn thiện trọn vẹn quy trình 8 ô – AHP (`CR = 0,0115`) – bảng xếp hạng ưu tiên – chương trình hỗ trợ chạy kiểm chứng được.
* **7.2. Giá trị ứng dụng và hướng phát triển tiếp theo:** Công cụ đóng vai trò cơ sở trao đổi minh bạch giữa đội kỹ thuật và lãnh đạo; bước tiếp theo là xây dựng giao diện web trực quan và tích hợp đánh giá nhóm.

### Tài liệu tham khảo (~1 trang — chỉ giữ đúng 1 nguồn chính có DOI xuất bản chính thức)
* **Không dùng** `arXiv`, preprint hay website tự do chưa bình duyệt.
* Giữ duy nhất **1 tài liệu nền tảng chính thức** đã xác minh trực tiếp trên Oxford Academic (*Journal of Cybersecurity*, Oxford University Press — tạp chí Q1 có bình duyệt):
  * Hilger, R. P. (2026). From cybersecurity to cyber resilience: a systemic and scalable approach for improving resilience and adaptive capacity. *Journal of Cybersecurity*, 12(1), 1–10. `https://doi.org/10.1093/cybsec/tyag011`

---

## 3. Danh mục Bảng biểu & Hình/Sơ đồ cần tạo

### Danh mục Bảng (9 bảng)
1. **Bảng 3.1:** Cấu trúc 3 chiều của mô hình khối chống chịu mạng (đối chiếu thuật ngữ gốc Hilger 2026 & nhãn tiếng Việt báo cáo).
2. **Bảng 3.2:** Thuyết minh 4 tiêu chí đánh giá và mốc chấm điểm minh họa (1 – 3 – 5).
3. **Bảng 3.3:** Danh mục 8 ô trọng yếu và bảng điểm hiện trạng của doanh nghiệp mẫu (khớp Slide 7).
4. **Bảng 4.1:** Ma trận so sánh cặp 4 tiêu chí theo thang Saaty (khớp Slide 8).
5. **Bảng 4.2:** Trọng số các tiêu chí và kết quả kiểm định nhất quán (`λmax, CI, RI, CR`).
6. **Bảng 4.3:** Bảng xếp hạng ưu tiên 8 ô theo điểm có trọng số, đối chiếu trung bình đều và đề xuất xử lý (khớp Slide 9).
7. **Bảng 4.4:** Tổng hợp kết quả kiểm tra 3 tình huống dữ liệu đầu vào (khớp Slide 11).
8. **Bảng 5.1:** Kế hoạch hành động quản trị đề xuất cho nhóm ô ưu tiên cao và điểm mù đối tác (`Ô1, Ô5, Ô3, Ô8`).

### Danh mục Hình / Sơ đồ (5 hình)
1. **Hình 3.1:** Mô hình *Cyber Resilience Cube* 4×4×4 (trích nguyên gốc Hình 3 của Hilger 2026 kèm trích dẫn nguồn & giấy phép CC BY-NC-ND, có chú giải tiếng Việt bên ngoài).
2. **Hình 3.2:** Sơ đồ quy trình 4 bước của hệ hỗ trợ ra quyết định (có nhánh kiểm tra `CR < 0,10`, nếu không đạt quay lại điều chỉnh bảng so sánh).
3. **Hình 4.1:** Biểu đồ cột ghép so sánh điểm ưu tiên AHP với tính trung bình đều cho 8 ô (vẽ sắc nét độ phân giải cao, dễ phân biệt cả khi in đen trắng).
4. **Hình 4.2:** Ảnh chụp kết quả chạy thực tế lệnh tính AHP và xếp hạng 8 ô trên chương trình hỗ trợ (cắt gọn sạch đường dẫn/tên máy cá nhân).
5. **Hình 4.3:** Ảnh chụp kết quả kiểm tra cảnh báo khi ma trận mâu thuẫn (`CR = 1,7619 ≥ 0,10`) và khi nhập giá trị ngoài thang Saaty (`10`).

---

## 4. Quy trình thực hiện theo 4 giai đoạn
1. **Giai đoạn 1 — Chốt thông tin mẫu bìa & kiểm tra dữ liệu gốc:** Xác nhận tên Khoa (`Khoa Công nghệ Thông tin`), thời điểm nộp (`tháng 12 năm 2026`), khóa học (`2022–2026`) và đồng bộ 100% số liệu từ `cube-dss-cli/dss_cli.py`.
2. **Giai đoạn 2 — Tạo toàn bộ hình ảnh & sơ đồ sắc nét:** Vẽ Hình 3.2 (sơ đồ quy trình), Hình 4.1 (biểu đồ cột ghép 300 DPI), lấy nguyên Hình 3.1 (từ bài báo Hilger), và chụp sạch Hình 4.2–4.3 từ kết quả chạy thật của `dss_cli.py`.
3. **Giai đoạn 3 — Sinh file Word (`.docx`) chuẩn định dạng HCMUNRE:** Dùng Python (`python-docx`) tạo file `.docx` đầy đủ Heading 1/2/3, bảng định dạng chuẩn học thuật (lặp dòng tiêu đề khi ngắt trang), tiêu đề bảng/hình đánh số theo chương, ngắt trang/ngắt mục (Section Break) tách phần đánh số La Mã & số Ả Rập, Mục lục tự động.
4. **Giai đoạn 4 — Rà soát, làm sạch metadata & xuất PDF:** Cập nhật các trường tự động (Mục lục, Danh mục bảng/hình), kiểm tra từng trang tránh bảng bị gãy xấu hoặc lỗi dấu tiếng Việt, làm sạch metadata nội bộ rồi xuất bản `.pdf` hoàn chỉnh.
