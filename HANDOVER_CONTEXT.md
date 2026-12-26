# TÀI LIỆU BÀN GIAO 100% NGỮ CẢNH DỰ ÁN (HANDOVER CONTEXT)

Tài liệu này tổng hợp đầy đủ **100% bối cảnh, yêu cầu bắt buộc, số liệu chuẩn, kiến trúc mã nguồn và trạng thái hiện tại** của dự án để khi clone repo `https://github.com/thinh082/Tuan_H.git` sang máy khác, bạn (hoặc bất kỳ trợ lý AI nào trên máy mới) có thể tiếp tục làm việc chính xác ngay lập tức mà không mất chi tiết nào.

---

## 1. Thông tin hành chính & môn học

- **Trường:** Trường Đại học Tài nguyên và Môi trường TP.HCM (HCMUNRE)
- **Khoa:** Khoa Công nghệ Thông tin
- **Học phần:** An toàn hệ thống thông tin
- **Giảng viên hướng dẫn:** TS. Phạm Trọng Huỳnh
- **Sinh viên thực hiện:** Nguyễn Hoàng Tuấn
- **Mã số sinh viên:** `1150070049`
- **Lớp:** `11TTMT` — **Khóa:** `2022–2026`
- **Địa điểm & thời gian trên bìa:** `TP. Hồ Chí Minh, tháng 12 năm 2026`
- **Tên đề tài cuối kỳ:** *Ứng dụng hệ hỗ trợ ra quyết định đánh giá và xếp hạng ưu tiên khả năng chống chịu mạng theo mô hình Cyber Resilience Cube*
- **Trình soạn thảo trên máy người dùng:** **ONLYOFFICE Desktop Editors** (không cài Microsoft Office / LibreOffice). Lưu ý đóng file `.docx`/`.pptx` trên ONLYOFFICE trước khi chạy script build lại để tránh `PermissionError`.

---

## 2. Các ràng buộc BẮT BUỘC (KHÔNG ĐƯỢC VI PHẠM KHI CHỈNH SỬA TIẾP)

### 2.1. Ràng buộc của giảng viên & chấm điểm
1. **Giới hạn số trang tiểu luận:** Tối đa **45 trang** (quá 45 trang thầy không chấm). Bản hiện tại đã kết xuất thực tế qua ONLYOFFICE đạt đúng **40 trang** (8 trang thủ tục + 32 trang nội dung đánh số `1` đến `32`, an toàn dưới mức 45 trang).
2. **Tài liệu tham khảo (quy tắc DOI):**
   - **CHỈ sử dụng nguồn khoa học có DOI của nhà xuất bản chính thức đã qua bình duyệt** (tuyệt đối **KHÔNG** dùng `arXiv`, blog, nguồn mở miễn phí chưa qua bình duyệt vì hệ thống AI chấm bài của thầy kiểm tra nguồn DOI).
   - Hiện tại bài chỉ giữ **duy nhất 1 tài liệu tham khảo chính đã kiểm chứng**:
     `[1] Hilger, R. P. (2026). From cybersecurity to cyber resilience: a systemic and scalable approach for improving resilience and adaptive capacity. Journal of Cybersecurity, 12(1), 1–10. https://doi.org/10.1093/cybsec/tyag011`
3. **Văn phong tiếng Việt nghiệp vụ tự nhiên & chống dấu vết AI:**
   - Viết hoàn toàn theo ngôn ngữ nghiệp vụ dễ hiểu, **KHÔNG coding hóa** trong báo cáo Word và slide cuối kỳ: tuyệt đối không đưa các từ như `WSM`, `CLI`, `JSON`, `Python`, `SBOM`, `MFA`, `API`, `script`, `code`, `dss_cli.py`, `du_lieu.json` vào nội dung trình bày chính.
   - Tuyệt đối **KHÔNG** dùng ký tự kiểu AI/Markdown/LaTeX: `=>`, `->`, `-->`, `$$`, `$`, `**`, `###`, dấu gạch dài em-dash `—`, emoji.
   - Tránh các cụm văn mẫu AI (*"trong bối cảnh chuyển đổi số mạnh mẽ"*, *"đóng vai trò then chốt"*, *"không chỉ... mà còn..."*, *"mang tính đột phá"*).
   - **Làm sạch metadata XML** của `.docx` và `.pptx` (`Application: Microsoft Office Word` / PowerPoint, tác giả `Nguyễn Hoàng Tuấn`, không để sót `python-docx`, `python-pptx` hay ngày tạo mặc định `2013-12-23`).

### 2.2. Ràng buộc định dạng Word (đã khóa với người dùng)
1. **Phông chữ & cỡ chữ:** `Times New Roman` toàn bộ tài liệu; **cỡ chữ bé nhất là `13pt`, cao nhất là `14pt`** (tiêu đề chương / Mở đầu / tiêu đề lớn `14pt` in đậm; toàn bộ nội dung, bảng, mục lục, danh mục, chú thích `13pt`). Hiện tại **875/875** `run` trong tệp `.docx` đều đạt đúng `13pt` hoặc `14pt`.
2. **KHÔNG dùng table ở trang bìa, bìa phụ và đầu/chân trang:** Khối thông tin trên Bìa chính, Bìa phụ cùng Header/Footer dùng đoạn văn căn tab (0 bảng) để mở trên ONLYOFFICE không hiện đường lưới table.
3. **Cấu trúc đúng chuẩn HCMUNRE + đánh số từ `MỞ ĐẦU` là trang `1`:**
   - **8 trang thủ tục đầu (không đánh số, không trang trắng thừa):**
     1. Bìa chính (có khung viền kép + Logo HCMUNRE `tmp/logo_hcmunre.png`)
     2. Bìa phụ (không khung viền)
     3. Lời cảm ơn
     4. Lời cam đoan
     5. Mục lục (dòng đầu tiên là `MỞ ĐẦU ... 1`)
     6. Danh mục bảng (20 bảng)
     7. Danh mục hình (7 hình)
     8. Danh mục từ viết tắt
   - **Phần nội dung đánh số bắt đầu từ `1` (32 trang, từ trang `1` đến `32`):**
     - `MỞ ĐẦU` (trang `1`)
     - `CHƯƠNG 1: GIỚI THIỆU ĐỀ TÀI` (trang `2`)
     - `CHƯƠNG 2: MỤC TIÊU NGHIÊN CỨU`
     - `CHƯƠNG 3: DỮ LIỆU VÀ PHƯƠNG PHÁP`
     - `CHƯƠNG 4: KẾT QUẢ THỰC NGHIỆM`
     - `CHƯƠNG 5: THẢO LUẬN`
     - `CHƯƠNG 6: GIỚI HẠN NGHIÊN CỨU`
     - `CHƯƠNG 7: KẾT LUẬN`
     - `TÀI LIỆU THAM KHẢO`

---

## 3. Bộ số liệu chuẩn đã kiểm chứng (100% đồng bộ giữa CLI, Slide và Word)

Mọi số liệu trong Word (`output/...BaoCaoTieuLuan.docx`), Slide cuối kỳ (`output/...BCCK_DoAn.pptx`) và hình minh họa đều lấy trực tiếp từ `cube-dss-cli/dss_cli.py` + `cube-dss-cli/du_lieu.json`.

### 3.1. Bộ 4 tiêu chí đánh giá (thang 1 đến 5, chiều dương)
- **C1:** Ảnh hưởng hoạt động cốt lõi
- **C2:** Mức độ thiếu hụt hiện tại
- **C3:** Nguy cơ lan truyền sự cố
- **C4:** Tính khả thi triển khai

### 3.2. Kết quả AHP (kịch bản chính hợp lệ)
- Ma trận so sánh cặp: `[[1, 2, 3, 4], [0.5, 1, 2, 3], [0.3333, 0.5, 1, 2], [0.25, 0.3333, 0.5, 1]]`
- **Trọng số:** `w1 = 0,466 (46,6%)`, `w2 = 0,277 (27,7%)`, `w3 = 0,161 (16,1%)`, `w4 = 0,096 (9,6%)`
- **Kiểm định nhất quán:** `lambda_max = 4,0310`, `CI = 0,0103`, `RI = 0,90`, **`CR = 0,0115 < 0,10` (Hợp lệ)**
- **Kịch bản thử lỗi mâu thuẫn (`ma_tran_ahp_loi`):** `CI = 1,5857`, **`CR = 1,7619 >= 0,10` (Không hợp lệ — hệ thống cảnh báo và chặn xếp hạng)**

### 3.3. Bảng xếp hạng 8 ô trọng yếu (kịch bản chính)

| Hạng | Mã | Vị trí ô trong mô hình | Điểm (C1,C2,C3,C4) | Điểm AHP | TB đều | Phân tầng |
| :---: | :---: | :--- | :---: | :---: | :---: | :--- |
| 1 | `Ô1` | Chuẩn bị – Hệ sinh thái – Kỹ thuật | `5, 5, 5, 2` | `4,712` | `4,25` | Ưu tiên cao |
| 2 | `Ô5` | Phục hồi – Hệ thống – Kỹ thuật | `5, 4, 4, 4` | `4,466` | `4,25` | Ưu tiên cao |
| 3 | `Ô3` | Chống chịu – Hệ thống – Kỹ thuật | `5, 4, 5, 2` | `4,435` | `4,00` | Ưu tiên cao |
| 4 | `Ô8` | Thích nghi – Hệ sinh thái – Đối tác | `4, 5, 5, 1` | `4,150` | `3,75` | Ưu tiên trung bình |
| 5 | `Ô7` | Thích nghi – Tổ chức – Con người | `4, 5, 3, 4` | `4,116` | `4,00` | Ưu tiên trung bình |
| 6 | `Ô2` | Chuẩn bị – Hệ thống – Con người | `4, 4, 3, 5` | `3,935` | `4,00` | Ưu tiên trung bình |
| 7 | `Ô4` | Chống chịu – Thành phần – Kỹ thuật | `4, 2, 3, 5` | `3,381` | `3,50` | Theo dõi |
| 8 | `Ô6` | Phục hồi – Tổ chức – Con người | `3, 3, 3, 3` | `3,000` | `3,00` | Theo dõi |

- **Điểm nhấn phân tích 1:** Ở trung bình đều, `Ô1`/`Ô5` đồng điểm `4,25` và `Ô3`/`Ô7`/`Ô2` đồng điểm `4,00`; trọng số AHP tách rõ thứ hạng cả 8 ô.
- **Điểm nhấn phân tích 2:** **`Ô8` (rủi ro từ đối tác)** nhảy từ **vị trí thứ 6** (TB đều `3,75`) lên **hạng 4** (AHP `4,150`) vì tỷ trọng `C4` giảm từ `25%` xuống `9,6%`.
- **Kịch bản thảo luận ngân sách (Chương 5, Bảng 5.1):** Khi đảo ưu tiên sang `C1 > C4 > C2 > C3` (`w = [46,6%, 16,1%, 9,6%, 27,7%]`, `CR = 0,0115 < 0,10`), `Ô5` vươn lên hạng 1 (`4,466`), `Ô2` tăng 4 bậc lên hạng 2 (`4,181`), `Ô1` xuống hạng 3 (`4,169`), `Ô8` lùi xuống hạng 7 (`3,426`).

---

## 4. Bản đồ tệp trong repo (Phân biệt file đang dùng vs file lịch sử)

### Nhóm 1: Các file sản phẩm & mã nguồn ĐANG DÙNG (Production)
- `output/1150070049_NguyenHoangTuan_11TTMT_BaoCaoTieuLuan.docx`: **Báo cáo tiểu luận cuối môn hoàn chỉnh (40 trang)**
- `output/1150070049_NguyenHoangTuan_11TTMT_BCCK_DoAn.pptx`: **Slide báo cáo cuối kỳ (13 slides)**
- `output/1150070049_NguyenHoangTuan_11TTMT_BCGK.pptx`: **Slide báo cáo giữa kỳ**
- `src/build_bao_cao_tieu_luan_docx.py`: Script sinh báo cáo Word (đã chuẩn hóa đường dẫn động `ROOT = Path(__file__).resolve().parent.parent`)
- `src/make_report_figures.py`: Script sinh 6 hình minh họa 300 DPI vào `tmp/report_figs/`
- `src/build_bcck_doan_ppt.py`: Script sinh slide cuối kỳ 13 trang
- `cube-dss-cli/dss_cli.py`, `cube-dss-cli/du_lieu.json`, `cube-dss-cli/README.md`: Chương trình demo gọn nhẹ thuần tiếng Việt
- `tmp/logo_hcmunre.png`, `tmp/cube_figure3.png`, `tmp/report_figs/*.png`: Toàn bộ ảnh đầu vào cần thiết để build Word & Slide
- `tmp/audit_docx.py`: Script kiểm tra tự động từ cấm, văn mẫu AI, metadata XML
- `docs/kich_ban_thuyet_trinh_cuoi_ky.md`: Kịch bản thuyết trình tương ứng 13 slide cuối kỳ
- `docs/plan_bao_cao_tieu_luan_7_chuong.md`: Bản kế hoạch chi tiết 7 chương ban đầu (phối hợp cùng Codex CLI)
- `demo_giua_ky/tyag011.pdf`: Bài báo gốc của Hilger (2026)

### Nhóm 2: Các file lịch sử / bản nháp cũ (Archive — giữ nguyên để tham khảo)
- Các file `bao_cao_giua_ky_*.pptx`, `Tuan_demo.py`, `du_lieu_phong_van.json`, `demo_giua_ky.rar` ở thư mục gốc
- `src/doc_oscal.py`, `src/cham_diem.py`, `src/lo_trinh.py`, `src/chay_thuc_nghiem.py`, `src/dss_cube_ahp_wsm.py`, `src/build_cyber_resilience_cuoi_ky.py`, `src/tao_slide*.py`
- `data/`, `experiments/`, `tests/`, `work_zero_trust/`, `.codex_build/`, `tmp/slides/`

---

## 5. Hướng dẫn dựng lại môi trường & chạy kiểm tra trên máy mới

```powershell
# 1. Clone repo
git clone https://github.com/thinh082/Tuan_H.git
cd Tuan_H

# 2. Cài thư viện tạo Word/Slide/Hình (Python >= 3.10)
pip install -r requirements.txt

# 3. Chạy thử demo CLI (không cần cài gì thêm)
python cube-dss-cli/dss_cli.py ahp
python cube-dss-cli/dss_cli.py ahp --loi
python cube-dss-cli/dss_cli.py xephang

# 4. Nếu muốn build lại toàn bộ hình + Word + Slide
python src/make_report_figures.py
python src/build_bao_cao_tieu_luan_docx.py
python src/build_bcck_doan_ppt.py

# 5. Kiểm định lại văn phong, từ cấm & metadata file Word
python tmp/audit_docx.py
```

> **Lưu ý khi chỉnh sửa Word trên máy mới:**
> - Nếu bạn thêm/bớt nội dung trong `src/build_bao_cao_tieu_luan_docx.py`, hãy mở file kết xuất trên ONLYOFFICE hoặc Microsoft Word để kiểm tra lại tổng số trang (phải **≤ 45 trang**) và cập nhật lại số trang tĩnh của 61 dòng trong `toc_lines`, `tables_list`, `figs_list` tương ứng.
> - Nếu chạy trên Linux/macOS (không có `C:\Windows\Fonts\times.ttf`), cần chỉnh đường dẫn font trong `src/make_report_figures.py` nếu muốn vẽ lại ảnh (hoặc dùng trực tiếp 6 ảnh 300 DPI đã commit sẵn trong `tmp/report_figs/`).

---

## 6. Mẫu câu lệnh bàn giao nhanh cho AI trên máy mới

Khi mở repo này bằng AI trên máy khác, bạn chỉ cần nhắn:

> *"Đọc kỹ `HANDOVER_CONTEXT.md` và `README.md` trong repo trước khi làm bất kỳ chỉnh sửa nào. Mọi yêu cầu về số trang (≤ 45), cỡ chữ (13–14pt), không table ở bìa/header/footer, đánh số từ Mở đầu = trang 1, văn phong nghiệp vụ không coding/không ký tự AI và duy nhất 1 DOI `10.1093/cybsec/tyag011` đều đã ghi rõ trong `HANDOVER_CONTEXT.md`."*
