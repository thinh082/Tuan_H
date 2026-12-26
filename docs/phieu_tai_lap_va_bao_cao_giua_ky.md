# PHIẾU TÁI LẬP BÀI BÁO & BÁO CÁO GIỮA KỲ (MIDTERM CHECKPOINT)

## 1. Thông Tin Bài Báo Nền Tảng (Q1 Paper)
- **Tên bài báo:** *From cybersecurity to cyber resilience: a systemic and scalable approach for improving resilience and adaptive capacity*
- **Tạp chí:** *Journal of Cybersecurity* (Oxford Academic - Xếp hạng Q1)
- **DOI:** `10.1093/cybsec/tyag011`
- **Bài toán nghiên cứu:** Chuyển dịch từ an ninh mạng truyền thống (Cybersecurity - tập trung ngăn chặn thụ động) sang khả năng thích ứng và phục hồi không gian mạng (Cyber Resilience - tập trung vào lập kế hoạch, hấp thụ, phục hồi và thích ứng trước tấn công).
- **Mô hình đề xuất trong paper:** *Cyber Resilience Cube* (3 trục: Thời gian [Plan, Absorb, Recover, Adapt], Quy mô hệ thống [System Scale], Miền năng lực [Technical, Organizational, Human, Institutional]).

### 5 Hạn Chế / Điểm Cần Tái Lập Của Bài Báo Gốc:
1. **Thiếu liên kết máy đọc được (Machine-readable) với các chuẩn thực tế:** Paper đưa ra khung lý thuyết đa chiều nhưng chưa tích hợp trực tiếp với các catalog chuẩn hóa dạng tự động như NIST OSCAL JSON.
2. **Chưa tối ưu hóa ràng buộc ngân sách & chi phí:** Thuật toán Baseline của paper chỉ sắp xếp hành động theo mức độ rủi ro nghiêm trọng ($\text{Severity} \times \text{Gap}$), chưa tính đến chi phí tài chính thực tế và độ phức tạp triển khai.
3. **Dữ liệu đánh giá mang tính định tính:** Dữ liệu phỏng vấn trong paper phụ thuộc vào cảm tính chuyên gia, thiếu cơ chế kiểm chứng tính nhất quán (Consistency) bằng thực nghiệm lặp nhiều lần.
4. **Chưa phân tách rõ theo 5 trụ cột Zero Trust hiện đại:** Mô hình chưa ánh xạ tường minh sang 5 trụ cột phổ biến của CISA/NIST (Identity, Device, Network, Application, Data).
5. **Thiếu bộ kiểm thử tự động (Unit/Negative Testing):** Bài báo chưa công bố pipeline mã nguồn mở có cơ chế bắt lỗi và kiểm định tự động dữ liệu khuyết thiếu.

---

## 2. Báo Cáo Xuất Xứ & Dữ Liệu (Data Provenance & Manifest)
- **Nguồn dữ liệu:** Kho lưu trữ chính thức NIST OSCAL Content (`https://github.com/usnistgov/oscal-content`).
- **Phiên bản chuẩn sử dụng:** `NIST Special Publication 800-53 Revision 5.2.0 MODERATE IMPACT BASELINE`.
- **Tệp tin catalog:** `NIST_SP-800-53_rev5_MODERATE-baseline-resolved-profile_catalog-min.json`.
- **Git Commit Hash:** `f0de6d8` (Ngày cập nhật: 22/10/2026).
- **Mã băm SHA-256 (Checksum):**
  `E059D99BAABE3B3F6F16AE4439A846D6BA23ED9964CCDE9E7772EFA83A36FAD9`
- **Giấy phép bản quyền (License):** CC0 1.0 Universal (Public Domain) & NIST Software Disclaimer (hoàn toàn hợp pháp cho nghiên cứu học thuật).
- **Dữ liệu khảo sát hiện trạng:** Dữ liệu phỏng vấn giả định (Synthetic Audit Evidence) gồm 17 kiểm soát trọng yếu, không vi phạm đạo đức, không thu thập PII trái phép.

---

## 3. Cấu Hình Môi Trường & Phần Cứng Thực Nghiệm
- **Hệ điều hành:** Windows 11 Home Single Language (64-bit, Build 26200).
- **Bộ vi xử lý (CPU):** AMD Ryzen 5 5500U with Radeon Graphics (6 Cores, 12 Threads, ~2.1 - 4.0 GHz).
- **Bộ nhớ trong (RAM):** 16.0 GB.
- **Môi trường thực thi:** Python 3.12.10 (AMD64) - Standard Library (Không phụ thuộc thư viện ngoài).
- **Cố định hạt giống ngẫu nhiên (Fixed Seeds):** `seed = 42, 100, 2026`.

---

## 4. Mô Hình Đe Dọa & Ranh Giới Tin Cậy (Threat Model & Trust Boundary)
- **Trust Boundary:** Dữ liệu đầu vào chỉ chấp nhận các cấu trúc JSON hợp lệ tuân thủ schema; module kiểm tra tính hợp lệ trước khi chấm điểm.
- **Ngăn chặn rò rỉ dữ liệu (Data Leakage):** Vì bài toán là đánh giá mức độ trưởng thành dựa trên quy tắc (Rule-based Scoring & Cost-Benefit Optimization), không sử dụng mô hình học máy giám sát nên **loại trừ hoàn toàn nguy cơ Train-Test Data Leakage**.
- **Quyền riêng tư & Đạo đức:** Không quét hệ thống thật qua mạng, không tấn công thăm dò; 100% bằng chứng là dữ liệu giả lập có kiểm soát.

---

## 5. Kết Quả Thực Nghiệm & Đo Lường Giữa Kỳ
1. **Evidence Coverage:** Đạt **100.0%** (17/17 mã kiểm soát đều ánh xạ trực tiếp và chính xác vào mã kiểm soát của NIST OSCAL SP 800-53).
2. **Maturity Consistency:** Điểm trung bình qua 3 đợt chạy là **2.57 / 5.0** với độ lệch chuẩn cực nhỏ $\sigma = 0.236$, chứng minh thuật toán hoạt động ổn định trước các biến thiên nhỏ của dữ liệu.
3. **Chi phí tính toán (Computational Cost):** Thời gian thực thi trung bình mỗi lượt đánh giá chỉ **~11.6 ms** (toàn bộ 3 lần chạy mất **0.066 giây**), tiêu tốn cực ít RAM/CPU.
4. **Đóng góp của Biến thể cải tiến (Action Prioritization):**
   - Trong Baseline của paper, các biện pháp đắt đỏ và phức tạp như `SC-07` (Phân vùng mạng / Microsegmentation - Chi phí 4/5) bị đẩy lên Top 5.
   - Trong Biến thể cải tiến của đồ án, thuật toán tối ưu hóa tỷ số ROI giúp đẩy các biện pháp "Quick Wins" như `CM-08` (Kiểm kê tài sản) và `SA-11` (Quét mã nguồn SAST/DAST) lên trước, giúp tổ chức giảm rủi ro nhanh nhất với chi phí thấp nhất.
