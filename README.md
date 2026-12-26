# Tuan_H

Dự án báo cáo giữa kỳ, báo cáo cuối kỳ (slide thuyết trình 13 trang), báo cáo tiểu luận cuối môn (Word 40 trang chuẩn HCMUNRE) và chương trình hỗ trợ ra quyết định AHP cho học phần **An toàn hệ thống thông tin** — Trường Đại học Tài nguyên và Môi trường TP.HCM (HCMUNRE).

- **Sinh viên thực hiện:** Nguyễn Hoàng Tuấn (`1150070049`, Lớp `11TTMT`, Khóa `2022–2026`)
- **Giảng viên hướng dẫn:** TS. Phạm Trọng Huỳnh
- **Bài báo nền tảng duy nhất (DOI chính thức):** Hilger, R. P. (2026). *From cybersecurity to cyber resilience: a systemic and scalable approach for improving resilience and adaptive capacity.* Journal of Cybersecurity, 12(1), 1–10. `https://doi.org/10.1093/cybsec/tyag011`

> **Bàn giao 100% ngữ cảnh khi clone sang máy khác:** Đọc toàn bộ tệp [`HANDOVER_CONTEXT.md`](HANDOVER_CONTEXT.md) để nắm đầy đủ yêu cầu của thầy, toàn bộ số liệu đã kiểm chứng, quy tắc văn phong và hướng dẫn làm tiếp không bị lệch mạch.

---

## 1. Các sản phẩm nộp bài chính

| Hạng mục | Đường dẫn trong repo | Trạng thái |
| :--- | :--- | :--- |
| Báo cáo tiểu luận cuối môn (Word, **40 trang**) | `output/1150070049_NguyenHoangTuan_11TTMT_BaoCaoTieuLuan.docx` | Hoàn chỉnh, đã kiểm định |
| Slide báo cáo cuối kỳ (13 slides) | `output/1150070049_NguyenHoangTuan_11TTMT_BCCK_DoAn.pptx` | Hoàn chỉnh, đã kiểm định |
| Kịch bản thuyết trình cuối kỳ | `docs/kich_ban_thuyet_trinh_cuoi_ky.md` | Hoàn chỉnh |
| Slide báo cáo giữa kỳ | `output/1150070049_NguyenHoangTuan_11TTMT_BCGK.pptx` | Hoàn chỉnh |
| Chương trình demo AHP & xếp hạng 8 ô | `cube-dss-cli/dss_cli.py` + `cube-dss-cli/du_lieu.json` | Chạy thuần Python stdlib |
| Bài báo gốc (PDF) | `demo_giua_ky/tyag011.pdf` | Đính kèm sẵn |

---

## 2. Cài đặt nhanh trên máy mới

Yêu cầu: **Python 3.10+** (Windows có sẵn bộ font `Times New Roman` và `Consolas` để xuất lại hình minh họa).

```powershell
git clone https://github.com/thinh082/Tuan_H.git
cd Tuan_H
pip install -r requirements.txt
```

---

## 3. Các lệnh chạy thường dùng

### Chạy demo chương trình hỗ trợ ra quyết định (không cần cài thư viện ngoài)
```powershell
cd cube-dss-cli
python dss_cli.py ahp          # Tính trọng số AHP hợp lệ (CR = 0.0115 < 0.10)
python dss_cli.py ahp --loi    # Kiểm tra ma trận mâu thuẫn (CR = 1.7619 >= 0.10)
python dss_cli.py xephang      # Xếp hạng 8 ô trọng yếu & đề xuất top 3 xử lý trước
python dss_cli.py nhaptay      # Nhập trực tiếp bảng so sánh cặp từ bàn phím
```

### Tạo lại toàn bộ hình minh họa, Word và Slide (nếu có chỉnh sửa)
```powershell
python src/make_report_figures.py
python src/build_bao_cao_tieu_luan_docx.py
python src/build_bcck_doan_ppt.py
python tmp/audit_docx.py
```
