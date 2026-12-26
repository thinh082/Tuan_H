# -*- coding: utf-8 -*-
"""
Công cụ hỗ trợ ra quyết định đánh giá và xếp hạng 8 ô trọng yếu
trong mô hình khối chống chịu mạng (Cyber Resilience Cube) bằng AHP và tổng điểm có trọng số.

Cách chạy:
  python dss_cli.py ahp          # Tính trọng số AHP và kiểm tra CR < 0.1
  python dss_cli.py ahp --loi    # Thử trường hợp so sánh mâu thuẫn (CR >= 0.1)
  python dss_cli.py xephang      # Xếp hạng 8 ô từ nguy hiểm nhất đến thấp nhất
  python dss_cli.py nhaptay      # Nhập trực tiếp mức độ ưu tiên giữa các tiêu chí
"""

import argparse
import json
import sys
from fractions import Fraction
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

DATA_FILE = Path(__file__).resolve().parent / "du_lieu.json"
RI_4 = 0.90


def doc_du_lieu():
    return json.loads(DATA_FILE.read_text(encoding="utf-8"))


def tinh_ahp(ma_tran):
    """Tính trọng số các tiêu chí bằng AHP và kiểm tra tỷ số nhất quán CR < 0,10."""
    n = len(ma_tran)
    tong_cot = [sum(ma_tran[i][j] for i in range(n)) for j in range(n)]

    trong_so = []
    for i in range(n):
        hang_chuan_hoa = [ma_tran[i][j] / tong_cot[j] for j in range(n)]
        trong_so.append(sum(hang_chuan_hoa) / n)

    aw = [sum(ma_tran[i][j] * trong_so[j] for j in range(n)) for i in range(n)]
    lambda_max = sum(aw[i] / trong_so[i] for i in range(n)) / n
    ci = (lambda_max - n) / (n - 1)
    cr = ci / RI_4

    return {
        "trong_so": trong_so,
        "lambda_max": lambda_max,
        "ci": ci,
        "ri": RI_4,
        "cr": cr,
        "dat": cr < 0.10,
    }


def xep_hang_uu_tien(danh_sach, trong_so):
    """Tính tổng điểm có trọng số cho từng ô và xếp hạng từ cao xuống thấp."""
    ket_qua = []
    for o in danh_sach:
        diem_uu_tien = sum(w * x for w, x in zip(trong_so, o["diem"]))
        diem_tb = sum(o["diem"]) / len(o["diem"])
        if diem_uu_tien >= 4.20:
            muc = "Ưu tiên cao (Xử lý ngay)"
        elif diem_uu_tien >= 3.60:
            muc = "Ưu tiên trung bình"
        else:
            muc = "Theo dõi"
        ket_qua.append({**o, "diem_uu_tien": round(diem_uu_tien, 3), "tb": round(diem_tb, 2), "muc": muc})

    ket_qua.sort(key=lambda x: (-x["diem_uu_tien"], -x["diem"][0], x["ma"]))
    for hang, o in enumerate(ket_qua, 1):
        o["hang"] = hang
    return ket_qua


def in_ket_qua_ahp(tieu_chi, ma_tran, kq):
    nhan = [tc["ma"] for tc in tieu_chi]
    print("\nBảng so sánh mức độ quan trọng giữa 4 tiêu chí:")
    print("      " + " ".join(f"{l:>7}" for l in nhan))
    for l, hang in zip(nhan, ma_tran):
        print(f"  {l}  " + " ".join(f"{v:>7.3f}" for v in hang))

    print("\nTrọng số của từng tiêu chí:")
    for tc, w in zip(tieu_chi, kq["trong_so"]):
        print(f"  {tc['ma']} - {tc['ten']:<28}: {w:.3f} ({w * 100:.1f}%)")

    print(f"\nKiểm tra độ nhất quán: Chỉ số nhất quán CI = {kq['ci']:.4f} | Chỉ số ngẫu nhiên RI = {kq['ri']:.2f}")
    print(f"Tỷ số nhất quán CR = {kq['cr']:.4f} | Kết luận: ", end="")
    if kq["dat"]:
        print("HỢP LỆ (CR nhỏ hơn 0,10)")
    else:
        print("KHÔNG HỢP LỆ (CR từ 0,10 trở lên) - Cần điều chỉnh lại mức so sánh!")


def in_bang_xep_hang(ket_qua):
    print("\n" + "-" * 106)
    print(f"{'Hạng':<5} | {'Mã':<3} | {'Ô đánh giá trong mô hình':<37} | {'Điểm ưu tiên':>12} | {'TB đều':>6} | {'Mức ưu tiên'}")
    print("-" * 106)
    for o in ket_qua:
        print(f"#{o['hang']:<4} | {o['ma']:<3} | {o['ten']:<37} | {o['diem_uu_tien']:>12.3f} | {o['tb']:>6.2f} | {o['muc']}")
    print("-" * 106)
    print("\nĐề xuất xử lý trước (3 ô đang yếu và nguy hiểm nhất):")
    for o in ket_qua[:3]:
        print(f"  Hạng {o['hang']} [{o['ma']} - {o['ten']}] ({o['diem_uu_tien']:.3f} điểm): {o['goi_y']}")


def cmd_ahp(args):
    data = doc_du_lieu()
    ma_tran = data["ma_tran_ahp_loi"] if args.loi else data["ma_tran_ahp"]
    tieu_de = "TRƯỜNG HỢP SO SÁNH MÂU THUẪN" if args.loi else "TRƯỜNG HỢP HỢP LỆ"
    print(f"=== TÍNH TRỌNG SỐ AHP ({tieu_de}) ===")
    kq = tinh_ahp(ma_tran)
    in_ket_qua_ahp(data["tieu_chi"], ma_tran, kq)


def cmd_xephang(_args):
    data = doc_du_lieu()
    kq_ahp = tinh_ahp(data["ma_tran_ahp"])
    if not kq_ahp["dat"]:
        print("Cảnh báo: Bảng so sánh tiêu chí chưa nhất quán (CR >= 0,10), dừng xếp hạng.")
        return
    print(f"=== XẾP HẠNG ƯU TIÊN 8 Ô TRỌNG YẾU (Tỷ số nhất quán CR = {kq_ahp['cr']:.4f} < 0,10) ===")
    ket_qua = xep_hang_uu_tien(data["giao_diem"], kq_ahp["trong_so"])
    in_bang_xep_hang(ket_qua)


def cmd_nhaptay(_args):
    data = doc_du_lieu()
    tieu_chi = data["tieu_chi"]
    print("=== NHẬP TRỰC TIẾP MỨC ĐỘ QUAN TRỌNG GIỮA CÁC TIÊU CHÍ ===")
    print("Nhập số từ 1 đến 9 (hoặc phân số 1/2 đến 1/9). Bấm Enter để giữ mức mặc định.\n")

    cap = [(0, 1, "2"), (0, 2, "3"), (0, 3, "4"), (1, 2, "2"), (1, 3, "3"), (2, 3, "2")]
    ma_tran = [[1.0] * 4 for _ in range(4)]
    for i, j, mac_dinh in cap:
        while True:
            nhap = input(f"  {tieu_chi[i]['ten']} so với {tieu_chi[j]['ten']} [mặc định {mac_dinh}]: ").strip()
            chuoi = nhap if nhap else mac_dinh
            try:
                v = float(Fraction(chuoi)) if "/" in chuoi else float(chuoi)
                if not (1.0 / 9.0 - 1e-5 <= v <= 9.0 + 1e-5):
                    raise ValueError("Chỉ nhập trong khoảng từ 1/9 đến 9.")
                ma_tran[i][j] = v
                ma_tran[j][i] = 1.0 / v
                break
            except Exception as e:
                print(f"    Thông báo: Giá trị chưa phù hợp ({e}), vui lòng nhập lại.")

    kq = tinh_ahp(ma_tran)
    in_ket_qua_ahp(tieu_chi, ma_tran, kq)
    if kq["dat"]:
        ket_qua = xep_hang_uu_tien(data["giao_diem"], kq["trong_so"])
        in_bang_xep_hang(ket_qua)


def main():
    parser = argparse.ArgumentParser(description="Công cụ hỗ trợ ra quyết định AHP và xếp hạng ưu tiên chống chịu mạng")
    sub = parser.add_subparsers(dest="lenh", required=True)

    p_ahp = sub.add_parser("ahp", help="Tính trọng số AHP và kiểm tra độ nhất quán")
    p_ahp.add_argument("--loi", action="store_true", help="Thử trường hợp so sánh mâu thuẫn")
    p_ahp.set_defaults(func=cmd_ahp)

    p_xh = sub.add_parser("xephang", help="Xếp hạng ưu tiên 8 ô trọng yếu")
    p_xh.set_defaults(func=cmd_xephang)

    p_nt = sub.add_parser("nhaptay", help="Nhập trực tiếp mức độ quan trọng giữa các tiêu chí")
    p_nt.set_defaults(func=cmd_nhaptay)

    args = parser.parse_args()
    args.func(args)


if __name__ == "__main__":
    main()
