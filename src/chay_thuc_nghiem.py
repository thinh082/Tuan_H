import json
import os
import sys
import time
import math
import random
import csv

# Ho tro import
sys.path.append(os.path.dirname(__file__))
from doc_oscal import tai_catalog_oscal
from cham_diem import danh_gia_hien_trang
from lo_trinh import so_sanh_hai_lo_trinh, tao_lo_trinh_baseline, tao_lo_trinh_bien_the

SEEDS_THUC_NGHIEM = [42, 100, 2026]
TEN_CHI_NHANH = [
    "Lan 1 (Seed 42) - Tru so chinh (Headquarters)",
    "Lan 2 (Seed 100) - Trung tam R&D (Software & Lab)",
    "Lan 3 (Seed 2026) - Chi nhanh Van hanh (Branch Office)"
]

def tinh_trung_binh_va_lech_chuan(danh_sach_so):
    """Tinh gia tri trung binh (Mean) va do lech chuan (Std Dev) de do Maturity Consistency."""
    if not danh_sach_so:
        return 0.0, 0.0
    n = len(danh_sach_so)
    mean = sum(danh_sach_so) / n
    if n <= 1:
        return round(mean, 2), 0.0
    variance = sum((x - mean) ** 2 for x in danh_sach_so) / (n - 1)
    std_dev = math.sqrt(variance)
    return round(mean, 2), round(std_dev, 3)

def tao_bien_the_du_lieu_phong_van(du_lieu_goc, seed_val):
    """
    Mo phong su khac biet nhe giua cac chi nhanh/dot danh gia (Synthetic variation)
    dua tren random seed co dinh de dam bao 100% tai lap duoc (Reproducibility).
    """
    rng = random.Random(seed_val)
    ban_sao = json.loads(json.dumps(du_lieu_goc))
    
    cac_trang_thai = ["dat", "mot_phan", "chua_dat"]
    
    for item in ban_sao.get("danh_sach_kiem_soat", []):
        # 80% giu nguyen trang thai goc, 20% co the thay doi giua cac phong ban
        if rng.random() < 0.20:
            item["trang_thai"] = rng.choice(cac_trang_thai)
            
    return ban_sao

def chay_toan_bo_thuc_nghiem():
    """Chay 3 lan thuc nghiem, tinh toan metrics va xuat ket qua."""
    thoi_gian_bat_dau = time.time()
    print("=" * 80)
    print("BAT DAU KHUNG THUC NGHIEM: REPRODUCING PAPER & ROADMAP EVALUATION")
    print("=" * 80)
    
    catalog = tai_catalog_oscal()
    duong_dan_goc = os.path.dirname(os.path.dirname(__file__))
    file_phong_van = os.path.join(duong_dan_goc, "data", "du_lieu_phong_van.json")
    
    with open(file_phong_van, "r", encoding="utf-8") as f:
        du_lieu_goc = json.load(f)
        
    thu_muc_exp = os.path.join(duong_dan_goc, "experiments")
    os.makedirs(thu_muc_exp, exist_ok=True)
    file_csv_xuat = os.path.join(thu_muc_exp, "ket_qua_thuc_nghiem.csv")
    
    ket_qua_3_lan = []
    lich_su_diem_tru_cot = {
        "Identity": [],
        "Device": [],
        "Network": [],
        "Application": [],
        "Data": [],
        "Tong_The": []
    }
    
    cac_hang_csv = []
    
    for i, seed in enumerate(SEEDS_THUC_NGHIEM):
        t0 = time.time()
        ten_lan_chay = TEN_CHI_NHANH[i]
        print(f"\n---> [THUC NGHIEM {i+1}/3] {ten_lan_chay}")
        
        # Tao file du lieu phong van rieng cho lan chay voi seed co dinh
        du_lieu_lan_chay = tao_bien_the_du_lieu_phong_van(du_lieu_goc, seed)
        file_tam = os.path.join(thu_muc_exp, f"phong_van_seed_{seed}.json")
        with open(file_tam, "w", encoding="utf-8") as f:
            json.dump(du_lieu_lan_chay, f, ensure_ascii=False, indent=2)
            
        # 1. Danh gia hien trang & Chot diem
        ket_qua_dg = danh_gia_hien_trang(file_tam, catalog)
        
        # 2. Xay dung lo trinh Baseline va Bien the
        bang_so_sanh, lo_trinh_base, lo_trinh_bt = so_sanh_hai_lo_trinh(ket_qua_dg["danh_sach_chi_tiet"])
        
        t_chay = round((time.time() - t0) * 1000, 2)  # ms
        
        # Thu thap so lieu
        diem_tong = ket_qua_dg["diem_tong_the"]
        coverage = ket_qua_dg["evidence_coverage"]
        lich_su_diem_tru_cot["Tong_The"].append(diem_tong)
        
        print(f"     * Evidence Coverage: {coverage}%")
        print(f"     * Diem Maturity tong the: {diem_tong} / 5.0")
        print(f"     * Thoi gian tinh toan: {t_chay} ms")
        
        row_summary = {
            "Lan_Chay": i + 1,
            "Ten_Kich_Ban": ten_lan_chay,
            "Seed": seed,
            "Evidence_Coverage_Pct": coverage,
            "Diem_Tong_The": diem_tong,
            "Thoi_Gian_ms": t_chay
        }
        
        for tc, info in ket_qua_dg["bang_diem_tru_cot"].items():
            lich_su_diem_tru_cot[tc].append(info["diem_trung_binh"])
            row_summary[f"Diem_{tc}"] = info["diem_trung_binh"]
            
        # Top 3 uu tien cua Baseline vs Bien the
        top_base = [x["label_oscal"] for x in lo_trinh_base[:3]]
        top_bt = [x["label_oscal"] for x in lo_trinh_bt[:3]]
        row_summary["Top3_Baseline"] = " -> ".join(top_base)
        row_summary["Top3_BienThe"] = " -> ".join(top_bt)
        
        cac_hang_csv.append(row_summary)
        ket_qua_3_lan.append({
            "lan": i + 1,
            "seed": seed,
            "danh_gia": ket_qua_dg,
            "bang_so_sanh": bang_so_sanh
        })

    # Tinh toan Metrics do luong: Do on dinh & Nhat quan (Maturity Consistency)
    print("\n" + "=" * 80)
    print("BANG DANH GIA DO ON DINH (MATURITY CONSISTENCY) QUA 3 LAN CHAY")
    print("=" * 80)
    print(f"{'Tru Cot / Chi So':<20} | {'Lan 1 (42)':<10} | {'Lan 2 (100)':<12} | {'Lan 3 (2026)':<12} | {'Trung Binh (Mean)':<18} | {'Do Lech Chuan (StdDev)'}")
    print("-" * 95)
    
    for k, ds in lich_su_diem_tru_cot.items():
        m, s = tinh_trung_binh_va_lech_chuan(ds)
        print(f"{k:<20} | {ds[0]:<10} | {ds[1]:<12} | {ds[2]:<12} | {m:<18} | {s}")

    # Ghi ket qua vao file CSV de phuc vu viet bao cao
    with open(file_csv_xuat, "w", newline="", encoding="utf-8") as f:
        fieldnames = list(cac_hang_csv[0].keys())
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(cac_hang_csv)

    tong_thoi_gian = round((time.time() - thoi_gian_bat_dau), 3)
    print("\n" + "=" * 80)
    print(f"[XUAT BAN ARTIFACT] Da luu ket qua chi tiet ra file: {file_csv_xuat}")
    print(f"[TONG THOI GIAN THUC THI]: {tong_thoi_gian}s (Chi phi tinh toan cuc thap, hoan toan kha thi tren laptop/may tinh ca nhan)")
    print("=" * 80)
    
    return ket_qua_3_lan

if __name__ == "__main__":
    chay_toan_bo_thuc_nghiem()
