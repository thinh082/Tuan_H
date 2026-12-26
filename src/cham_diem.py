import json
import os
import sys

# Ho tro import module doc_oscal khi chay truc tiep hoac tu thu muc goc
sys.path.append(os.path.dirname(__file__))
if hasattr(sys.stdout, 'reconfigure'):
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass
from doc_oscal import tai_catalog_oscal, tra_cuu_kiem_soat

# Quy tac chuyen doi trang thai thuc te thanh diem so truong thanh (Thang 1.0 - 5.0)
HE_SO_TRANG_THAI = {
    "dat": 1.0,        # Dat 100% yeu cau muc tieu
    "mot_phan": 0.5,   # Dat 50% yeu cau (dang trien khai / chua hoan thien)
    "chua_dat": 0.2    # Chua trien khai (muc toi thieu 1.0 tren thang 5)
}

def tinh_diem_kiem_soat(control_item):
    """
    Tinh diem truong thanh thuc te dua tren bang chung va trang thai kiem toan.
    Diem nam trong khoang [1.0, 5.0].
    """
    trang_thai = control_item.get("trang_thai", "chua_dat")
    muc_tieu = control_item.get("muc_tieu", 5.0)
    he_so = HE_SO_TRANG_THAI.get(trang_thai, 0.2)
    
    # Diem = max(1.0, muc_tieu * he_so)
    diem_hien_tai = round(max(1.0, float(muc_tieu) * he_so), 2)
    gap = round(max(0.0, float(muc_tieu) - diem_hien_tai), 2)
    
    return diem_hien_tai, gap

def danh_gia_hien_trang(duong_dan_phong_van, catalog_oscal=None):
    """
    Doc du lieu phong van, doi chieu voi catalog NIST OSCAL va tinh toan diem so 5 tru cot.
    """
    if not os.path.exists(duong_dan_phong_van):
        raise FileNotFoundError(f"Khong tim thay file du lieu phong van: {duong_dan_phong_van}")
        
    with open(duong_dan_phong_van, "r", encoding="utf-8") as f:
        du_lieu = json.load(f)
        
    danh_sach_controls = du_lieu.get("danh_sach_kiem_soat", [])
    if not danh_sach_controls:
        raise ValueError("Danh sach kiem soat trong file phong van rong!")
        
    # Danh sach 5 tru cot Zero Trust
    cac_tru_cot = ["Identity", "Device", "Network", "Application", "Data"]
    thong_ke_tru_cot = {tc: {"tong_diem": 0.0, "tong_muc_tieu": 0.0, "so_luong": 0, "cac_kiem_soat": []} for tc in cac_tru_cot}
    
    danh_sach_chi_tiet = []
    so_control_hop_le_oscal = 0
    
    for item in danh_sach_controls:
        cid = item.get("ma_kiem_soat", "").lower()
        tru_cot = item.get("tru_cot", "Identity")
        if tru_cot not in thong_ke_tru_cot:
            thong_ke_tru_cot[tru_cot] = {"tong_diem": 0.0, "tong_muc_tieu": 0.0, "so_luong": 0, "cac_kiem_soat": []}
            
        # Kiem tra doi chieu voi OSCAL catalog neu co truyen vao
        oscal_info = None
        if catalog_oscal:
            oscal_info = tra_cuu_kiem_soat(catalog_oscal, cid)
            if oscal_info:
                so_control_hop_le_oscal += 1
                
        diem_hien_tai, gap = tinh_diem_kiem_soat(item)
        
        chi_tiet = {
            "ma_kiem_soat": cid,
            "tru_cot": tru_cot,
            "tieu_de": oscal_info["title"] if oscal_info else item.get("tieu_de", ""),
            "label_oscal": oscal_info["label"] if oscal_info else cid.upper(),
            "trang_thai": item.get("trang_thai"),
            "diem_hien_tai": diem_hien_tai,
            "muc_tieu": item.get("muc_tieu"),
            "gap": gap,
            "muc_do_nghiem_trong": item.get("muc_do_nghiem_trong", 3),
            "chi_phi": item.get("chi_phi", 2),
            "do_phuc_tap": item.get("do_phuc_tap", 2),
            "ghi_chu": item.get("ghi_chu_kiem_toan", "")
        }
        danh_sach_chi_tiet.append(chi_tiet)
        
        # Cong don vao tru cot
        thong_ke_tru_cot[tru_cot]["tong_diem"] += diem_hien_tai
        thong_ke_tru_cot[tru_cot]["tong_muc_tieu"] += float(item.get("muc_tieu", 5.0))
        thong_ke_tru_cot[tru_cot]["so_luong"] += 1
        thong_ke_tru_cot[tru_cot]["cac_kiem_soat"].append(chi_tiet)

    # Tinh diem trung binh va do bao phu (Coverage)
    bang_diem_tru_cot = {}
    tong_diem_toan_he_thong = 0.0
    tong_muc_tieu_toan_he_thong = 0.0
    tong_so_luong = len(danh_sach_chi_tiet)
    
    for tc, data in thong_ke_tru_cot.items():
        if data["so_luong"] > 0:
            avg_diem = round(data["tong_diem"] / data["so_luong"], 2)
            avg_muc_tieu = round(data["tong_muc_tieu"] / data["so_luong"], 2)
            avg_gap = round(avg_muc_tieu - avg_diem, 2)
            bang_diem_tru_cot[tc] = {
                "diem_trung_binh": avg_diem,
                "muc_tieu_trung_binh": avg_muc_tieu,
                "gap_trung_binh": avg_gap,
                "so_luong_controls": data["so_luong"]
            }
            tong_diem_toan_he_thong += data["tong_diem"]
            tong_muc_tieu_toan_he_thong += data["tong_muc_tieu"]
            
    diem_tong_the = round(tong_diem_toan_he_thong / tong_so_luong, 2) if tong_so_luong > 0 else 0.0
    gap_tong_the = round((tong_muc_tieu_toan_he_thong - tong_diem_toan_he_thong) / tong_so_luong, 2) if tong_so_luong > 0 else 0.0
    
    evidence_coverage = round((so_control_hop_le_oscal / tong_so_luong) * 100.0, 1) if catalog_oscal and tong_so_luong > 0 else 100.0

    return {
        "to_chuc": du_lieu.get("to_chuc", "N/A"),
        "ngay_danh_gia": du_lieu.get("ngay_danh_gia", "N/A"),
        "evidence_coverage": evidence_coverage,
        "diem_tong_the": diem_tong_the,
        "gap_tong_the": gap_tong_the,
        "bang_diem_tru_cot": bang_diem_tru_cot,
        "danh_sach_chi_tiet": danh_sach_chi_tiet
    }

if __name__ == "__main__":
    print("=== CHAY MODULE CHAM DIEM VA PHAN TICH KHOANG CACH (GAP ANALYSIS) ===")
    catalog = tai_catalog_oscal()
    file_phong_van = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "du_lieu_phong_van.json")
    
    ket_qua = danh_gia_hien_trang(file_phong_van, catalog)
    
    print(f"\n[+] To chuc: {ket_qua['to_chuc']}")
    print(f"[+] Do bao phu bang chung NIST OSCAL (Evidence Coverage): {ket_qua['evidence_coverage']}%")
    print(f"[+] Diem truong thanh tong the: {ket_qua['diem_tong_the']} / 5.0 (Khoang cach Gap tong the: {ket_qua['gap_tong_the']})")
    
    print("\n--- KET QUA DANH GIA THEO 5 TRU COT ZERO TRUST ---")
    print(f"{'Tru Cot':<15} | {'Diem Hien Tai':<15} | {'Muc Tieu':<10} | {'Khoang Cach (Gap)':<15} | {'So Luong Control'}")
    print("-" * 75)
    for tc, info in ket_qua["bang_diem_tru_cot"].items():
        print(f"{tc:<15} | {info['diem_trung_binh']:<15} | {info['muc_tieu_trung_binh']:<10} | {info['gap_trung_binh']:<15} | {info['so_luong_controls']}")
        
    print("\n--- TOP KHOANG CACH (GAPS) CAN KHAC PHUC ---")
    cac_gap = [c for c in ket_qua["danh_sach_chi_tiet"] if c["gap"] > 0]
    for c in cac_gap[:3]:
        print(f" * [{c['label_oscal']}] {c['tieu_de']} (Tru cot: {c['tru_cot']})")
        print(f"   Trang thai: {c['trang_thai']} | Diem: {c['diem_hien_tai']}/{c['muc_tieu']} (Gap: {c['gap']})")
        print(f"   Ghi chu: {c['ghi_chu']}\n")
        
    print("--- GOI Y LO TRINH KHAC PHUC TOI UU CHI PHI (QUICK-WINS CHO DOANH NGHIEP NHO) ---")
    top_quick_wins = sorted(
        cac_gap,
        key=lambda x: (x['muc_do_nghiem_trong'] * x['gap']) / (x['chi_phi'] + 0.2 * x['do_phuc_tap']),
        reverse=True
    )[:3]
    for idx, c in enumerate(top_quick_wins, 1):
        roi = round((c['muc_do_nghiem_trong'] * c['gap']) / (c['chi_phi'] + 0.2 * c['do_phuc_tap']), 2)
        print(f" {idx}. [{c['label_oscal']}] {c['tieu_de']} (Tru cot: {c['tru_cot']})")
        print(f"    -> Uu tien cao: ROI {roi} | Chi phi thap ({c['chi_phi']}/5) | Khuyen nghi: Thuc hien ngay!")
