import json
import os
import sys

# Ho tro import
sys.path.append(os.path.dirname(__file__))
from cham_diem import danh_gia_hien_trang
from doc_oscal import tai_catalog_oscal

def tao_lo_trinh_baseline(danh_sach_chi_tiet):
    """
    Thuat toan Baseline (Tai lap theo tinh than bai bao Q1 - DOI: 10.1093/cybsec/tyag011):
    Uu tien dua tren muc do nghiem trong va do rong cua khoang cach rui ro (Severity x Gap).
    Khong tinh den gioi han ngan sach hay do phuc tap ky thuat.
    """
    cac_khoang_cach = [c for c in danh_sach_chi_tiet if c["gap"] > 0]
    
    lo_trinh = []
    for item in cac_khoang_cach:
        muc_do = float(item["muc_do_nghiem_trong"])
        gap = float(item["gap"])
        diem_uu_tien = round(muc_do * gap, 2)
        
        entry = dict(item)
        entry["diem_uu_tien_baseline"] = diem_uu_tien
        lo_trinh.append(entry)
        
    # Sap xep giam dan theo diem uu tien
    lo_trinh.sort(key=lambda x: (x["diem_uu_tien_baseline"], x["muc_do_nghiem_trong"]), reverse=True)
    
    # Gan thu hang (Rank)
    for idx, item in enumerate(lo_trinh, start=1):
        item["thu_hang_baseline"] = idx
        
    return lo_trinh

def tao_lo_trinh_bien_the(danh_sach_chi_tiet):
    """
    Thuat toan Bien the Cai tien (Phu hop dieu kien thuc te cua mon hoc / doanh nghiep):
    Toi uu hoa giua Loi ich giam thieu rui ro va Chi phi / Do phuc tap trien khai (Cost-Benefit Ratio).
    Cong thuc: (Severity x Gap) / (Chi_Phi + 0.2 x Do_Phuc_Tap)
    Giup to chuc dat duoc 'Quick Wins' - giam rui ro nhanh nhat voi chi phi thap nhat.
    """
    cac_khoang_cach = [c for c in danh_sach_chi_tiet if c["gap"] > 0]
    
    lo_trinh = []
    for item in cac_khoang_cach:
        muc_do = float(item["muc_do_nghiem_trong"])
        gap = float(item["gap"])
        chi_phi = float(item["chi_phi"])
        do_phuc_tap = float(item["do_phuc_tap"])
        
        # Mau so chi phi + he so phuc tap (tranh chia cho 0)
        mau_so = max(1.0, chi_phi + 0.2 * do_phuc_tap)
        diem_roi = round((muc_do * gap) / mau_so, 2)
        
        entry = dict(item)
        entry["diem_uu_tien_bien_the"] = diem_roi
        lo_trinh.append(entry)
        
    # Sap xep giam dan theo ty le loi ich / chi phi
    lo_trinh.sort(key=lambda x: (x["diem_uu_tien_bien_the"], x["muc_do_nghiem_trong"]), reverse=True)
    
    # Gan thu hang (Rank)
    for idx, item in enumerate(lo_trinh, start=1):
        item["thu_hang_bien_the"] = idx
        
    return lo_trinh

def so_sanh_hai_lo_trinh(danh_sach_chi_tiet):
    """So sanh doi chieu truc tiep thu tu uu tien giua Baseline va Bien the."""
    baseline = tao_lo_trinh_baseline(danh_sach_chi_tiet)
    bien_the = tao_lo_trinh_bien_the(danh_sach_chi_tiet)
    
    map_bien_the = {item["ma_kiem_soat"]: item for item in bien_the}
    
    bang_so_sanh = []
    for item_base in baseline:
        cid = item_base["ma_kiem_soat"]
        item_bt = map_bien_the[cid]
        
        chenh_lech_hang = item_base["thu_hang_baseline"] - item_bt["thu_hang_bien_the"]
        
        bang_so_sanh.append({
            "ma_kiem_soat": cid,
            "label_oscal": item_base["label_oscal"],
            "tieu_de": item_base["tieu_de"],
            "tru_cot": item_base["tru_cot"],
            "gap": item_base["gap"],
            "severity": item_base["muc_do_nghiem_trong"],
            "chi_phi": item_base["chi_phi"],
            "thu_hang_baseline": item_base["thu_hang_baseline"],
            "diem_baseline": item_base["diem_uu_tien_baseline"],
            "thu_hang_bien_the": item_bt["thu_hang_bien_the"],
            "diem_bien_the": item_bt["diem_uu_tien_bien_the"],
            "chenh_lech_hang": chenh_lech_hang  # >0: Bien the day len truoc (lam truoc), <0: lui lai sau
        })
        
    return bang_so_sanh, baseline, bien_the

if __name__ == "__main__":
    print("=== SO SANH LO TRINH KHAC PHUC: BASELINE (PAPER) VS BIEN THE CAI TIEN ===")
    catalog = tai_catalog_oscal()
    file_phong_van = os.path.join(os.path.dirname(os.path.dirname(__file__)), "data", "du_lieu_phong_van.json")
    danh_gia = danh_gia_hien_trang(file_phong_van, catalog)
    
    bang_so_sanh, lo_trinh_base, lo_trinh_bt = so_sanh_hai_lo_trinh(danh_gia["danh_sach_chi_tiet"])
    
    print(f"\n{'Ma OSCAL':<10} | {'Tru Cot':<12} | {'Gap':<5} | {'Nghiem Trong':<12} | {'Chi Phi':<8} | {'Hang Baseline':<14} | {'Hang Bien The':<14} | {'Giai Thich Thay Doi'}")
    print("-" * 115)
    for row in bang_so_sanh:
        thay_doi = "Giu nguyen"
        if row["chenh_lech_hang"] > 0:
            thay_doi = f"Day len +{row['chenh_lech_hang']} hang (Chi phi thap)"
        elif row["chenh_lech_hang"] < 0:
            thay_doi = f"Lui xuong {row['chenh_lech_hang']} hang (Chi phi qua dat)"
            
        print(f"{row['label_oscal']:<10} | {row['tru_cot']:<12} | {row['gap']:<5} | {row['severity']:<12} | {row['chi_phi']:<8} | {row['thu_hang_baseline']:<14} | {row['thu_hang_bien_the']:<14} | {thay_doi}")
