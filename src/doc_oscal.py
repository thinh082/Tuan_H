import json
import os
import sys

DEFAULT_OSCAL_PATH = os.path.join(
    os.path.dirname(os.path.dirname(__file__)),
    "data", "oscal-content", "nist.gov", "SP800-53", "rev5", "json",
    "NIST_SP-800-53_rev5_MODERATE-baseline-resolved-profile_catalog-min.json"
)

def tai_catalog_oscal(duong_dan=DEFAULT_OSCAL_PATH):
    """Doc va phan tich file catalog JSON cua NIST OSCAL."""
    if not os.path.exists(duong_dan):
        raise FileNotFoundError(f"Khong tim thay file NIST OSCAL tai: {duong_dan}")
    
    with open(duong_dan, "r", encoding="utf-8") as f:
        du_lieu = json.load(f)
        
    catalog = du_lieu.get("catalog", {})
    metadata = catalog.get("metadata", {})
    groups = catalog.get("groups", [])
    
    # Tao tu dien tra cuu nhanh theo control id
    danh_sach_controls = {}
    for group in groups:
        nhom_id = group.get("id", "")
        nhom_ten = group.get("title", "")
        for ctrl in group.get("controls", []):
            cid = ctrl.get("id", "").lower()
            danh_sach_controls[cid] = {
                "id": cid,
                "label": next((p.get("value") for p in ctrl.get("props", []) if p.get("name") == "label"), cid.upper()),
                "title": ctrl.get("title", ""),
                "family_id": nhom_id,
                "family_title": nhom_ten
            }
            
    return {
        "tieu_de": metadata.get("title", "NIST SP 800-53"),
        "phien_ban": metadata.get("version", "5.2.0"),
        "oscal_version": metadata.get("oscal-version", "1.2.3"),
        "tong_so_controls": len(danh_sach_controls),
        "controls": danh_sach_controls
    }

def tra_cuu_kiem_soat(catalog_data, ma_kiem_soat):
    """Tra cuu thong tin chi tiet cua 1 ma kiem soat trong NIST OSCAL."""
    cid = ma_kiem_soat.strip().lower()
    return catalog_data["controls"].get(cid, None)

if __name__ == "__main__":
    print("=== KIEM TRA MODULE DOC NIST OSCAL ===")
    ket_qua = tai_catalog_oscal()
    print(f"[*] Bo tieu chuan: {ket_qua['tieu_de']}")
    print(f"[*] Phien ban NIST: {ket_qua['phien_ban']} (OSCAL {ket_qua['oscal_version']})")
    print(f"[*] Tong so ma kiem soat da load: {ket_qua['tong_so_controls']}")
    
    # Thu tra cuu 3 ma dai dien
    cac_ma_thu = ["ia-2", "sc-7", "ac-2"]
    print("\n--- Tra cuu thu nghiem 3 ma kiem soat ---")
    for ma in cac_ma_thu:
        ctrl = tra_cuu_kiem_soat(ket_qua, ma)
        if ctrl:
            print(f" + [{ctrl['label']}] {ctrl['title']} (Nhom: {ctrl['family_title']})")
        else:
            print(f" - Khong tim thay ma: {ma}")
