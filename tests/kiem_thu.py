import unittest
import os
import sys
import json

# Them duong dan src vao sys.path
sys.path.append(os.path.join(os.path.dirname(os.path.dirname(__file__)), "src"))

from doc_oscal import tai_catalog_oscal, tra_cuu_kiem_soat
from cham_diem import tinh_diem_kiem_soat, danh_gia_hien_trang
from lo_trinh import tao_lo_trinh_baseline, tao_lo_trinh_bien_the
from chay_thuc_nghiem import tao_bien_the_du_lieu_phong_van

class KiemThuHeThong(unittest.TestCase):
    
    @classmethod
    def setUpClass(cls):
        cls.catalog = tai_catalog_oscal()
        cls.duong_dan_goc = os.path.dirname(os.path.dirname(__file__))
        cls.file_phong_van = os.path.join(cls.duong_dan_goc, "data", "du_lieu_phong_van.json")
        
    def test_01_doc_oscal_catalog(self):
        """Kiem tra catalog NIST OSCAL duoc load day du va hop le."""
        self.assertGreater(self.catalog["tong_so_controls"], 100)
        # Kiem tra ma kiem soat cot loi ton tai
        ctrl_ia2 = tra_cuu_kiem_soat(self.catalog, "ia-2")
        self.assertIsNotNone(ctrl_ia2)
        self.assertIn("Authentication", ctrl_ia2["title"])
        
    def test_02_cong_thuc_cham_diem(self):
        """Kiem tra logic cham diem theo trang thai va gioi han [1.0, 5.0]."""
        # Truong hop dat
        item_dat = {"trang_thai": "dat", "muc_tieu": 5.0}
        diem, gap = tinh_diem_kiem_soat(item_dat)
        self.assertEqual(diem, 5.0)
        self.assertEqual(gap, 0.0)
        
        # Truong hop mot phan
        item_mot_phan = {"trang_thai": "mot_phan", "muc_tieu": 4.0}
        diem, gap = tinh_diem_kiem_soat(item_mot_phan)
        self.assertEqual(diem, 2.0)
        self.assertEqual(gap, 2.0)
        
        # Truong hop chua dat
        item_chua_dat = {"trang_thai": "chua_dat", "muc_tieu": 5.0}
        diem, gap = tinh_diem_kiem_soat(item_chua_dat)
        self.assertEqual(diem, 1.0)
        self.assertEqual(gap, 4.0)

    def test_03_negative_test_du_lieu_rong_hoac_loi(self):
        """Negative test: Kiem tra nem loi dung khi file phong van khong ton tai hoac rong."""
        with self.assertRaises(FileNotFoundError):
            danh_gia_hien_trang("duong_dan_khong_ton_tai_12345.json")

    def test_04_thuat_toan_baseline(self):
        """Kiem tra thuat toan Baseline sap xep dung theo Severity x Gap."""
        du_lieu_mau = [
            {"ma_kiem_soat": "c1", "label_oscal": "C1", "gap": 2.0, "muc_do_nghiem_trong": 3, "chi_phi": 1, "do_phuc_tap": 1}, # Diem = 6
            {"ma_kiem_soat": "c2", "label_oscal": "C2", "gap": 4.0, "muc_do_nghiem_trong": 5, "chi_phi": 4, "do_phuc_tap": 4}, # Diem = 20
        ]
        lo_trinh = tao_lo_trinh_baseline(du_lieu_mau)
        self.assertEqual(lo_trinh[0]["ma_kiem_soat"], "c2")
        self.assertEqual(lo_trinh[1]["ma_kiem_soat"], "c1")
        
    def test_05_thuat_toan_bien_the_chi_phi(self):
        """Kiem tra thuat toan Bien the uu tien bien phap co chi phi thap va ROI cao."""
        du_lieu_mau = [
            # C1: Giam rui ro tot (Severity 5 x Gap 3 = 15), Chi phi cuc re (1) -> Diem ROI = 15 / (1 + 0.2) = 12.5
            {"ma_kiem_soat": "c1", "label_oscal": "C1", "gap": 3.0, "muc_do_nghiem_trong": 5, "chi_phi": 1, "do_phuc_tap": 1},
            # C2: Giam rui ro rat cao (Severity 5 x Gap 4 = 20), nhung Chi phi qua dat (5) -> Diem ROI = 20 / (5 + 1.0) = 3.33
            {"ma_kiem_soat": "c2", "label_oscal": "C2", "gap": 4.0, "muc_do_nghiem_trong": 5, "chi_phi": 5, "do_phuc_tap": 5},
        ]
        lo_trinh = tao_lo_trinh_bien_the(du_lieu_mau)
        # Trong Bien the, C1 phai duoc day len dau tien vi chi phi re, dem lai Quick Win
        self.assertEqual(lo_trinh[0]["ma_kiem_soat"], "c1")
        self.assertEqual(lo_trinh[1]["ma_kiem_soat"], "c2")

    def test_06_tinh_tai_lap_seed_co_dinh(self):
        """Kiem tra tinh Reproducibility: Cung 1 seed thi random variation phai giong nhau 100%."""
        with open(self.file_phong_van, "r", encoding="utf-8") as f:
            du_lieu_goc = json.load(f)
            
        bien_the_1 = tao_bien_the_du_lieu_phong_van(du_lieu_goc, seed_val=42)
        bien_the_2 = tao_bien_the_du_lieu_phong_van(du_lieu_goc, seed_val=42)
        self.assertEqual(bien_the_1, bien_the_2)

if __name__ == "__main__":
    unittest.main()
