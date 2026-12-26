# -*- coding: utf-8 -*-
"""
Do an Giua Ky: Zero Trust Maturity Assessment cho doanh nghiep nho gia lap
Sinh vien: Nguyen Hoang Tuan - MSSV: 1150070049
"""

import json
import os

def main():
    file_path = os.path.join(os.path.dirname(__file__), "du_lieu_phong_van.json")
    if not os.path.exists(file_path):
        file_path = "du_lieu_phong_van.json"

    with open(file_path, "r", encoding="utf-8") as f:
        data = json.load(f)

    he_so = {
        "dat": 1.0,
        "mot_phan": 0.5,
        "chua_dat": 0.2
    }

    tru_cot_list = ["Identity", "Device", "Network", "Application", "Data"]
    ket_qua = {tc: {"diem": 0.0, "muc_tieu": 0.0, "so_luong": 0} for tc in tru_cot_list}

    for item in data.get("danh_sach_kiem_soat", []):
        tc = item.get("tru_cot", "Identity")
        target = float(item.get("muc_tieu", 5.0))
        status = item.get("trang_thai", "chua_dat")
        score = round(max(1.0, target * he_so.get(status, 0.2)), 2)

        if tc in ket_qua:
            ket_qua[tc]["diem"] += score
            ket_qua[tc]["muc_tieu"] += target
            ket_qua[tc]["so_luong"] += 1

    for tc in tru_cot_list:
        info = ket_qua[tc]
        if info["so_luong"] > 0:
            avg_diem = round(info["diem"] / info["so_luong"], 2)
            avg_target = round(info["muc_tieu"] / info["so_luong"], 2)
            print(f"{tc}: {avg_diem} - {avg_target}")

if __name__ == "__main__":
    main()
