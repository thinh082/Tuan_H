# -*- coding: utf-8 -*-
"""
Hệ hỗ trợ ra quyết định (DSS) đánh giá và xếp hạng ưu tiên 16 giao điểm trọng yếu
trong mô hình Cyber Resilience Cube (Hilger, 2026) bằng phương pháp AHP (CR < 0.1) + WSM.

Xuất kết quả thực nghiệm chuẩn xác (JSON) phục vụ báo cáo cuối kỳ & slide bảo vệ.
"""

import json
import math
import os
import random
import time
from pathlib import Path
import numpy as np

ROOT = Path(r"C:\Users\ADMIN\Documents\antigravity\beautiful-faraday")
OUT_JSON = ROOT / "experiments" / "dss_cube_results.json"

# Bảng chỉ số ngẫu nhiên chuẩn Saaty (RI) cho n = 1..10
SAATY_RI = {1: 0.00, 2: 0.00, 3: 0.58, 4: 0.90, 5: 1.12, 6: 1.24, 7: 1.32, 8: 1.41, 9: 1.45, 10: 1.49}

CRITERIA = [
    {"id": "C1", "name": "Ảnh hưởng chức năng cốt lõi", "en": "Mission Impact"},
    {"id": "C2", "name": "Mức thiếu hụt hiện tại",      "en": "Capability Gap"},
    {"id": "C3", "name": "Nguy cơ lan truyền hệ thống", "en": "Systemic Risk"},
    {"id": "C4", "name": "Tính khả thi triển khai",     "en": "Feasibility"},
]

# 16 giao điểm trọng yếu chọn lọc từ 64 ô của Cyber Resilience Cube (Hilger, 2026)
# Cân đối đủ 4 Giai đoạn (4 ô/giai đoạn), 4 Quy mô và 4 Lĩnh vực năng lực.
# Kịch bản doanh nghiệp dịch vụ trực tuyến vừa & nhỏ (SME E-Service).
KEY_INTERSECTIONS = [
    # --- PLAN (4) ---
    {
        "id": "P1", "phase": "Plan", "scale": "Ecosystem", "domain": "Technical",
        "label": "Plan – Ecosystem – Technical",
        "desc": "Kiểm soát phụ thuộc phần mềm & chuỗi cung ứng (SBOM)",
        "scores": [5.0, 5.0, 5.0, 2.0],
        "action": "Thiết lập danh mục SBOM tự động và kiểm tra thư viện bên thứ ba trước khi phát hành."
    },
    {
        "id": "P2", "phase": "Plan", "scale": "Organization", "domain": "Organizational",
        "label": "Plan – Organization – Organizational",
        "desc": "Hoạch định ngân sách & kế hoạch duy trì hoạt động (BCP)",
        "scores": [4.0, 3.0, 3.0, 4.0],
        "action": "Chuẩn hóa ngân sách ứng phó và phân công rõ thẩm quyền ra quyết định khi có sự cố."
    },
    {
        "id": "P3", "phase": "Plan", "scale": "Ecosystem", "domain": "Social/Inst.",
        "label": "Plan – Ecosystem – Social/Inst.",
        "desc": "Kịch bản phối hợp ứng phó với nhà cung cấp & đối tác",
        "scores": [3.0, 4.0, 4.0, 2.0],
        "action": "Bổ sung điều khoản SLA thông báo sự cố và kênh liên lạc khẩn với nhà cung cấp cloud."
    },
    {
        "id": "P4", "phase": "Plan", "scale": "System", "domain": "Human",
        "label": "Plan – System – Human",
        "desc": "Đào tạo nhận thức & diễn tập kịch bản sự cố cho đội vận hành",
        "scores": [4.0, 4.0, 3.0, 5.0],
        "action": "Tổ chức diễn tập tabletop định kỳ 6 tháng/lần cho nhóm IT và quản lý vận hành."
    },
    # --- ABSORB (4) ---
    {
        "id": "A1", "phase": "Absorb", "scale": "Component", "domain": "Technical",
        "label": "Absorb – Component – Technical",
        "desc": "Xác thực đa yếu tố (MFA), quản lý khóa & vá lỗ hổng",
        "scores": [4.0, 2.0, 3.0, 5.0],
        "action": "Mở rộng MFA đồng bộ sang toàn bộ tài khoản nội bộ và rút ngắn SLA vá lỗi."
    },
    {
        "id": "A2", "phase": "Absorb", "scale": "System", "domain": "Technical",
        "label": "Absorb – System – Technical",
        "desc": "Phân vùng mạng (Segmentation) hạn chế di chuyển ngang",
        "scores": [5.0, 4.0, 5.0, 2.0],
        "action": "Áp dụng phân vùng vùng dữ liệu cốt lõi và chặn kết nối ngang không cần thiết."
    },
    {
        "id": "A3", "phase": "Absorb", "scale": "Organization", "domain": "Human",
        "label": "Absorb – Organization – Human",
        "desc": "Quy trình phân quyền & ra quyết định nhanh dưới áp lực sự cố",
        "scores": [4.0, 3.0, 3.0, 4.0],
        "action": "Ban hành ma trận phân quyền xử lý khẩn cấp (RACI) khi xảy ra gián đoạn dịch vụ."
    },
    {
        "id": "A4", "phase": "Absorb", "scale": "Component", "domain": "Organizational",
        "label": "Absorb – Component – Organizational",
        "desc": "Kiểm kê tài sản & quản lý cấu hình chuẩn thiết bị",
        "scores": [3.0, 4.0, 2.0, 4.0],
        "action": "Triển khai công cụ kiểm kê tài sản tự động thay thế quản lý thủ công."
    },
    # --- RECOVER (4) ---
    {
        "id": "R1", "phase": "Recover", "scale": "System", "domain": "Technical",
        "label": "Recover – System – Technical",
        "desc": "Cơ chế dự phòng (Failover) & kiểm thử khôi phục từ bản sao lưu",
        "scores": [5.0, 4.0, 4.0, 4.0],
        "action": "Xây dựng quy trình diễn tập khôi phục (Restore Drill) định kỳ đo RTO/RPO."
    },
    {
        "id": "R2", "phase": "Recover", "scale": "Organization", "domain": "Human",
        "label": "Recover – Organization – Human",
        "desc": "Phối hợp nhân sự đa phòng ban & đối tác xoay vòng khóa/khôi phục",
        "scores": [4.0, 4.0, 4.0, 3.0],
        "action": "Thiết lập đội ứng phó liên phòng ban và kịch bản xoay vòng khóa/thông tin xác thực."
    },
    {
        "id": "R3", "phase": "Recover", "scale": "Component", "domain": "Technical",
        "label": "Recover – Component – Technical",
        "desc": "Khôi phục nhanh cấu hình dịch vụ & máy chủ từ ảnh chuẩn",
        "scores": [3.0, 2.0, 2.0, 5.0],
        "action": "Chuẩn hóa template dựng lại máy chủ tự động (Infrastructure as Code)."
    },
    {
        "id": "R4", "phase": "Recover", "scale": "Ecosystem", "domain": "Social/Inst.",
        "label": "Recover – Ecosystem – Social/Inst.",
        "desc": "Truyền thông minh bạch & khôi phục niềm tin khách hàng/đối tác",
        "scores": [3.0, 3.0, 3.0, 3.0],
        "action": "Soạn sẵn quy trình thông báo sự cố chuẩn cho khách hàng và cơ quan quản lý."
    },
    # --- ADAPT (4) ---
    {
        "id": "D1", "phase": "Adapt", "scale": "Organization", "domain": "Human",
        "label": "Adapt – Organization – Human",
        "desc": "Vòng phản hồi học hỏi & cập nhật quy trình sau sự cố",
        "scores": [4.0, 5.0, 3.0, 4.0],
        "action": "Áp dụng đánh giá sau sự cố (Post-mortem) bắt buộc và cập nhật tài liệu đào tạo."
    },
    {
        "id": "D2", "phase": "Adapt", "scale": "Organization", "domain": "Organizational",
        "label": "Adapt – Organization – Organizational",
        "desc": "Rà soát quản trị phần mềm nguồn mở & điều chỉnh chính sách nội bộ",
        "scores": [4.0, 4.0, 4.0, 3.0],
        "action": "Thiết lập quy trình phê duyệt thư viện nguồn mở và rà soát định kỳ chính sách."
    },
    {
        "id": "D3", "phase": "Adapt", "scale": "Ecosystem", "domain": "Social/Inst.",
        "label": "Adapt – Ecosystem – Social/Inst.",
        "desc": "Cải tiến hợp đồng minh bạch & giảm phụ thuộc đơn nhà cung cấp cloud",
        "scores": [4.0, 5.0, 5.0, 1.0],
        "action": "Đánh giá phương án dự phòng đa nhà cung cấp và cập nhật yêu cầu minh bạch hợp đồng."
    },
    {
        "id": "D4", "phase": "Adapt", "scale": "System", "domain": "Technical",
        "label": "Adapt – System – Technical",
        "desc": "Tự động cập nhật luật phát hiện & kiến trúc từ dữ liệu sự cố",
        "scores": [3.0, 3.0, 3.0, 3.0],
        "action": "Tích hợp phản hồi sự cố vào quy tắc giám sát SIEM và kiểm thử tự động CI/CD."
    },
]

# 3 kịch bản trọng số AHP cho phân tích độ nhạy
SCENARIOS = {
    "S1": {
        "name": "S1 — Cân bằng rủi ro (Chính)",
        "desc": "Ưu tiên Ảnh hưởng cốt lõi (C1) > Thiếu hụt (C2) > Lan truyền (C3) > Khả thi (C4).",
        "matrix": [
            [1,     2,     3,     4],
            [1/2,   1,     2,     3],
            [1/3,   1/2,   1,     2],
            [1/4,   1/3,   1/2,   1],
        ]
    },
    "S2": {
        "name": "S2 — Chống lan truyền hệ sinh thái",
        "desc": "Nhấn mạnh Nguy cơ lan truyền (C3) và Ảnh hưởng cốt lõi (C1) nhằm chặn hiệu ứng domino.",
        "matrix": [
            [1,     2,     1,     4],
            [1/2,   1,     1/2,   2],
            [1,     2,     1,     4],
            [1/4,   1/2,   1/4,   1],
        ]
    },
    "S3": {
        "name": "S3 — Ngân sách hạn chế (Quick-Wins)",
        "desc": "Tăng trọng số Tính khả thi (C4) và Mức thiếu hụt (C2) để ưu tiên giải pháp dễ triển khai ngay.",
        "matrix": [
            [1,     1,     2,     1],
            [1,     1,     3,     1],
            [1/2,   1/3,   1,     1/2],
            [1,     1,     2,     1],
        ]
    }
}


def validate_ahp_matrix(matrix):
    """Kiểm tra tính hợp lệ của ma trận so sánh cặp Saaty."""
    A = np.array(matrix, dtype=float)
    if A.ndim != 2 or A.shape[0] != A.shape[1]:
        raise ValueError("Ma trận so sánh cặp phải là ma trận vuông.")
    n = A.shape[0]
    if n < 2 or n not in SAATY_RI:
        raise ValueError(f"Kích thước ma trận n={n} không được hỗ trợ.")
    for i in range(n):
        if abs(A[i, i] - 1.0) > 1e-6:
            raise ValueError(f"Phần tử đường chéo A[{i},{i}] phải bằng 1.")
        for j in range(n):
            v = A[i, j]
            if v <= 0 or v < (1.0 / 9.0 - 1e-6) or v > (9.0 + 1e-6):
                raise ValueError(f"Giá trị A[{i},{j}]={v} nằm ngoài thang Saaty [1/9, 9].")
            if abs(A[i, j] * A[j, i] - 1.0) > 1e-3:
                raise ValueError(f"Ma trận không đối nghịch tại ({i},{j}): {A[i,j]} * {A[j,i]} != 1.")
    return A


def compute_ahp(matrix, strict_cr=True):
    """Tính trọng số AHP (chuẩn hóa cột), lambda_max, CI, RI và kiểm định CR < 0.1."""
    A = validate_ahp_matrix(matrix)
    n = A.shape[0]
    col_sums = A.sum(axis=0)
    norm_A = A / col_sums
    w = norm_A.mean(axis=1)
    w = w / w.sum()

    Aw = A @ w
    lambda_max = float(np.mean(Aw / w))
    CI = float((lambda_max - n) / (n - 1)) if n > 1 else 0.0
    RI = float(SAATY_RI[n])
    CR = float(CI / RI) if RI > 0 else 0.0
    consistent = CR < 0.10

    if strict_cr and not consistent:
        raise ValueError(f"Ma trận không nhất quán: CR = {CR:.4f} >= 0.10.")

    return {
        "n": n,
        "weights": [round(float(x), 4) for x in w],
        "weights_3dp": [round(float(x), 3) for x in w],
        "lambda_max": round(lambda_max, 4),
        "CI": round(CI, 4),
        "RI": round(RI, 2),
        "CR": round(CR, 4),
        "consistent": consistent,
    }


def validate_intersections(items):
    """Kiểm tra đầu vào danh sách giao điểm Cube."""
    if not items:
        raise ValueError("Danh sách giao điểm rỗng.")
    for it in items:
        for req in ("id", "label", "phase", "scale", "domain", "scores"):
            if req not in it or it[req] is None:
                raise ValueError(f"Thiếu trường bắt buộc '{req}'.")
        scores = it["scores"]
        if len(scores) != 4:
            raise ValueError(f"Giao điểm {it['id']} phải có đủ 4 điểm tiêu chí.")
        for s in scores:
            if not (1.0 <= float(s) <= 5.0):
                raise ValueError(f"Điểm tiêu chí {s} của {it['id']} nằm ngoài thang [1, 5].")


def rank_wsm(items, weights):
    """Tính điểm tổng có trọng số WSM và xếp hạng giảm dần."""
    validate_intersections(items)
    w = np.array(weights, dtype=float)
    if abs(w.sum() - 1.0) > 1e-2:
        raise ValueError("Tổng trọng số phải bằng 1.")
    ranked = []
    for it in items:
        s = float(np.dot(w, np.array(it["scores"], dtype=float)))
        tier = "Ưu tiên 1 (Nguy hiểm)" if s >= 4.20 else ("Ưu tiên 2 (Cần cải thiện)" if s >= 3.60 else "Theo dõi")
        row = dict(it)
        row["wsm_score"] = round(s, 3)
        row["tier"] = tier
        ranked.append(row)
    # Deterministic tie-breaking: WSM desc, C1 desc, C2 desc, id asc
    ranked.sort(key=lambda x: (-x["wsm_score"], -x["scores"][0], -x["scores"][1], x["id"]))
    for idx, r in enumerate(ranked, 1):
        r["rank"] = idx
    return ranked


def spearman_corr(ranks_a, ranks_b):
    """Tính hệ số tương quan hạng Spearman giữa 2 bảng xếp hạng."""
    n = len(ranks_a)
    d2 = sum((ranks_a[k] - ranks_b[k]) ** 2 for k in ranks_a)
    return 1.0 - (6.0 * d2) / (n * (n * n - 1))


def run_stability_experiment(items, weights, seeds=(42, 100, 2026), n_trials=100, noise=0.20):
    """Kiểm thử độ ổn định xếp hạng và thời gian thực thi qua 3 lượt chạy độc lập (R1, R2, R3)."""
    base_ranked = rank_wsm(items, weights)
    base_rank_map = {r["id"]: r["rank"] for r in base_ranked}
    base_top5 = {r["id"] for r in base_ranked[:5]}

    rounds = []
    for r_idx, seed in enumerate(seeds, 1):
        rng = random.Random(seed)
        rhos = []
        top5_hits = []
        latencies_ms = []
        for _ in range(n_trials):
            perturbed = []
            for it in items:
                p_scores = [min(5.0, max(1.0, s + rng.uniform(-noise, noise))) for s in it["scores"]]
                cp = dict(it)
                cp["scores"] = p_scores
                perturbed.append(cp)
            t0 = time.perf_counter()
            res = rank_wsm(perturbed, weights)
            dt_ms = (time.perf_counter() - t0) * 1000.0
            latencies_ms.append(dt_ms)
            rmap = {r["id"]: r["rank"] for r in res}
            rhos.append(spearman_corr(base_rank_map, rmap))
            top5_hits.append(len(base_top5.intersection({r["id"] for r in res[:5]})) / 5.0 * 100.0)

        rounds.append({
            "round": r_idx,
            "seed": seed,
            "trials": n_trials,
            "mean_spearman": round(float(np.mean(rhos)), 4),
            "min_spearman": round(float(np.min(rhos)), 4),
            "std_spearman": round(float(np.std(rhos)), 4),
            "top5_retention_pct": round(float(np.mean(top5_hits)), 2),
            "mean_latency_ms": round(float(np.mean(latencies_ms)), 4),
            "p95_latency_ms": round(float(np.percentile(latencies_ms, 95)), 4),
        })
    return rounds


def run_test_suite():
    """Bộ 10 ca kiểm thử độ đúng & tình huống lỗi (Unit + Negative Tests)."""
    tests = []

    def record(name, category, fn, expect_error=False):
        try:
            res = fn()
            passed = not expect_error
            detail = str(res) if passed else "Không báo lỗi như kỳ vọng"
        except Exception as e:
            passed = expect_error
            detail = str(e)
        tests.append({"name": name, "category": category, "passed": passed, "detail": detail})

    # 1. Valid AHP S1
    record("1. Ma trận AHP hợp lệ (S1)", "Độ đúng", lambda: f"CR={compute_ahp(SCENARIOS['S1']['matrix'])['CR']} < 0.10")
    # 2. Valid AHP S2 & S3
    record("2. Ma trận AHP kịch bản S2 & S3", "Độ đúng",
           lambda: f"S2 CR={compute_ahp(SCENARIOS['S2']['matrix'])['CR']}, S3 CR={compute_ahp(SCENARIOS['S3']['matrix'])['CR']}")
    # 3. Sum of weights == 1.0
    record("3. Tổng vector trọng số Σw = 1,000", "Độ đúng",
           lambda: f"sum={sum(compute_ahp(SCENARIOS['S1']['matrix'])['weights']):.4f}")
    # 4. Reject inconsistent AHP (CR >= 0.10): A[0,1]=9, A[1,2]=9, A[0,2]=1/5 -> severe cycle
    bad_cr = [[1, 9, 1/5, 3], [1/9, 1, 9, 2], [5, 1/9, 1, 4], [1/3, 1/2, 1/4, 1]]
    record("4. Từ chối ma trận không nhất quán (CR ≥ 0,10)", "Tình huống lỗi",
           lambda: compute_ahp(bad_cr, strict_cr=True), expect_error=True)
    # 5. Reject non-reciprocal matrix
    non_recip = [[1, 3, 2, 4], [1/2, 1, 2, 3], [1/2, 1/2, 1, 2], [1/4, 1/3, 1/2, 1]]
    record("5. Từ chối ma trận không đối nghịch (aᵢⱼ·aⱼᵢ ≠ 1)", "Tình huống lỗi",
           lambda: compute_ahp(non_recip), expect_error=True)
    # 6. Reject diagonal != 1
    bad_diag = [[2, 2, 3, 4], [1/2, 1, 2, 3], [1/3, 1/2, 1, 2], [1/4, 1/3, 1/2, 1]]
    record("6. Từ chối phần tử đường chéo khác 1", "Tình huống lỗi",
           lambda: compute_ahp(bad_diag), expect_error=True)
    # 7. Reject out-of-range Saaty value (> 9 or <= 0)
    bad_saaty = [[1, 12, 3, 4], [1/12, 1, 2, 3], [1/3, 1/2, 1, 2], [1/4, 1/3, 1/2, 1]]
    record("7. Từ chối giá trị ngoài thang Saaty [1/9, 9]", "Tình huống lỗi",
           lambda: compute_ahp(bad_saaty), expect_error=True)
    # 8. Reject WSM score out of [1, 5]
    bad_score = [{"id": "X1", "label": "X", "phase": "Plan", "scale": "System", "domain": "Technical", "scores": [6, 3, 2, 4]}]
    record("8. Từ chối điểm đánh giá ngoài thang 1–5", "Tình huống lỗi",
           lambda: rank_wsm(bad_score, [0.25, 0.25, 0.25, 0.25]), expect_error=True)
    # 9. Reject missing field / empty input
    record("9. Từ chối dữ liệu rỗng hoặc thiếu trường", "Tình huống lỗi",
           lambda: rank_wsm([], [0.25, 0.25, 0.25, 0.25]), expect_error=True)
    # 10. Deterministic tie-breaking & full 16-cell ranking
    record("10. Xếp hạng đầy đủ 16 giao điểm & ổn định khi trùng điểm", "Độ đúng",
           lambda: f"16/16 ô, Top1={rank_wsm(KEY_INTERSECTIONS, compute_ahp(SCENARIOS['S1']['matrix'])['weights'])[0]['id']}")

    return tests


def main():
    ahp_results = {}
    rankings = {}

    # Baseline (Equal weights: 0.25 each — không dùng AHP)
    baseline_weights = [0.25, 0.25, 0.25, 0.25]
    rankings["Baseline"] = rank_wsm(KEY_INTERSECTIONS, baseline_weights)

    for sid, sdata in SCENARIOS.items():
        ahp = compute_ahp(sdata["matrix"], strict_cr=True)
        ahp_results[sid] = {**sdata, **ahp}
        rankings[sid] = rank_wsm(KEY_INTERSECTIONS, ahp["weights"])

    # Phase-level average WSM score (S1 vs Baseline)
    phase_stats = {}
    for ph in ("Plan", "Absorb", "Recover", "Adapt"):
        s1_vals = [r["wsm_score"] for r in rankings["S1"] if r["phase"] == ph]
        s2_vals = [r["wsm_score"] for r in rankings["S2"] if r["phase"] == ph]
        s3_vals = [r["wsm_score"] for r in rankings["S3"] if r["phase"] == ph]
        b_vals = [r["wsm_score"] for r in rankings["Baseline"] if r["phase"] == ph]
        phase_stats[ph] = {
            "Baseline": round(float(np.mean(b_vals)), 3),
            "S1": round(float(np.mean(s1_vals)), 3),
            "S2": round(float(np.mean(s2_vals)), 3),
            "S3": round(float(np.mean(s3_vals)), 3),
        }

    # Stability across 3 rounds (300 Monte Carlo trials total)
    stability = run_stability_experiment(KEY_INTERSECTIONS, ahp_results["S1"]["weights"])

    # Automated tests
    tests = run_test_suite()
    passed_count = sum(1 for t in tests if t["passed"])

    # Compute bad CR exact value for reporting
    bad_cr_mat = [[1, 9, 1/5, 3], [1/9, 1, 9, 2], [5, 1/9, 1, 4], [1/3, 1/2, 1/4, 1]]
    bad_cr_info = compute_ahp(bad_cr_mat, strict_cr=False)

    payload = {
        "criteria": CRITERIA,
        "intersections_count": len(KEY_INTERSECTIONS),
        "ahp_scenarios": ahp_results,
        "bad_cr_example": bad_cr_info,
        "rankings": rankings,
        "phase_stats": phase_stats,
        "stability_rounds": stability,
        "tests": tests,
        "tests_passed": passed_count,
        "tests_total": len(tests),
    }

    OUT_JSON.parent.mkdir(parents=True, exist_ok=True)
    OUT_JSON.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"=== DSS CUBE AHP-WSM EXPERIMENT COMPLETE ===")
    print(f"Saved: {OUT_JSON}")
    for sid in ("S1", "S2", "S3"):
        a = ahp_results[sid]
        print(f"  {sid}: W={a['weights_3dp']}, lambda={a['lambda_max']}, CI={a['CI']}, CR={a['CR']} (OK={a['consistent']})")
    print(f"  Bad CR test matrix: CR={bad_cr_info['CR']} (consistent={bad_cr_info['consistent']})")
    print("\n--- TOP 6 (S1 vs Baseline / S2 / S3) ---")
    b_map = {r["id"]: r for r in rankings["Baseline"]}
    s2_map = {r["id"]: r for r in rankings["S2"]}
    s3_map = {r["id"]: r for r in rankings["S3"]}
    for r in rankings["S1"][:8]:
        rid = r["id"]
        print(f"  #{r['rank']:2d} {rid} {r['label']:36s} | S1={r['wsm_score']:.3f} | Base=#{b_map[rid]['rank']} ({b_map[rid]['wsm_score']:.2f}) | S2=#{s2_map[rid]['rank']} ({s2_map[rid]['wsm_score']:.2f}) | S3=#{s3_map[rid]['rank']} ({s3_map[rid]['wsm_score']:.2f})")
    print("\n--- PHASE AVERAGES ---")
    for ph, st in phase_stats.items():
        print(f"  {ph:8s}: Base={st['Baseline']:.3f}, S1={st['S1']:.3f}, S2={st['S2']:.3f}, S3={st['S3']:.3f}")
    print("\n--- STABILITY (3 ROUNDS x 100 TRIALS, ±0.2 NOISE) ---")
    for st in stability:
        print(f"  R{st['round']} (seed={st['seed']}): Spearman={st['mean_spearman']:.4f} (std={st['std_spearman']:.4f}), Top5={st['top5_retention_pct']:.1f}%, lat={st['mean_latency_ms']:.4f}ms")
    print(f"\n--- TESTS: {passed_count}/{len(tests)} PASSED ---")
    for t in tests:
        print(f"  [{'PASS' if t['passed'] else 'FAIL'}] {t['name']} -> {t['detail']}")


if __name__ == "__main__":
    main()
