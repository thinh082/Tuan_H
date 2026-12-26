# -*- coding: utf-8 -*-
"""
Tạo 4 hình minh họa độ phân giải cao (300 DPI) cho báo cáo tiểu luận cuối môn:
- hinh_3_2_quy_trinh.png: Sơ đồ quy trình 4 bước của hệ hỗ trợ ra quyết định (có nhánh kiểm tra CR < 0,10)
- hinh_4_1_bieu_do_so_sanh.png: Biểu đồ cột ghép so sánh điểm có trọng số AHP và trung bình đều (8 ô)
- hinh_4_2_ket_qua_xep_hang.png: Ảnh chụp kết quả chạy thực tế phần tính AHP và xếp hạng 8 ô
- hinh_4_3_kiem_tra_loi.png: Ảnh chụp kết quả kiểm tra ma trận mâu thuẫn và nhập ngoài thang đo
"""

import os
import subprocess
import sys
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "cube-dss-cli"))
import dss_cli  # noqa: E402

OUT_DIR = ROOT / "tmp" / "report_figs"
OUT_DIR.mkdir(parents=True, exist_ok=True)

FONT_REG = r"C:\Windows\Fonts\times.ttf"
FONT_BOLD = r"C:\Windows\Fonts\timesbd.ttf"
FONT_ITAL = r"C:\Windows\Fonts\timesi.ttf"
FONT_MONO = r"C:\Windows\Fonts\consola.ttf"
FONT_MONOB = r"C:\Windows\Fonts\consolab.ttf"


def fn(size, bold=False, italic=False):
    p = FONT_BOLD if bold else (FONT_ITAL if italic else FONT_REG)
    return ImageFont.truetype(p, size)


def draw_centered_multiline(draw, box, lines, font, fill=(0, 0, 0), spacing=6):
    x1, y1, x2, y2 = box
    heights = []
    for ln in lines:
        bb = font.getbbox(ln)
        heights.append(bb[3] - bb[1])
    total_h = sum(heights) + spacing * (len(lines) - 1)
    cy = y1 + (y2 - y1 - total_h) // 2
    for ln, lh in zip(lines, heights):
        w = font.getlength(ln)
        draw.text((x1 + (x2 - x1 - w) / 2, cy), ln, fill=fill, font=font)
        cy += lh + spacing


def draw_arrow(draw, x1, y1, x2, y2, color=(30, 30, 30), width=4, head=14):
    draw.line([(x1, y1), (x2, y2)], fill=color, width=width)
    if x2 > x1 and y1 == y2:
        pts = [(x2, y2), (x2 - head, y2 - head // 2 - 2), (x2 - head, y2 + head // 2 + 2)]
    elif x2 < x1 and y1 == y2:
        pts = [(x2, y2), (x2 + head, y2 - head // 2 - 2), (x2 + head, y2 + head // 2 + 2)]
    elif y2 > y1 and x1 == x2:
        pts = [(x2, y2), (x2 - head // 2 - 2, y2 - head), (x2 + head // 2 + 2, y2 - head)]
    else:
        pts = [(x2, y2), (x2 - head // 2 - 2, y2 + head), (x2 + head // 2 + 2, y2 + head)]
    draw.polygon(pts, fill=color)


def make_hinh_3_2():
    """Sơ đồ quy trình 4 bước có nhánh kiểm tra độ nhất quán CR < 0,10."""
    W, H = 1900, 760
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)

    f_title = fn(30, bold=True)
    f_box_b = fn(25, bold=True)
    f_box = fn(23)
    f_lbl = fn(22, bold=True)
    f_sub = fn(21, italic=True)

    # Top 4 step boxes
    boxes = [
        (55, 95, 425, 295, ["Bước 1", "Chọn 8 ô trọng yếu", "trong mô hình 64 ô"]),
        (505, 95, 875, 295, ["Bước 2", "Chấm điểm 4 tiêu chí", "(thang điểm 1 đến 5)"]),
        (955, 95, 1345, 295, ["Bước 3", "So sánh tiêu chí AHP", "và tính trọng số"]),
        (1445, 95, 1845, 295, ["Bước 4", "Tính tổng điểm có trọng số,", "xếp hạng và đề xuất xử lý"]),
    ]

    for idx, (x1, y1, x2, y2, lines) in enumerate(boxes):
        fill_c = (242, 246, 252) if idx in (2, 3) else (255, 255, 255)
        d.rounded_rectangle([x1, y1, x2, y2], radius=14, fill=fill_c, outline=(25, 25, 25), width=3)
        # Step header band
        d.rectangle([x1 + 3, y1 + 3, x2 - 3, y1 + 56], fill=(230, 238, 248))
        d.line([(x1, y1 + 56), (x2, y1 + 56)], fill=(25, 25, 25), width=2)
        bw = f_box_b.getlength(lines[0])
        d.text((x1 + (x2 - x1 - bw) / 2, y1 + 14), lines[0], fill=(0, 0, 0), font=f_box_b)
        draw_centered_multiline(d, (x1 + 14, y1 + 66, x2 - 14, y2 - 10), lines[1:], f_box, fill=(20, 20, 20), spacing=10)

    # Arrows 1->2, 2->3
    draw_arrow(d, 425, 195, 502, 195)
    draw_arrow(d, 875, 195, 952, 195)

    # Decision diamond below Step 3: CR < 0,10? (shifted slightly right so return arrow at x=980 clears cleanly)
    cx, cy = 1200, 480
    dx, dy = 165, 95
    diamond = [(cx, cy - dy), (cx + dx, cy), (cx, cy + dy), (cx - dx, cy)]
    d.polygon(diamond, fill=(255, 252, 240), outline=(25, 25, 25), width=3)
    draw_centered_multiline(d, (cx - 120, cy - 50, cx + 120, cy + 50), ["Kiểm tra nhất quán", "CR < 0,10 ?"], f_box_b, fill=(0, 0, 0), spacing=8)

    # Arrow from Step 3 down to Diamond
    draw_arrow(d, 1200, 295, 1200, cy - dy - 2)

    # Branch "Đạt (CR < 0,10)" -> right then up to Step 4
    d.line([(cx + dx, cy), (1645, cy)], fill=(30, 95, 45), width=4)
    draw_arrow(d, 1645, cy, 1645, 298, color=(30, 95, 45), width=4)
    d.text((1390, cy - 38), "Đạt (CR < 0,10)", fill=(25, 95, 40), font=f_lbl)

    # Branch "Không đạt (CR ≥ 0,10)" -> left to adjustment box -> cleanly up at x=980 (outside diamond x>=1035)
    adj_box = (430, 415, 860, 545)
    d.rounded_rectangle(adj_box, radius=12, fill=(253, 242, 242), outline=(140, 35, 35), width=3)
    draw_centered_multiline(
        d, adj_box,
        ["Cảnh báo đánh giá mâu thuẫn", "Điều chỉnh lại bảng so sánh cặp"],
        f_box, fill=(120, 25, 25), spacing=8
    )
    draw_arrow(d, cx - dx, cy, adj_box[2] + 3, cy, color=(140, 35, 35), width=4)
    d.text((885, cy - 38), "Không đạt", fill=(140, 35, 35), font=f_lbl)

    # Loop back from top of adjustment box cleanly above the "Không đạt" arrow into Step 3 (zero crossings)
    d.line([(720, 415), (720, 358), (1040, 358)], fill=(140, 35, 35), width=3)
    draw_arrow(d, 1040, 358, 1040, 298, color=(140, 35, 35), width=3)
    d.text((435, 565), "Nhập lại bảng so sánh hợp lý hơn trước khi xếp hạng", fill=(90, 40, 40), font=f_sub)

    out = OUT_DIR / "hinh_3_2_quy_trinh.png"
    img.save(out, dpi=(300, 300))
    print("Saved", out)


def make_hinh_4_1():
    """Biểu đồ cột ghép 300 DPI so sánh điểm có trọng số AHP với trung bình đều cho 8 ô."""
    data = dss_cli.doc_du_lieu()
    kq = dss_cli.tinh_ahp(data["ma_tran_ahp"])
    ranked = dss_cli.xep_hang_uu_tien(data["giao_diem"], kq["trong_so"])

    W, H = 1950, 1080
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)

    f_title = fn(34, bold=True)
    f_ax = fn(24, bold=True)
    f_tick = fn(22)
    f_val = fn(21, bold=True)
    f_leg = fn(24)

    title = "So sánh điểm ưu tiên có trọng số (AHP) với tính trung bình đều của 8 ô"
    tw = f_title.getlength(title)
    d.text(((W - tw) / 2, 32), title, fill=(0, 0, 0), font=f_title)

    # Plot area
    px1, py1, px2, py2 = 175, 125, 1875, 865
    y_max = 5.4

    # Horizontal gridlines & Y ticks
    for tick in [0, 1, 2, 3, 4, 5]:
        y = int(py2 - (tick / y_max) * (py2 - py1))
        d.line([(px1, y), (px2, y)], fill=(215, 215, 215) if tick > 0 else (40, 40, 40), width=2 if tick > 0 else 3)
        lbl = f"{tick},0"
        lw = f_tick.getlength(lbl)
        d.text((px1 - lw - 18, y - 14), lbl, fill=(30, 30, 30), font=f_tick)

    # Threshold line 4,20 (Ưu tiên cao)
    y_420 = int(py2 - (4.20 / y_max) * (py2 - py1))
    for x_dash in range(px1, px2, 22):
        d.line([(x_dash, y_420), (min(x_dash + 12, px2), y_420)], fill=(150, 50, 50), width=2)
    d.text((px2 - 265, y_420 - 30), "Ngưỡng ưu tiên cao (4,20)", fill=(150, 45, 45), font=fn(20, italic=True))

    # Y axis line
    d.line([(px1, py1), (px1, py2)], fill=(40, 40, 40), width=3)

    # Rotated Y axis label
    ylbl_img = Image.new("RGBA", (420, 60), (255, 255, 255, 0))
    yd = ImageDraw.Draw(ylbl_img)
    ytxt = "Điểm đánh giá ưu tiên (thang 1 đến 5)"
    yd.text((10, 10), ytxt, fill=(0, 0, 0), font=f_ax)
    ylbl_rot = ylbl_img.rotate(90, expand=True)
    img.paste(ylbl_rot, (32, (py1 + py2) // 2 - 210), ylbl_rot)

    # Bars
    n = len(ranked)
    gw = (px2 - px1) / n
    bw = 68
    gap = 12

    col_ahp = (47, 85, 151)     # Xanh dương đậm (nổi rõ cả khi in đen trắng)
    col_avg = (146, 180, 118)   # Xanh lá dịu hơn (độ sáng khác biệt rõ khi in xám)

    for i, o in enumerate(ranked):
        gx_center = px1 + (i + 0.5) * gw
        x_a1 = int(gx_center - bw - gap / 2)
        x_a2 = x_a1 + bw
        x_b1 = int(gx_center + gap / 2)
        x_b2 = x_b1 + bw

        # AHP bar
        h_a = int((o["diem_uu_tien"] / y_max) * (py2 - py1))
        d.rectangle([x_a1, py2 - h_a, x_a2, py2], fill=col_ahp, outline=(25, 45, 85), width=2)
        va_txt = f"{o['diem_uu_tien']:.2f}".replace(".", ",")
        vaw = f_val.getlength(va_txt)
        vx_a = x_a1 + (bw - vaw) / 2
        vy_a = py2 - h_a - 32
        d.rectangle([vx_a - 4, vy_a - 2, vx_a + vaw + 4, vy_a + 24], fill=(255, 255, 255))
        d.text((vx_a, vy_a), va_txt, fill=(25, 45, 95), font=f_val)

        # Average bar
        h_b = int((o["tb"] / y_max) * (py2 - py1))
        d.rectangle([x_b1, py2 - h_b, x_b2, py2], fill=col_avg, outline=(55, 90, 40), width=2)
        # Subtle diagonal hatch on average bar so B&W printing distinguishes effortlessly
        for hy in range(py2 - h_b + 10, py2, 18):
            d.line([(x_b1 + 2, hy), (x_b2 - 2, max(py2 - h_b + 2, hy - 18))], fill=(95, 130, 70), width=1)
        vb_txt = f"{o['tb']:.2f}".replace(".", ",")
        vbw = f_val.getlength(vb_txt)
        vx_b = x_b1 + (bw - vbw) / 2
        vy_b = py2 - h_b - 32
        d.rectangle([vx_b - 4, vy_b - 2, vx_b + vbw + 4, vy_b + 24], fill=(255, 255, 255))
        d.text((vx_b, vy_b), vb_txt, fill=(45, 85, 35), font=f_val)

        # Category labels (2 lines: Mã ô + Giai đoạn)
        phase = o["ten"].split(" – ")[0]
        l1 = o["ma"]
        l2 = f"({phase})"
        d.text((gx_center - fn(23, bold=True).getlength(l1) / 2, py2 + 14), l1, fill=(0, 0, 0), font=fn(23, bold=True))
        d.text((gx_center - f_tick.getlength(l2) / 2, py2 + 46), l2, fill=(55, 55, 55), font=f_tick)

    # Legend centered at bottom
    ly = 965
    d.rectangle([450, ly, 492, ly + 28], fill=col_ahp, outline=(25, 45, 85), width=2)
    d.text((508, ly - 2), "Tính điểm có trọng số (AHP)", fill=(0, 0, 0), font=f_leg)

    d.rectangle([975, ly, 1017, ly + 28], fill=col_avg, outline=(55, 90, 40), width=2)
    d.text((1033, ly - 2), "Tính trung bình đều (không trọng số)", fill=(0, 0, 0), font=f_leg)

    out = OUT_DIR / "hinh_4_1_bieu_do_so_sanh.png"
    img.save(out, dpi=(300, 300))
    print("Saved", out)


def render_console_shot(title_bar, lines, out_path):
    """Tạo ảnh chụp màn hình kết quả chạy thực tế sạch sẽ (không dính tên máy/đường dẫn cá nhân)."""
    f_hdr = ImageFont.truetype(FONT_MONOB, 22)
    f_txt = ImageFont.truetype(FONT_MONO, 21)

    pad_x, pad_y = 32, 26
    lh = 30
    max_w = max(int(f_txt.getlength(ln)) for ln in lines)
    W = max(1380, max_w + 2 * pad_x)
    H = 54 + 2 * pad_y + len(lines) * lh

    img = Image.new("RGB", (W, H), (248, 249, 250))
    d = ImageDraw.Draw(img)
    # Border & light header bar
    d.rectangle([0, 0, W - 1, H - 1], outline=(160, 165, 175), width=3)
    d.rectangle([3, 3, W - 4, 52], fill=(232, 236, 242))
    d.line([(3, 52), (W - 4, 52)], fill=(180, 185, 195), width=2)
    d.text((pad_x, 15), title_bar, fill=(25, 35, 50), font=f_hdr)

    cy = 52 + pad_y
    for ln in lines:
        col = (20, 20, 20)
        if "HỢP LỆ (CR nhỏ hơn" in ln:
            col = (20, 110, 45)
        elif "KHÔNG HỢP LỆ" in ln or "chưa phù hợp" in ln:
            col = (165, 30, 30)
        elif ln.startswith("===") or ln.startswith("Đề xuất"):
            col = (25, 65, 130)
        d.text((pad_x, cy), ln, fill=col, font=f_txt)
        cy += lh

    img.save(out_path, dpi=(300, 300))
    print("Saved", out_path)


def make_hinh_4_2_and_4_3():
    """Chạy thật chương trình hỗ trợ và chụp kết quả (đã lọc sạch đường dẫn cá nhân)."""
    cwd = str(ROOT / "cube-dss-cli")
    env = dict(os.environ, PYTHONIOENCODING="utf-8")

    # Hình 4.2: ahp hợp lệ + xephang
    p1 = subprocess.run([sys.executable, "dss_cli.py", "ahp"], cwd=cwd, capture_output=True, text=True, encoding="utf-8", env=env)
    p2 = subprocess.run([sys.executable, "dss_cli.py", "xephang"], cwd=cwd, capture_output=True, text=True, encoding="utf-8", env=env)
    lines_42 = [ln.rstrip() for ln in p1.stdout.strip().splitlines()] + [""] + [ln.rstrip() for ln in p2.stdout.strip().splitlines()]
    render_console_shot(
        "Kết quả chạy thực tế: Tính trọng số AHP và xếp hạng 8 ô trọng yếu",
        lines_42,
        OUT_DIR / "hinh_4_2_ket_qua_xep_hang.png",
    )

    # Hình 4.3: ahp --loi + nhaptay thử nhập số 10 rồi dừng
    p3 = subprocess.run([sys.executable, "dss_cli.py", "ahp", "--loi"], cwd=cwd, capture_output=True, text=True, encoding="utf-8", env=env)
    p4 = subprocess.run(
        [sys.executable, "dss_cli.py", "nhaptay"],
        input="10\n2\n3\n4\n2\n3\n2\n",
        cwd=cwd, capture_output=True, text=True, encoding="utf-8", env=env
    )
    # Trích riêng phần thông báo nhắc nhập lại khi nhập 10 từ lần chạy thứ 2
    p4_lines = [ln.rstrip() for ln in p4.stdout.strip().splitlines()]
    cut_p4 = []
    for ln in p4_lines:
        cut_p4.append(ln)
        if "Giá trị chưa phù hợp" in ln:
            break
    lines_43 = (
        ["[Lần chạy 1: Kiểm tra bảng so sánh bị mâu thuẫn]"]
        + [ln.rstrip() for ln in p3.stdout.strip().splitlines()]
        + ["", "[Lần chạy 2: Kiểm tra nhập giá trị 10 vượt ngoài thang 1/9 đến 9]"]
        + cut_p4[:6]
    )
    render_console_shot(
        "Kết quả kiểm tra 2 tình huống đánh giá không hợp lệ (2 lần chạy độc lập)",
        lines_43,
        OUT_DIR / "hinh_4_3_kiem_tra_loi.png",
    )


def make_hinh_3_3_cay_ahp():
    """Sơ đồ cấu trúc phân tầng 3 lớp của mô hình ra quyết định AHP (Mục tiêu - 4 Tiêu chí - 8 Ô)."""
    W, H = 1950, 920
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)

    f_lbl = fn(22, bold=True)
    f_box_b = fn(23, bold=True)
    f_box = fn(20)
    f_small = fn(19, italic=True)

    # Left tier labels
    tiers = [
        (80, 175, "Tầng 1:\nMục tiêu"),
        (335, 455, "Tầng 2:\n4 Tiêu chí"),
        (635, 815, "Tầng 3:\n8 Ô trọng yếu"),
    ]
    for y1, y2, txt in tiers:
        d.rounded_rectangle([25, y1, 215, y2], radius=10, fill=(244, 246, 249), outline=(140, 150, 165), width=2)
        draw_centered_multiline(d, (30, y1, 210, y2), txt.split("\n"), f_lbl, fill=(35, 45, 65), spacing=6)

    # Tier 1: Goal box
    g_box = (555, 72, 1625, 182)
    d.rounded_rectangle(g_box, radius=14, fill=(230, 238, 248), outline=(35, 65, 115), width=3)
    draw_centered_multiline(
        d, g_box,
        ["XẾP HẠNG ƯU TIÊN CÁC Ô ĐANG YẾU VÀ NGUY HIỂM NHẤT", "TRONG MÔ HÌNH KHỐI CHỐNG CHỊU MẠNG"],
        f_box_b, fill=(15, 35, 70), spacing=8
    )

    # Tier 2: 4 Criteria boxes
    c_specs = [
        ("C1: Ảnh hưởng", "hoạt động cốt lõi", "(Trọng số: 46,6%)"),
        ("C2: Mức độ", "thiếu hụt hiện tại", "(Trọng số: 27,7%)"),
        ("C3: Nguy cơ", "lan truyền sự cố", "(Trọng số: 16,1%)"),
        ("C4: Tính khả thi", "triển khai", "(Trọng số: 9,6%)"),
    ]
    c_centers = []
    cw, ch = 365, 130
    c_start_x = 265
    c_gap = 58
    cy1, cy2 = 330, 330 + ch
    for i, lines in enumerate(c_specs):
        x1 = c_start_x + i * (cw + c_gap)
        x2 = x1 + cw
        cx = (x1 + x2) // 2
        c_centers.append(cx)
        d.rounded_rectangle([x1, cy1, x2, cy2], radius=12, fill=(248, 250, 253), outline=(45, 85, 145), width=3)
        draw_centered_multiline(d, (x1 + 10, cy1 + 8, x2 - 10, cy2 - 8), list(lines), f_box, fill=(20, 20, 20), spacing=6)

    # Connect Tier 1 -> Tier 2 via clean bus bar
    g_cx = (g_box[0] + g_box[2]) // 2
    bus1_y = 255
    d.line([(g_cx, g_box[3]), (g_cx, bus1_y)], fill=(45, 75, 120), width=3)
    d.line([(c_centers[0], bus1_y), (c_centers[-1], bus1_y)], fill=(45, 75, 120), width=3)
    for cx in c_centers:
        draw_arrow(d, cx, bus1_y, cx, cy1 - 2, color=(45, 75, 120), width=3)

    # Tier 3: 8 Cell boxes grouped by 4 phases
    o_specs = [
        ("Ô1", "Chuẩn bị", "Hệ sinh thái"),
        ("Ô2", "Chuẩn bị", "Hệ thống"),
        ("Ô3", "Chống chịu", "Hệ thống"),
        ("Ô4", "Chống chịu", "Thành phần"),
        ("Ô5", "Phục hồi", "Hệ thống"),
        ("Ô6", "Phục hồi", "Tổ chức"),
        ("Ô7", "Thích nghi", "Tổ chức"),
        ("Ô8", "Thích nghi", "Hệ sinh thái"),
    ]
    ow, oh = 182, 132
    o_start_x = 265
    o_gap = 25
    oy1, oy2 = 640, 640 + oh
    o_centers = []
    for i, (code, phase, scale) in enumerate(o_specs):
        x1 = o_start_x + i * (ow + o_gap)
        x2 = x1 + ow
        ocx = (x1 + x2) // 2
        o_centers.append(ocx)
        fill_c = (238, 245, 236) if code in ("Ô1", "Ô3", "Ô5") else (255, 255, 255)
        edge_c = (45, 105, 55) if code in ("Ô1", "Ô3", "Ô5") else (90, 95, 105)
        d.rounded_rectangle([x1, oy1, x2, oy2], radius=10, fill=fill_c, outline=edge_c, width=2)
        d.rectangle([x1 + 2, oy1 + 2, x2 - 2, oy1 + 42], fill=(230, 238, 248) if code not in ("Ô1", "Ô3", "Ô5") else (216, 234, 212))
        d.line([(x1, oy1 + 42), (x2, oy1 + 42)], fill=edge_c, width=2)
        tw = f_box_b.getlength(code)
        d.text((x1 + (ow - tw) / 2, oy1 + 8), code, fill=(0, 0, 0), font=f_box_b)
        draw_centered_multiline(d, (x1 + 6, oy1 + 48, x2 - 6, oy2 - 6), [phase, scale], fn(18), fill=(25, 25, 25), spacing=6)

    # Connect Tier 2 -> Tier 3 via shared evaluation bus (clean, no spiderweb)
    bus2_y = 550
    for cx in c_centers:
        d.line([(cx, cy2), (cx, bus2_y)], fill=(90, 100, 115), width=2)
    d.line([(min(c_centers[0], o_centers[0]), bus2_y), (max(c_centers[-1], o_centers[-1]), bus2_y)], fill=(90, 100, 115), width=3)
    for ocx in o_centers:
        draw_arrow(d, ocx, bus2_y, ocx, oy1 - 2, color=(90, 100, 115), width=2)

    note_txt = "Mỗi ô trọng yếu được chấm theo đủ 4 tiêu chí (thang 1 đến 5) rồi nhân với trọng số AHP để tính tổng điểm ưu tiên."
    nw = f_small.getlength(note_txt)
    d.text((265 + (1630 - nw) / 2, 818), note_txt, fill=(65, 65, 65), font=f_small)

    out = OUT_DIR / "hinh_3_3_cay_phan_cap_ahp.png"
    img.save(out, dpi=(300, 300))
    print("Saved", out)


def make_hinh_4_3_phan_ra():
    """Biểu đồ cột ngang xếp chồng (stacked horizontal bar) 300 DPI: đóng góp của 4 tiêu chí vào tổng điểm AHP."""
    data = dss_cli.doc_du_lieu()
    kq = dss_cli.tinh_ahp(data["ma_tran_ahp"])
    w = kq["trong_so"]
    ranked = dss_cli.xep_hang_uu_tien(data["giao_diem"], w)

    W, H = 1950, 1040
    img = Image.new("RGB", (W, H), (255, 255, 255))
    d = ImageDraw.Draw(img)

    f_title = fn(32, bold=True)
    f_lbl = fn(22, bold=True)
    f_sub = fn(19)
    f_val = fn(19, bold=True)
    f_tot = fn(22, bold=True)
    f_leg = fn(21)

    title = "Phân rã mức đóng góp của 4 tiêu chí vào tổng điểm ưu tiên AHP của 8 ô"
    tw = f_title.getlength(title)
    d.text(((W - tw) / 2, 30), title, fill=(0, 0, 0), font=f_title)

    px1, py1, px2, py2 = 340, 115, 1790, 865
    x_max = 5.2

    # Vertical gridlines
    for tick in [0, 1, 2, 3, 4, 5]:
        x = int(px1 + (tick / x_max) * (px2 - px1))
        d.line([(x, py1), (x, py2)], fill=(218, 218, 218) if tick > 0 else (40, 40, 40), width=2 if tick > 0 else 3)
        t_lbl = f"{tick},0"
        tlw = f_sub.getlength(t_lbl)
        d.text((x - tlw / 2, py2 + 12), t_lbl, fill=(35, 35, 35), font=f_sub)

    # Dashed threshold line at 4,20
    x_420 = int(px1 + (4.20 / x_max) * (px2 - px1))
    for y_dash in range(py1, py2, 20):
        d.line([(x_420, y_dash), (x_420, min(y_dash + 10, py2))], fill=(155, 45, 45), width=2)
    d.text((x_420 + 8, py1 - 28), "Ngưỡng ưu tiên cao (4,20)", fill=(155, 45, 45), font=fn(19, italic=True))

    d.line([(px1, py2), (px2, py2)], fill=(40, 40, 40), width=3)

    colors = [
        (44, 90, 158),    # C1 - dark blue
        (92, 146, 198),   # C2 - medium sky blue
        (124, 168, 102),  # C3 - olive green
        (214, 165, 84),   # C4 - warm amber
    ]
    text_colors = [(255, 255, 255), (255, 255, 255), (20, 35, 15), (45, 30, 5)]

    row_h = (py2 - py1) / len(ranked)
    bar_h = 56
    for idx, o in enumerate(ranked):
        cy = int(py1 + idx * row_h + row_h / 2)
        y1, y2 = cy - bar_h // 2, cy + bar_h // 2

        # Left label: Hạng + Mã + Giai đoạn
        phase = o["ten"].split("–")[0].strip()
        lbl = f"Hạng {o['hang']} - {o['ma']} ({phase})"
        lw = f_lbl.getlength(lbl)
        d.text((px1 - lw - 18, cy - 13), lbl, fill=(15, 15, 15), font=f_lbl)

        # Stacked segments
        cur_x = px1
        for ci in range(4):
            contrib = w[ci] * o["diem"][ci]
            seg_w = (contrib / x_max) * (px2 - px1)
            nx = int(round(cur_x + seg_w))
            d.rectangle([int(round(cur_x)), y1, nx, y2], fill=colors[ci], outline=(255, 255, 255), width=2)
            # Label inside segment if wide enough
            seg_txt = f"{contrib:.2f}".replace(".", ",")
            stw = f_val.getlength(seg_txt)
            if (nx - cur_x) > stw + 14:
                d.text((cur_x + (nx - cur_x - stw) / 2, cy - 11), seg_txt, fill=text_colors[ci], font=f_val)
            cur_x += seg_w

        # Total label right of bar
        tot_txt = f"{o['diem_uu_tien']:.3f}".replace(".", ",")
        tx = int(round(cur_x)) + 14
        tw_tot = f_tot.getlength(tot_txt)
        d.rectangle([tx - 4, cy - 15, tx + tw_tot + 6, cy + 15], fill=(255, 255, 255))
        d.text((tx, cy - 13), tot_txt, fill=(15, 35, 75), font=f_tot)

    # Legend
    leg_items = [
        ("C1: Ảnh hưởng cốt lõi (46,6%)", colors[0]),
        ("C2: Mức độ thiếu hụt (27,7%)", colors[1]),
        ("C3: Nguy cơ lan truyền (16,1%)", colors[2]),
        ("C4: Tính khả thi (9,6%)", colors[3]),
    ]
    ly = 948
    lx = 165
    for txt, col in leg_items:
        d.rectangle([lx, ly, lx + 30, ly + 24], fill=col, outline=(70, 70, 70), width=1)
        d.text((lx + 40, ly - 1), txt, fill=(20, 20, 20), font=f_leg)
        lx += int(f_leg.getlength(txt)) + 88

    out = OUT_DIR / "hinh_4_3_phan_ra_dong_gop.png"
    img.save(out, dpi=(300, 300))
    print("Saved", out)


if __name__ == "__main__":
    make_hinh_3_2()
    make_hinh_3_3_cay_ahp()
    make_hinh_4_1()
    make_hinh_4_2_and_4_3()
    make_hinh_4_3_phan_ra()
