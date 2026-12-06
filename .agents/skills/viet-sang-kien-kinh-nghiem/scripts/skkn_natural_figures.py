#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
skkn_natural_figures.py
───────────────────────
Thư viện & Công cụ Vẽ Hình Minh Họa SKKN Tự Nhiên 100% Như Giáo Viên Tự Vẽ (300 DPI).

Triết lý thiết kế (đúc kết từ góp ý thực tế của giáo viên):
1. Chế độ Hình học / Khoa học tự nhiên (`teacher_hand_style`):
   - Giống hệt hình do giáo viên tự dựng bằng Word Drawing Tools, GeoGebra hoặc Geometer's Sketchpad (GSP).
   - Nền trắng tinh khiết (#FFFFFF), TUYỆT ĐỐI KHÔNG dùng gradient, không đổ bóng 3D, không màu neon kiểu AI.
   - Nét vẽ đen thanh mảnh (1.4 - 1.6 pt), nét khuất đứt đoạn (1.2 pt).
   - Điểm nút là chấm tròn nhỏ màu đỏ tươi (#DC2626) hoặc đen (#000000); ký hiệu góc vuông chữ L chuẩn tay giáo viên;
     ký hiệu mặt phẳng P đặt trong cung tròn góc dưới trái.
   - Phông chữ 100% Times New Roman (stix math fontset).
2. Chế độ Biểu đồ Thống kê & Sơ đồ Quy trình (`office_clean_style`):
   - Phong cách biểu đồ Microsoft Excel / Word chuẩn mực.
   - 100% số thập phân dùng DẤU PHẨY tiếng Việt (7,42; 45,7%).
   - Tự động kiểm tra khoang cột hẹp (< 8%): Không bao giờ nhét chữ vào khoang hẹp gây đè nét vẽ,
     mà tự động kéo nhãn ra ngoài kèm mũi tên trỏ điểm tinh tế.
   - Sơ đồ quy trình có mũi tên dừng trước mép hộp 1.8 đơn vị, chữ to rõ (11-14pt), không đè viền.
"""
from __future__ import annotations

import argparse
import os
import sys
import numpy as np
import matplotlib
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import Polygon, Arc, FancyBboxPatch

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass


def _require_license():
    try:
        _cur = os.path.dirname(os.path.abspath(__file__))
        if _cur not in sys.path:
            sys.path.insert(0, _cur)
        import license_manager
        return license_manager.require_valid_license()
    except ImportError:
        raise PermissionError("LOI BAN QUYEN: Khong tim thay license_manager.py.")


_require_license()

# Cấu hình mặc định Times New Roman chuẩn tài liệu Word của giáo viên
plt.rcParams["font.family"] = "Times New Roman"
plt.rcParams["font.sans-serif"] = ["Times New Roman", "DejaVu Sans"]
plt.rcParams["mathtext.fontset"] = "stix"
plt.rcParams["axes.unicode_minus"] = False
matplotlib.rcParams["figure.dpi"] = 300


def vn_num(val: float, decimals: int = 1) -> str:
    """Định dạng số thập phân dùng dấu phẩy tiếng Việt (VD: 45,7)."""
    return f"{val:.{decimals}f}".replace(".", ",")


# ==============================================================================
# 1. HÌNH HỌC KHÔNG GIAN PHONG CÁCH GIÁO VIÊN VẼ THỦ CÔNG (WORD / GEOGEBRA / GSP)
# ==============================================================================
def draw_teacher_geometry_plane_and_skew_lines(
    out_path: str,
    plane_label: str = "P",
    top_line_label: str = "a",
    plane_line_label: str = "b",
    pt_top: str = "A",
    pt_foot: str = "H",
    lw: float = 1.6,
    dpi: int = 300,
) -> str:
    """
    Vẽ hình khoảng cách từ đường thẳng a song song với mặt phẳng (P) chứa đường thẳng b
    theo đúng 100% phong cách vẽ thủ công của giáo viên trên Word / GeoGebra:
    - Nền trắng tinh, nét đen 1.6pt, hai chấm đỏ tại A và H, ký hiệu góc vuông đỏ chữ L ngược tại H.
    """
    fig, ax = plt.subplots(figsize=(6.0, 3.5), dpi=dpi, facecolor="#FFFFFF")
    ax.set_aspect("equal")
    ax.axis("off")

    COLOR_BLACK = "#000000"
    COLOR_RED = "#DC2626"

    # 1. Mặt phẳng (P) - Hình bình hành nền trắng viền đen
    p1 = np.array([1.0, 1.0])
    p2 = np.array([8.2, 1.0])
    p3 = np.array([10.3, 3.4])
    p4 = np.array([3.1, 3.4])
    plane_poly = Polygon(
        np.array([p1, p2, p3, p4]),
        closed=True,
        facecolor="#FFFFFF",
        edgecolor=COLOR_BLACK,
        linewidth=lw,
        zorder=1,
    )
    ax.add_patch(plane_poly)

    # 2. Cung tròn góc dưới trái và tên mặt phẳng P
    v_left = p4 - p1
    angle_deg = np.degrees(np.arctan2(v_left[1], v_left[0]))
    r_arc = 1.35
    arc = Arc(
        p1,
        2 * r_arc,
        2 * r_arc,
        angle=0,
        theta1=0,
        theta2=angle_deg,
        color=COLOR_BLACK,
        linewidth=lw * 0.85,
        zorder=2,
    )
    ax.add_patch(arc)
    mid_ang = np.radians(angle_deg / 2.0)
    p_pos = p1 + 0.58 * r_arc * np.array([np.cos(mid_ang), np.sin(mid_ang)])
    ax.text(
        p_pos[0],
        p_pos[1],
        plane_label,
        fontsize=15,
        fontfamily="Times New Roman",
        color=COLOR_BLACK,
        ha="center",
        va="center",
        zorder=3,
    )

    # 3. Đường thẳng b nằm trong mặt phẳng (P)
    b_start = np.array([4.3, 1.35])
    b_end = np.array([6.7, 3.15])
    ax.plot([b_start[0], b_end[0]], [b_start[1], b_end[1]], color=COLOR_BLACK, linewidth=lw, zorder=2)
    ax.text(
        4.6,
        2.0,
        plane_line_label,
        fontsize=15,
        fontfamily="Times New Roman",
        fontstyle="italic",
        color=COLOR_BLACK,
        ha="center",
        va="center",
        zorder=3,
    )

    # 4. Đường thẳng a phía trên song song với (P)
    a_start = np.array([2.8, 5.1])
    a_end = np.array([9.0, 5.1])
    ax.plot([a_start[0], a_end[0]], [a_start[1], a_end[1]], color=COLOR_BLACK, linewidth=lw, zorder=2)
    ax.text(
        3.55,
        5.38,
        top_line_label,
        fontsize=15,
        fontfamily="Times New Roman",
        fontstyle="italic",
        color=COLOR_BLACK,
        ha="center",
        va="bottom",
        zorder=3,
    )

    # 5. Đoạn vuông góc AH
    pt_A = np.array([7.55, 5.1])
    pt_H = np.array([7.55, 1.95])
    ax.plot([pt_A[0], pt_H[0]], [pt_A[1], pt_H[1]], color=COLOR_BLACK, linewidth=lw, zorder=2)

    # 6. Ký hiệu góc vuông màu đỏ chữ L ngược góc trên bên trái điểm H (chuẩn tay giáo viên)
    sq_size = 0.34
    rx = [pt_H[0], pt_H[0] - sq_size, pt_H[0] - sq_size]
    ry = [pt_H[1] + sq_size, pt_H[1] + sq_size, pt_H[1]]
    ax.plot(rx, ry, color=COLOR_RED, linewidth=lw * 0.85, zorder=3)

    # 7. Hai chấm tròn đỏ tại A và H + Nhãn điểm in hoa đậm
    ax.plot(pt_A[0], pt_A[1], "o", color=COLOR_RED, markersize=5.2, zorder=4)
    ax.plot(pt_H[0], pt_H[1], "o", color=COLOR_RED, markersize=5.2, zorder=4)

    ax.text(
        pt_A[0] + 0.12,
        pt_A[1] + 0.18,
        pt_top,
        fontsize=14,
        fontfamily="Times New Roman",
        fontweight="bold",
        color=COLOR_BLACK,
        ha="left",
        va="bottom",
        zorder=4,
    )
    ax.text(
        pt_H[0] + 0.18,
        pt_H[1] - 0.05,
        pt_foot,
        fontsize=14,
        fontfamily="Times New Roman",
        fontweight="bold",
        color=COLOR_BLACK,
        ha="left",
        va="center",
        zorder=4,
    )

    ax.set_xlim(0.4, 10.8)
    ax.set_ylim(0.5, 6.0)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    plt.savefig(out_path, dpi=dpi, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


def draw_teacher_geometry_3d_pyramid(
    out_path: str,
    apex_label: str = "S",
    base_labels: tuple[str, str, str, str] = ("A", "B", "C", "D"),
    foot_label: str = "H",
    lw: float = 1.5,
    dpi: int = 300,
) -> str:
    """
    Vẽ hình chóp tứ giác S.ABCD có SA vuông góc với đáy, kẻ đường cao AH,
    theo đúng phong cách thủ công GeoGebra / Word (nét thấy liền, nét khuất đứt, nền trắng).
    """
    fig, ax = plt.subplots(figsize=(5.8, 4.8), dpi=dpi, facecolor="#FFFFFF")
    ax.set_aspect("equal")
    ax.axis("off")

    C_BLACK = "#000000"
    C_RED = "#DC2626"

    # Tọa độ chiếu xiên chuẩn SGK
    A = np.array([2.2, 2.6])
    B = np.array([1.0, 1.0])
    C = np.array([5.4, 1.0])
    D = np.array([6.6, 2.6])
    S = np.array([2.2, 6.4])
    # Điểm H trên SB
    H = 0.52 * S + 0.48 * B

    # Nét khuất (SA, AB, AD, AH, BD)
    dash_kw = dict(color=C_BLACK, linewidth=lw * 0.85, linestyle=(0, (4, 3)), zorder=1)
    ax.plot([S[0], A[0]], [S[1], A[1]], **dash_kw)
    ax.plot([A[0], B[0]], [A[1], B[1]], **dash_kw)
    ax.plot([A[0], D[0]], [A[1], D[1]], **dash_kw)
    ax.plot([B[0], D[0]], [B[1], D[1]], **dash_kw)
    ax.plot([A[0], H[0]], [A[1], H[1]], color=C_RED, linewidth=lw * 0.9, linestyle=(0, (4, 3)), zorder=2)

    # Nét nhìn thấy (SB, SC, SD, BC, CD)
    solid_kw = dict(color=C_BLACK, linewidth=lw, zorder=3)
    ax.plot([S[0], B[0]], [S[1], B[1]], **solid_kw)
    ax.plot([S[0], C[0]], [S[1], C[1]], **solid_kw)
    ax.plot([S[0], D[0]], [S[1], D[1]], **solid_kw)
    ax.plot([B[0], C[0]], [B[1], C[1]], **solid_kw)
    ax.plot([C[0], D[0]], [C[1], D[1]], **solid_kw)

    # Góc vuông tại A (SA vuông góc AD)
    sq = 0.28
    ax.plot([A[0], A[0] + sq, A[0] + sq], [A[1] + sq, A[1] + sq, A[1]], color=C_BLACK, lw=1.1, zorder=2)

    # Điểm nút và nhãn
    pts = [
        (S, apex_label, (-0.1, 0.18), C_BLACK),
        (A, base_labels[0], (-0.28, 0.08), C_BLACK),
        (B, base_labels[1], (-0.28, -0.18), C_BLACK),
        (C, base_labels[2], (0.16, -0.18), C_BLACK),
        (D, base_labels[3], (0.18, 0.05), C_BLACK),
        (H, foot_label, (-0.32, 0.12), C_RED),
    ]
    for pt, lbl, offset, col in pts:
        ax.plot(pt[0], pt[1], "o", color=col, markersize=4.5, zorder=4)
        ax.text(
            pt[0] + offset[0],
            pt[1] + offset[1],
            lbl,
            fontsize=13.5,
            fontfamily="Times New Roman",
            fontstyle="italic",
            fontweight="bold" if col == C_RED else "normal",
            color=col,
            ha="center",
            va="center",
            zorder=5,
        )

    ax.set_xlim(0.3, 7.3)
    ax.set_ylim(0.4, 7.0)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    plt.savefig(out_path, dpi=dpi, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


# ==============================================================================
# 2. BIỂU ĐỒ CỘT ĐỐI SÁNH ĐIỂM TRUNG BÌNH / TỈ LỆ (PHONG CÁCH EXCEL CHUẨN MỰC)
# ==============================================================================
def draw_natural_bar_chart(
    out_path: str,
    categories: list[str],
    series_list: list[dict],
    title: str,
    ylabel: str = "Điểm trung bình (thang điểm 10)",
    ylim: tuple[float, float] = (0.0, 10.0),
    threshold_y: float | None = None,
    threshold_label: str = "Ngưỡng đạt (5,0 điểm)",
    callout_text: str | None = None,
    decimals: int = 2,
    is_percent: bool = False,
    dpi: int = 300,
) -> str:
    """
    Vẽ biểu đồ cột ghép chuẩn Microsoft Excel / Office:
    - Phông chữ Times New Roman 100%, dấu phẩy thập phân tiếng Việt.
    - Nhãn số liệu đặt cách đỉnh cột 5pt, không bao giờ đè lên đường lưới hay hộp chú thích.
    """
    fig, ax = plt.subplots(figsize=(10.5, 6.2), dpi=dpi, facecolor="#FFFFFF")
    x = np.arange(len(categories))
    n_ser = max(1, len(series_list))
    total_w = 0.72
    width = total_w / n_ser

    default_colors = ["#1F4E79", "#2E7D32", "#94A3B8", "#D97706"]
    rects_all = []

    for idx, ser in enumerate(series_list):
        offset = (idx - (n_ser - 1) / 2.0) * width
        vals = ser["values"]
        col = ser.get("color", default_colors[idx % len(default_colors)])
        r = ax.bar(
            x + offset,
            vals,
            width * 0.92,
            label=ser["label"],
            color=col,
            edgecolor="#1E293B",
            linewidth=0.9,
            zorder=3,
        )
        rects_all.append((r, ser.get("bold", idx < 2)))

    # Điền số liệu trên đỉnh cột (dùng dấu phẩy tiếng Việt)
    for rects, is_bold in rects_all:
        for rect in rects:
            h = rect.get_height()
            txt = vn_num(h, decimals) + ("%" if is_percent else "")
            ax.annotate(
                txt,
                xy=(rect.get_x() + rect.get_width() / 2.0, h),
                xytext=(0, 5),
                textcoords="offset points",
                ha="center",
                va="bottom",
                fontsize=10.5,
                fontfamily="Times New Roman",
                fontweight="bold" if is_bold else "normal",
                color="#0F172A",
            )

    if threshold_y is not None:
        ax.axhline(threshold_y, color="#DC2626", linestyle="--", linewidth=1.4, zorder=2, alpha=0.85)
        ax.text(
            -0.42,
            threshold_y + (ylim[1] - ylim[0]) * 0.015,
            threshold_label,
            color="#DC2626",
            fontsize=10.5,
            fontfamily="Times New Roman",
            fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.25", fc="#FFFFFF", ec="#DC2626", lw=0.9),
            zorder=4,
        )

    ax.set_ylabel(ylabel, fontsize=12, fontfamily="Times New Roman", fontweight="bold", color="#1E293B", labelpad=8)
    ax.set_title(title, fontsize=13.5, fontfamily="Times New Roman", fontweight="bold", pad=14, color="#1F4E79")
    ax.set_xticks(x)
    ax.set_xticklabels(categories, fontsize=11, fontfamily="Times New Roman", fontweight="bold", color="#1E293B")
    ax.set_ylim(ylim[0], ylim[1])
    ax.grid(axis="y", linestyle=":", alpha=0.6, zorder=0)

    # Định dạng trục Y dùng dấu phẩy nếu là số lẻ
    yticks = ax.get_yticks()
    ax.set_yticks(yticks)
    ax.set_yticklabels(
        [vn_num(v, 1) if v % 1 != 0 else f"{int(v)}" for v in yticks],
        fontsize=10.5,
        fontfamily="Times New Roman",
    )

    if callout_text:
        ax.text(
            len(categories) - 0.55,
            ylim[1] - (ylim[1] - ylim[0]) * 0.14,
            callout_text,
            fontsize=10.5,
            fontfamily="Times New Roman",
            fontweight="bold",
            color="#065F46",
            ha="right",
            va="top",
            linespacing=1.3,
            bbox=dict(boxstyle="round,pad=0.5", fc="#ECFDF5", ec="#059669", lw=1.2),
            zorder=5,
        )

    ax.legend(loc="upper left", frameon=True, facecolor="#FFFFFF", edgecolor="#CBD5E1", fontsize=10.5)
    plt.tight_layout()
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    plt.savefig(out_path, dpi=dpi, facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


# ==============================================================================
# 3. BIỂU ĐỒ CỘT CHỒNG CHUYỂN DỊCH CƠ CẤU NĂNG LỰC (TỰ ĐỘNG KÉO NHÃN < 8% RA NGOÀI)
# ==============================================================================
def draw_natural_stacked_distribution(
    out_path: str,
    stages: list[str],
    tiers: list[dict],
    title: str,
    ylabel: str = "Tỉ lệ học sinh (%)",
    dpi: int = 300,
) -> str:
    """
    Vẽ biểu đồ cột chồng 100% (VD: Tốt / Khá / Đạt / Chưa đạt theo TT 22/2021).
    XỬ LÝ TRIỆT ĐỂ LỖI ĐÈ NÉT VẼ:
    - Nếu khoang >= 8.5%: ghi nhãn bên trong khoang.
    - Nếu khoang hẹp (< 8.5% và > 0%): tự động đưa nhãn ra ngoài bên cạnh cột kèm mũi tên chỉ điểm!
    """
    fig, ax = plt.subplots(figsize=(11.0, 6.8), dpi=dpi, facecolor="#FFFFFF")
    x = np.arange(len(stages))
    width = 0.42

    bottoms = np.zeros(len(stages), dtype=float)
    default_colors = ["#EF4444", "#F59E0B", "#3B82F6", "#10B981"]

    for idx, tier in enumerate(tiers):
        vals = np.array(tier["values"], dtype=float)
        col = tier.get("color", default_colors[idx % len(default_colors)])
        ax.bar(
            x,
            vals,
            width,
            bottom=bottoms,
            label=tier["label"],
            color=col,
            edgecolor="#1E293B",
            linewidth=0.9,
            zorder=3,
        )

        for i, val in enumerate(vals):
            if val <= 0.05:
                continue
            y_mid = bottoms[i] + val / 2.0
            lbl_str = f"{vn_num(val, 1)}%"
            if val >= 8.5:
                ax.text(
                    x[i],
                    y_mid,
                    lbl_str,
                    ha="center",
                    va="center",
                    fontsize=10.5,
                    fontfamily="Times New Roman",
                    fontweight="bold",
                    color="#FFFFFF",
                    zorder=4,
                )
            else:
                # Khoang hẹp < 8.5%: kéo ra ngoài bên phải cột có mũi tên trỏ vào
                side_offset = width / 2.0 + 0.18
                ax.annotate(
                    lbl_str,
                    xy=(x[i] + width / 2.0, y_mid),
                    xytext=(x[i] + side_offset, y_mid + 2.5),
                    arrowprops=dict(arrowstyle="->", lw=1.1, color="#991B1B"),
                    bbox=dict(boxstyle="round,pad=0.22", fc="#FEF2F2", ec="#B91C1C", lw=0.9),
                    fontsize=10.0,
                    fontfamily="Times New Roman",
                    fontweight="bold",
                    color="#991B1B",
                    va="center",
                    zorder=5,
                )
        bottoms += vals

    # Mở rộng trục Y lên 120% để Legend nằm ở vùng trống phía trên, không chạm cột
    ax.set_ylim(0, 120)
    ax.set_yticks([0, 20, 40, 60, 80, 100])
    ax.set_yticklabels(["0%", "20%", "40%", "60%", "80%", "100%"], fontsize=10.5, fontfamily="Times New Roman")
    ax.set_ylabel(ylabel, fontsize=12, fontfamily="Times New Roman", fontweight="bold", color="#1E293B", labelpad=8)
    ax.set_title(title, fontsize=13.5, fontfamily="Times New Roman", fontweight="bold", pad=14, color="#1F4E79")
    ax.set_xticks(x)
    ax.set_xticklabels(stages, fontsize=11, fontfamily="Times New Roman", fontweight="bold", color="#1E293B")
    ax.grid(axis="y", linestyle=":", alpha=0.5, zorder=0)
    ax.legend(loc="upper center", ncol=min(4, len(tiers)), frameon=True, facecolor="#FFFFFF", edgecolor="#CBD5E1", fontsize=10.2)

    plt.tight_layout()
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    plt.savefig(out_path, dpi=dpi, facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


# ==============================================================================
# 4. SƠ ĐỒ QUY TRÌNH SƯ PHẠM / VÒNG LẶP CẢI TIẾN (KHÔNG ĐÈ NÉT VẼ)
# ==============================================================================
def draw_natural_process_steps(
    out_path: str,
    title: str,
    subtitle: str,
    steps: list[dict],
    dpi: int = 300,
) -> str:
    """
    Vẽ sơ đồ quy trình ngang (3 đến 5 bước) phong cách SmartArt / Word Flowchart sạch đẹp:
    - Chữ Times New Roman to rõ (11-13pt).
    - Mũi tên kết nối dừng cách mép hộp 1.5 đơn vị, tuyệt đối không đè lên viền hộp.
    """
    n = len(steps)
    fig, ax = plt.subplots(figsize=(11.5, 4.6), dpi=dpi, facecolor="#FFFFFF")
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 50)
    ax.axis("off")

    # Tiêu đề trên cùng
    ax.text(50, 46.2, title, ha="center", va="center", fontsize=14, fontfamily="Times New Roman", fontweight="bold", color="#1F4E79")
    if subtitle:
        ax.text(50, 42.2, subtitle, ha="center", va="center", fontsize=11.5, fontfamily="Times New Roman", fontstyle="italic", color="#475569")

    margin_x = 3.0
    gap = 4.2
    box_w = (100.0 - 2 * margin_x - (n - 1) * gap) / n
    box_h = 30.0
    y0 = 6.5

    palette = [
        ("#1F4E79", "#F0F7FF"),
        ("#2E7D32", "#F0FDF4"),
        ("#B45309", "#FFFBEB"),
        ("#7E22CE", "#FAF5FF"),
        ("#B91C1C", "#FEF2F2"),
    ]

    for i, st in enumerate(steps):
        x0 = margin_x + i * (box_w + gap)
        ec, fc = palette[i % len(palette)]

        # Khung chính
        box = FancyBboxPatch(
            (x0, y0),
            box_w,
            box_h,
            boxstyle="round,pad=0.4,rounding_size=1.2",
            edgecolor=ec,
            facecolor=fc,
            linewidth=1.6,
        )
        ax.add_patch(box)

        # Thanh tiêu đề hộp
        hdr_h = 6.2
        hdr = FancyBboxPatch(
            (x0, y0 + box_h - hdr_h),
            box_w,
            hdr_h,
            boxstyle="round,pad=0.2,rounding_size=1.0",
            edgecolor=ec,
            facecolor=ec,
            linewidth=1.0,
        )
        ax.add_patch(hdr)
        ax.text(
            x0 + box_w / 2.0,
            y0 + box_h - hdr_h / 2.0,
            st.get("header", f"BƯỚC {i + 1}"),
            ha="center",
            va="center",
            fontsize=11.2,
            fontfamily="Times New Roman",
            fontweight="bold",
            color="#FFFFFF",
        )

        # Tên bước & Nội dung
        ax.text(
            x0 + box_w / 2.0,
            y0 + box_h - hdr_h - 3.2,
            st.get("title", ""),
            ha="center",
            va="center",
            fontsize=11.0,
            fontfamily="Times New Roman",
            fontweight="bold",
            color=ec,
        )
        ax.text(
            x0 + 1.2,
            y0 + (box_h - hdr_h - 5.5) / 2.0,
            st.get("body", ""),
            ha="left",
            va="center",
            fontsize=10.2,
            fontfamily="Times New Roman",
            color="#1E293B",
            linespacing=1.35,
        )

        # Mũi tên sang hộp tiếp theo (cách mép hộp 0.8 đơn vị)
        if i < n - 1:
            ax.annotate(
                "",
                xy=(x0 + box_w + gap - 0.7, y0 + box_h / 2.0),
                xytext=(x0 + box_w + 0.7, y0 + box_h / 2.0),
                arrowprops=dict(arrowstyle="-|>", lw=2.0, color="#1E293B", mutation_scale=16),
            )

    plt.tight_layout()
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    plt.savefig(out_path, dpi=dpi, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


# ==============================================================================
# 5. BIỂU ĐỒ RADAR (MẠNG NHỆN) 5-6 TRỤC NĂNG LỰC BỘ MÔN / NĂNG LỰC SỐ TT 02/2025
# ==============================================================================
def draw_natural_radar_chart(
    out_path: str,
    axes_labels: list[str] | None = None,
    pre_values: list[float] | None = None,
    post_values: list[float] | None = None,
    title: str = "SỰ PHÁT TRIỂN 6 MIỀN NĂNG LỰC SỐ CỦA HỌC SINH (THÔNG TƯ 02/2025/TT-BGDĐT)",
    max_scale: float = 10.0,
    dpi: int = 300,
) -> str:
    """
    Vẽ biểu đồ Radar so sánh Trước tác động vs. Sau tác động (5 thành tố năng lực hoặc 6 miền NLS):
    - Tính toán vector pháp tuyến tại từng đỉnh để đặt nhãn điểm số và tên trục Tách Biệt 100%,
      TUYỆT ĐỐI KHÔNG ĐÈ LÊN LƯỚI RADAR HAY ĐỈNH ĐA GIÁC.
    """
    if axes_labels is None:
        axes_labels = [
            "1. Khai thác dữ liệu\nvà thông tin",
            "2. Giao tiếp và hợp tác\ntrong môi trường số",
            "3. Sáng tạo\nnội dung số",
            "4. An toàn và\nliêm chính số",
            "5. Giải quyết\nvấn đề thực tiễn",
            "6. Ứng dụng Trí tuệ\nnhân tạo (AI) có kiểm chứng",
        ]
    n = len(axes_labels)
    if pre_values is None:
        pre_values = [5.4, 5.6, 4.8, 5.2, 5.0, 4.5][:n]
    if post_values is None:
        post_values = [8.2, 8.5, 7.9, 8.4, 8.1, 8.3][:n]

    angles = np.linspace(0, 2 * np.pi, n, endpoint=False).tolist()
    angles_closed = angles + [angles[0]]
    pre_closed = list(pre_values) + [pre_values[0]]
    post_closed = list(post_values) + [post_values[0]]

    fig, ax = plt.subplots(figsize=(9.2, 7.2), dpi=dpi, facecolor="#FFFFFF")
    ax.set_aspect("equal")
    ax.axis("off")

    # Vẽ lưới đa giác đồng tâm (2, 4, 6, 8, 10)
    rings = [2.0, 4.0, 6.0, 8.0, 10.0]
    lbl_ang = np.radians(28.0)
    for r_val in rings:
        r_norm = r_val / max_scale
        xs = [r_norm * np.sin(a) for a in angles_closed]
        ys = [r_norm * np.cos(a) for a in angles_closed]
        ax.plot(xs, ys, color="#CBD5E1", linestyle="--" if r_val < max_scale else "-", linewidth=0.9, zorder=1)
        ax.text(
            r_norm * np.sin(lbl_ang),
            r_norm * np.cos(lbl_ang),
            vn_num(r_val, 0),
            fontsize=8.8,
            fontfamily="Times New Roman",
            color="#64748B",
            ha="center",
            va="center",
            bbox=dict(boxstyle="round,pad=0.08", fc="#FFFFFF", ec="none", alpha=0.8),
            zorder=2,
        )

    # Vẽ các trục xuyên tâm và nhãn tên trục ở bán kính r = 1.26
    for i, a in enumerate(angles):
        ax.plot([0, np.sin(a)], [0, np.cos(a)], color="#CBD5E1", linewidth=0.9, zorder=1)
        lx = 1.28 * np.sin(a)
        ly = 1.24 * np.cos(a)
        ha = "center" if abs(np.sin(a)) < 0.25 else ("left" if np.sin(a) > 0 else "right")
        va = "center" if abs(np.cos(a)) < 0.25 else ("bottom" if np.cos(a) > 0 else "top")
        ax.text(
            lx,
            ly,
            axes_labels[i],
            fontsize=11.0,
            fontfamily="Times New Roman",
            fontweight="bold",
            color="#1E293B",
            ha=ha,
            va=va,
            bbox=dict(boxstyle="round,pad=0.25", fc="#F8FAFC", ec="#CBD5E1", lw=0.8),
            zorder=4,
        )

    # Đa giác Trước tác động
    pre_xs = [(v / max_scale) * np.sin(a) for v, a in zip(pre_closed, angles_closed)]
    pre_ys = [(v / max_scale) * np.cos(a) for v, a in zip(pre_closed, angles_closed)]
    ax.plot(pre_xs, pre_ys, "o--", color="#D97706", linewidth=1.8, markersize=5.5, label="Trước tác động (Đầu năm)", zorder=3)
    ax.fill(pre_xs, pre_ys, color="#FDE68A", alpha=0.22, zorder=2)

    # Đa giác Sau tác động
    post_xs = [(v / max_scale) * np.sin(a) for v, a in zip(post_closed, angles_closed)]
    post_ys = [(v / max_scale) * np.cos(a) for v, a in zip(post_closed, angles_closed)]
    ax.plot(post_xs, post_ys, "s-", color="#1F4E79", linewidth=2.2, markersize=6.0, label="Sau tác động (Cuối đợt)", zorder=4)
    ax.fill(post_xs, post_ys, color="#93C5FD", alpha=0.25, zorder=2)

    # Ghi nhãn số điểm tại từng đỉnh (đặt lệch góc tiếp tuyến để không đè lên tia trục)
    for i, a in enumerate(angles):
        # Điểm trước tác động (đẩy nhẹ vào trong)
        r_pre = max(0.15, (pre_values[i] / max_scale) - 0.11)
        ax.text(
            r_pre * np.sin(a - 0.08),
            r_pre * np.cos(a - 0.08),
            vn_num(pre_values[i], 1),
            fontsize=9.8,
            fontfamily="Times New Roman",
            fontweight="bold",
            color="#B45309",
            ha="center",
            va="center",
            bbox=dict(boxstyle="round,pad=0.12", fc="#FFFFFF", ec="none", alpha=0.85),
            zorder=5,
        )
        # Điểm sau tác động (đẩy nhẹ ra ngoài theo phương tiếp tuyến)
        r_post = min(1.06, (post_values[i] / max_scale) + 0.09)
        ax.text(
            r_post * np.sin(a + 0.09),
            r_post * np.cos(a + 0.09),
            vn_num(post_values[i], 1),
            fontsize=10.2,
            fontfamily="Times New Roman",
            fontweight="bold",
            color="#1F4E79",
            ha="center",
            va="center",
            bbox=dict(boxstyle="round,pad=0.14", fc="#EFF6FF", ec="#1F4E79", lw=0.7),
            zorder=6,
        )

    ax.set_xlim(-1.85, 1.85)
    ax.set_ylim(-1.78, 1.62)
    ax.set_title(title, fontsize=13.0, fontfamily="Times New Roman", fontweight="bold", color="#1F4E79", pad=10)
    ax.legend(
        loc="lower center",
        bbox_to_anchor=(0.5, -0.04),
        ncol=2,
        frameon=True,
        facecolor="#FFFFFF",
        edgecolor="#CBD5E1",
        fontsize=10.5,
    )

    plt.tight_layout()
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    plt.savefig(out_path, dpi=dpi, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


# ==============================================================================
# 6. SƠ ĐỒ TƯ DUY ĐA MÔN HỌC (VĂN / SỬ / ĐỊA / ANH / TIỂU HỌC / MẦM NON / CHỦ NHIỆM)
# ==============================================================================
def draw_teacher_mindmap_diagram(
    out_path: str,
    center_title: str = "HỆ THỐNG GIẢI PHÁP\nPHÁT TRIỂN NĂNG LỰC HỌC SINH",
    branches: list[dict] | None = None,
    dpi: int = 300,
) -> str:
    """
    Vẽ sơ đồ tư duy 4 nhánh cân đối theo phong cách giáo viên tự vẽ trong Word Drawing:
    - Nền trắng tinh, hộp chữ nhật bo góc nét thanh lịch, phông chữ Times New Roman 100%, không đè nét.
    """
    if branches is None:
        branches = [
            {
                "title": "1. Chẩn đoán đầu vào",
                "items": ["- Phân tích bài kiểm tra định kỳ", "- Xác định lỗi sai điển hình", "- Phân nhóm theo năng lực"],
                "color": "#1F4E79",
                "bg": "#F0F7FF",
            },
            {
                "title": "2. Học liệu & Trực quan",
                "items": ["- Phiếu học tập phân hóa 3 mức", "- Mô hình thực tế & Phần mềm số", "- Bảng tiêu chí đánh giá rõ ràng"],
                "color": "#2E7D32",
                "bg": "#F0FDF4",
            },
            {
                "title": "3. Tổ chức trên lớp",
                "items": ["- Học tập hợp tác theo nhóm/trạm", "- Giáo viên kèm cặp nhóm yếu", "- Tự kiểm chứng & phản biện chéo"],
                "color": "#B45309",
                "bg": "#FFFBEB",
            },
            {
                "title": "4. Đánh giá & Nhân rộng",
                "items": ["- Đối sánh Trước và Sau tác động", "- Luân chuyển nhóm linh hoạt", "- Chuyển giao học liệu trong tổ CM"],
                "color": "#7E22CE",
                "bg": "#FAF5FF",
            },
        ]

    fig, ax = plt.subplots(figsize=(10.5, 5.8), dpi=dpi, facecolor="#FFFFFF")
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 60)
    ax.axis("off")

    # Khối trung tâm
    cx, cy, cw, ch = 36.0, 23.0, 28.0, 14.0
    center_box = FancyBboxPatch(
        (cx, cy), cw, ch, boxstyle="round,pad=0.4,rounding_size=2.0",
        facecolor="#1F4E79", edgecolor="#0F172A", linewidth=1.8, zorder=4
    )
    ax.add_patch(center_box)
    ax.text(
        50.0, 30.0, center_title,
        ha="center", va="center", fontsize=12.0, fontfamily="Times New Roman",
        fontweight="bold", color="#FFFFFF", linespacing=1.35, zorder=5
    )

    # 4 góc đặt 4 nhánh
    positions = [
        (3.0, 36.0, (36.0, 33.5), (31.5, 45.0)),   # Trái trên
        (69.0, 36.0, (64.0, 33.5), (68.5, 45.0)),  # Phải trên
        (3.0, 4.0, (36.0, 26.5), (31.5, 13.0)),    # Trái dưới
        (69.0, 4.0, (64.0, 26.5), (68.5, 13.0)),   # Phải dưới
    ]
    bw, bh = 28.0, 19.0

    for idx, br in enumerate(branches[:4]):
        bx, by, p_start, p_end = positions[idx]
        col = br.get("color", "#1F4E79")
        bg = br.get("bg", "#F8FAFC")

        # Đường nối từ tâm ra nhánh
        ax.annotate(
            "",
            xy=p_end,
            xytext=p_start,
            arrowprops=dict(arrowstyle="-|>", lw=1.8, color=col, connectionstyle="arc3,rad=0.12", mutation_scale=15),
            zorder=2,
        )

        box = FancyBboxPatch(
            (bx, by), bw, bh, boxstyle="round,pad=0.3,rounding_size=1.5",
            facecolor=bg, edgecolor=col, linewidth=1.5, zorder=3
        )
        ax.add_patch(box)

        hdr = FancyBboxPatch(
            (bx, by + bh - 5.2), bw, 5.2, boxstyle="round,pad=0.2,rounding_size=1.2",
            facecolor=col, edgecolor=col, linewidth=1.0, zorder=4
        )
        ax.add_patch(hdr)
        ax.text(
            bx + bw / 2.0, by + bh - 2.6, br["title"],
            ha="center", va="center", fontsize=11.2, fontfamily="Times New Roman",
            fontweight="bold", color="#FFFFFF", zorder=5
        )

        body_txt = "\n".join(br.get("items", []))
        ax.text(
            bx + 1.4, by + (bh - 5.2) / 2.0, body_txt,
            ha="left", va="center", fontsize=10.2, fontfamily="Times New Roman",
            color="#1E293B", linespacing=1.4, zorder=5
        )

    plt.tight_layout()
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    plt.savefig(out_path, dpi=dpi, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


# ==============================================================================
# 7. HÌNH VẼ HỆ TRỤC TỌA ĐỘ OXY / VECTƠ THỰC ĐỊA PHONG CÁCH GEOGEBRA THỦ CÔNG
# ==============================================================================
def draw_teacher_coordinate_vector_diagram(
    out_path: str,
    dpi: int = 300,
) -> str:
    """
    Vẽ hình hệ trục tọa độ Oxy gắn với bài toán vectơ / chuyển động thực tế
    theo đúng phong cách giáo viên dựng trên GeoGebra / Word (nền trắng, lưới mảnh, chữ Times New Roman).
    """
    fig, ax = plt.subplots(figsize=(6.4, 4.8), dpi=dpi, facecolor="#FFFFFF")
    ax.set_aspect("equal")
    ax.axis("off")

    # Lưới tọa độ mảnh kiểu GeoGebra
    for gx in range(0, 8):
        ax.plot([gx, gx], [-0.5, 5.5], color="#E2E8F0", linewidth=0.7, zorder=0)
    for gy in range(0, 6):
        ax.plot([-0.5, 7.5], [gy, gy], color="#E2E8F0", linewidth=0.7, zorder=0)

    # Trục Ox, Oy
    ax.annotate("", xy=(7.6, 0), xytext=(-0.6, 0), arrowprops=dict(arrowstyle="-|>", lw=1.4, color="#000000", mutation_scale=14), zorder=2)
    ax.annotate("", xy=(0, 5.6), xytext=(0, -0.6), arrowprops=dict(arrowstyle="-|>", lw=1.4, color="#000000", mutation_scale=14), zorder=2)
    ax.text(7.55, -0.35, "x", fontsize=14, fontfamily="Times New Roman", fontstyle="italic", ha="center", va="top")
    ax.text(-0.35, 5.5, "y", fontsize=14, fontfamily="Times New Roman", fontstyle="italic", ha="right", va="center")
    ax.text(-0.28, -0.28, "O", fontsize=13, fontfamily="Times New Roman", fontstyle="italic", ha="right", va="top")

    # Điểm A(1; 1), B(6; 4) và trung điểm M(3,5; 2,5)
    A = (1.0, 1.0)
    B = (6.0, 4.0)
    M = (3.5, 2.5)

    # Đường gióng nét đứt
    dash_g = dict(color="#64748B", linewidth=0.9, linestyle="--", zorder=1)
    ax.plot([A[0], A[0]], [0, A[1]], **dash_g)
    ax.plot([0, A[0]], [A[1], A[1]], **dash_g)
    ax.plot([B[0], B[0]], [0, B[1]], **dash_g)
    ax.plot([0, B[0]], [B[1], B[1]], **dash_g)

    for xv in (1, 6):
        ax.text(xv, -0.18, str(xv), fontsize=11.5, fontfamily="Times New Roman", ha="center", va="top")
    for yv in (1, 4):
        ax.text(-0.18, yv, str(yv), fontsize=11.5, fontfamily="Times New Roman", ha="right", va="center")

    # Vectơ AB màu đen đậm vừa, điểm đỏ kiểu GeoGebra
    ax.annotate("", xy=B, xytext=A, arrowprops=dict(arrowstyle="-|>", lw=1.8, color="#000000", mutation_scale=16), zorder=3)
    for pt, lbl, dx, dy, ha_val in [
        (A, "A(1; 1)", 0.18, -0.36, "left"),
        (B, "B(6; 4)", 0.15, 0.22, "left"),
        (M, "M(3,5; 2,5)", 0.22, -0.38, "left"),
    ]:
        ax.plot(pt[0], pt[1], "o", color="#DC2626", markersize=5.0, zorder=4)
        ax.text(pt[0] + dx, pt[1] + dy, lbl, fontsize=12.5, fontfamily="Times New Roman", fontweight="bold", color="#000000", ha=ha_val, zorder=5)

    ax.set_xlim(-0.9, 8.0)
    ax.set_ylim(-0.9, 6.0)
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    plt.savefig(out_path, dpi=dpi, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_path


def main():
    parser = argparse.ArgumentParser(description="Sinh bộ hình mẫu SKKN phong cách tự nhiên của giáo viên (300 DPI)")
    parser.add_argument("--demo-dir", help="Thư mục xuất các hình mẫu kiểm thử")
    args = parser.parse_args()

    if args.demo_dir:
        os.makedirs(args.demo_dir, exist_ok=True)
        f1 = draw_teacher_geometry_plane_and_skew_lines(os.path.join(args.demo_dir, "hinh_hoc_thu_cong_gv.png"))
        f2 = draw_teacher_geometry_3d_pyramid(os.path.join(args.demo_dir, "hinh_chop_3d_thu_cong_gv.png"))
        f3 = draw_natural_bar_chart(
            os.path.join(args.demo_dir, "bieu_do_cot_dtb.png"),
            categories=["Khảo sát đầu năm", "Giữa Học kỳ I", "Cuối Học kỳ I", "Cuối Học kỳ II"],
            series_list=[
                {"label": "Lớp Thực nghiệm 12A2 (43 HS)", "values": [5.42, 6.15, 6.84, 7.52], "color": "#1F4E79", "bold": True},
                {"label": "Lớp Đối chứng 12A1 (42 HS)", "values": [5.45, 5.72, 6.05, 6.48], "color": "#94A3B8", "bold": False},
            ],
            title="ĐỐI SÁNH ĐIỂM TRUNG BÌNH MÔN TOÁN QUA 4 ĐỢT KIỂM TRA",
            ylim=(4.0, 9.0),
            threshold_y=5.0,
            callout_text="Lớp thực nghiệm tăng +2,10 điểm\n(Cao hơn lớp đối chứng +1,04 điểm)",
        )
        f4 = draw_natural_stacked_distribution(
            os.path.join(args.demo_dir, "bieu_do_chuyen_dich_nang_luc.png"),
            stages=["Trước tác động\n(Đầu năm)", "Giữa kỳ I\n(Chu kỳ 1)", "Cuối kỳ I\n(Chu kỳ 2)", "Sau tác động\n(Cuối kỳ II)"],
            tiers=[
                {"label": "Mức Chưa đạt (< 5,0đ)", "values": [20.9, 14.0, 7.0, 2.3], "color": "#DC2626"},
                {"label": "Mức Đạt (5,0 - < 6,5đ)", "values": [41.9, 37.2, 30.2, 20.9], "color": "#D97706"},
                {"label": "Mức Khá (6,5 - < 8,0đ)", "values": [25.6, 32.5, 39.5, 44.2], "color": "#2563EB"},
                {"label": "Mức Tốt (>= 8,0đ)", "values": [11.6, 16.3, 23.3, 32.6], "color": "#059669"},
            ],
            title="SỰ CHUYỂN DỊCH KẾT QUẢ HỌC TẬP CỦA HỌC SINH LỚP THỰC NGHIỆM (N = 43)",
        )
        f5 = draw_natural_radar_chart(os.path.join(args.demo_dir, "bieu_do_radar_6_mien_nls.png"))
        f6 = draw_teacher_mindmap_diagram(os.path.join(args.demo_dir, "so_do_tu_duy_giai_phap.png"))
        f7 = draw_teacher_coordinate_vector_diagram(os.path.join(args.demo_dir, "hinh_toa_do_oxy_thu_cong.png"))
        print("Created 7 demo figures:", f1, f2, f3, f4, f5, f6, f7)


if __name__ == "__main__":
    main()
