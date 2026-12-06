#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
skkn_photo_privacy_guard.py
───────────────────────────
Công cụ Xử lý Ảnh Chụp Thực Tế Lớp Học & Sinh Khung Chờ Ảnh Minh Chứng Chuẩn Luật 91/2025/QH15 & Quy chế Chấm Mù.
1. Tự động nhận diện và làm mờ nhẹ khuôn mặt học sinh (OpenCV Haar Cascade Frontal + Profile)
   để tuân thủ 100% Điều 24 Luật Bảo vệ dữ liệu cá nhân số 91/2025/QH15 (bảo vệ hình ảnh trẻ em dưới 16 tuổi)
   và tiêu chí `A08` trong Bộ 65 Tiêu chí Vàng.
2. Tự động phát hiện và làm mờ con dấu đỏ cơ quan / phù hiệu trường trong không gian màu HSV
   để không vi phạm quy chế Chấm mù (`A01`).
3. Sinh thẻ "Khung chờ dán ảnh minh chứng thực tế" (300 DPI, chuẩn kích thước Word) kèm hướng dẫn góc chụp
   tự nhiên cho giáo viên (chụp từ phía sau lớp, chụp cận cảnh bàn tay học sinh thao tác mô hình/phiếu học tập).
"""
from __future__ import annotations

import argparse
import json
import os
import sys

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


def anonymize_classroom_photo(
    src_img_path: str,
    out_img_path: str,
    blur_faces: bool = True,
    blur_red_stamps: bool = True,
) -> dict:
    """
    Làm mờ tự động khuôn mặt học sinh và con dấu mộc đỏ trên ảnh chụp thực tế.
    Hỗ trợ đường dẫn tiếng Việt Unicode trên Windows (đọc qua numpy.fromfile + cv2.imdecode).
    """
    import cv2
    import numpy as np

    raw_bytes = np.fromfile(src_img_path, dtype=np.uint8)
    img = cv2.imdecode(raw_bytes, cv2.IMREAD_COLOR)
    if img is None:
        raise ValueError(f"Không thể đọc tệp ảnh: {src_img_path}")

    h, w = img.shape[:2]
    faces_blurred = 0
    stamps_blurred = 0

    # 1. Phát hiện & làm mờ khuôn mặt học sinh (Điều 24 Luật 91/2025/QH15)
    if blur_faces:
        gray = cv2.cvtColor(img, cv2.COLOR_BGR2GRAY)
        cascade_names = [
            "haarcascade_frontalface_default.xml",
            "haarcascade_frontalface_alt2.xml",
            "haarcascade_profileface.xml",
        ]
        boxes = []
        for cname in cascade_names:
            cpath = os.path.join(cv2.data.haarcascades, cname)
            if os.path.exists(cpath):
                detector = cv2.CascadeClassifier(cpath)
                found = detector.detectMultiScale(gray, scaleFactor=1.1, minNeighbors=5, minSize=(28, 28))
                for (fx, fy, fw, fh) in found:
                    boxes.append((int(fx), int(fy), int(fw), int(fh)))

        for (fx, fy, fw, fh) in boxes:
            roi = img[fy : fy + fh, fx : fx + fw]
            if roi.size == 0:
                continue
            ksize = max(25, (fw // 3) | 1)
            blurred_roi = cv2.GaussianBlur(roi, (ksize, ksize), 30)
            # Mặt nạ hình elip mềm mại tự nhiên
            mask = np.zeros((fh, fw, 3), dtype=np.uint8)
            cv2.ellipse(mask, (fw // 2, fh // 2), (int(fw * 0.46), int(fh * 0.48)), 0, 0, 360, (255, 255, 255), -1)
            img[fy : fy + fh, fx : fx + fw] = np.where(mask > 0, blurred_roi, roi)
            faces_blurred += 1

    # 2. Phát hiện & làm mờ dấu mộc đỏ cơ quan (Bảo mật Chấm mù A01)
    if blur_red_stamps:
        hsv = cv2.cvtColor(img, cv2.COLOR_BGR2HSV)
        mask1 = cv2.inRange(hsv, np.array([0, 75, 60]), np.array([10, 255, 255]))
        mask2 = cv2.inRange(hsv, np.array([168, 75, 60]), np.array([180, 255, 255]))
        red_mask = cv2.bitwise_or(mask1, mask2)
        kernel = cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (9, 9))
        red_closed = cv2.morphologyEx(red_mask, cv2.MORPH_CLOSE, kernel)

        contours, _ = cv2.findContours(red_closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        for cnt in contours:
            area = cv2.contourArea(cnt)
            if area < (w * h) * 0.002 or area > (w * h) * 0.25:
                continue
            rx, ry, rw, rh = cv2.boundingRect(cnt)
            aspect = rw / max(1.0, float(rh))
            if 0.65 <= aspect <= 1.45 and min(rw, rh) >= 35:
                pad = 8
                y0, y1 = max(0, ry - pad), min(h, ry + rh + pad)
                x0, x1 = max(0, rx - pad), min(w, rx + rw + pad)
                roi = img[y0:y1, x0:x1]
                img[y0:y1, x0:x1] = cv2.GaussianBlur(roi, (45, 45), 35)
                stamps_blurred += 1

    os.makedirs(os.path.dirname(os.path.abspath(out_img_path)), exist_ok=True)
    ext = os.path.splitext(out_img_path)[1] or ".png"
    ok, buf = cv2.imencode(ext, img)
    if not ok:
        raise RuntimeError(f"Không thể ghi tệp ảnh: {out_img_path}")
    buf.tofile(out_img_path)

    return {
        "status": "SUCCESS",
        "input": src_img_path,
        "output": out_img_path,
        "faces_blurred": faces_blurred,
        "red_stamps_blurred": stamps_blurred,
    }


def generate_photo_placeholder_card(
    out_png: str,
    title: str = "Vị trí dán Ảnh minh chứng 1: Hoạt động thảo luận nhóm trên lớp",
    camera_guide: str = (
        "Hướng dẫn góc chụp tự nhiên & đúng Luật Bảo vệ dữ liệu cá nhân 91/2025/QH15:\n"
        "- Chụp từ phía sau lưng học sinh hướng lên bảng chiếu hoặc chụp cận cảnh bàn tay học sinh\n"
        "  đang thao tác trên phiếu học tập / lắp ráp mô hình thực tế.\n"
        "- Không để lộ cận mặt học sinh dưới 16 tuổi hoặc bảng tên trường nếu nộp chế độ Chấm mù."
    ),
    dpi: int = 300,
) -> str:
    """Sinh khung chờ dán ảnh thực tế lớp học gọn gàng, chuẩn font Times New Roman 300 DPI."""
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch

    fig, ax = plt.subplots(figsize=(8.0, 4.2), dpi=dpi, facecolor="#FFFFFF")
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 52)
    ax.axis("off")

    frame = FancyBboxPatch(
        (2, 2),
        96,
        48,
        boxstyle="round,pad=0.4,rounding_size=1.8",
        facecolor="#F8FAFC",
        edgecolor="#64748B",
        linewidth=1.4,
        linestyle="--",
    )
    ax.add_patch(frame)

    ax.text(
        50,
        40,
        f"[{title}]",
        ha="center",
        va="center",
        fontsize=12.5,
        fontfamily="Times New Roman",
        fontweight="bold",
        color="#1F4E79",
    )
    ax.text(
        50,
        22,
        camera_guide,
        ha="center",
        va="center",
        fontsize=10.5,
        fontfamily="Times New Roman",
        fontstyle="italic",
        color="#334155",
        linespacing=1.45,
    )

    os.makedirs(os.path.dirname(os.path.abspath(out_png)), exist_ok=True)
    plt.savefig(out_png, dpi=dpi, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_png


def main():
    parser = argparse.ArgumentParser(description="Bảo vệ dữ liệu hình ảnh học sinh theo Luật 91/2025/QH15 & Chấm mù SKKN")
    parser.add_argument("--image", help="Đường dẫn ảnh chụp thực tế cần làm mờ mặt / dấu đỏ")
    parser.add_argument("--out", help="Đường dẫn ảnh đầu ra")
    parser.add_argument("--make-placeholder", help="Xuất thẻ khung chờ dán ảnh minh chứng tại đường dẫn này")
    parser.add_argument("--title", default="Vị trí dán Ảnh minh chứng 1: Hoạt động nhóm trên lớp", help="Tiêu đề khung chờ ảnh")
    args = parser.parse_args()

    if args.make_placeholder:
        p = generate_photo_placeholder_card(args.make_placeholder, title=args.title)
        print(json.dumps({"status": "SUCCESS", "placeholder_created": p}, ensure_ascii=False, indent=2))
        return

    if args.image:
        out_p = args.out or (os.path.splitext(args.image)[0] + "_ANONYMIZED.png")
        res = anonymize_classroom_photo(args.image, out_p)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    parser.print_help()


if __name__ == "__main__":
    main()
