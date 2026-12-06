# -*- coding: utf-8 -*-
"""
vision_ocr_auditor.py
─────────────────────
Động cơ OCR Ngoại tuyến (RapidOCR ONNX) & Pháp y Hình ảnh (OpenCV) 100% Offline:
  1. Tự động OCR file PDF scan ảnh (không có lớp text) để chạy trọn vẹn 65 Tiêu chí Vàng.
  2. Quét chữ bên trong ảnh nhúng (word/media/* hoặc PDF) phát hiện tên trường, SĐT, bảng điểm PII bị lọt (A01, A08, E07).
  3. Phát hiện dấu đỏ tròn cơ quan/nhà trường trên trang bìa/ảnh scan khi Chấm mù (A01).
  4. Phát hiện ảnh chụp cận mặt trẻ em/học sinh rõ nét chưa làm mờ theo Luật BVDLCN 91/2025/QH15 (A08).
"""
from __future__ import annotations

import os
import re
import sys
import unicodedata
import zipfile
from dataclasses import dataclass, field
from typing import Optional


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

try:
    import numpy as np
    import cv2
    HAS_CV2 = True
except ImportError:
    HAS_CV2 = False

try:
    from rapidocr_onnxruntime import RapidOCR
    HAS_RAPIDOCR = True
except ImportError:
    HAS_RAPIDOCR = False

_OCR_SINGLETON = None
_FACE_CASCADE_SINGLETON = None

def _fold_vi(txt: str) -> str:
    """Chuẩn hóa bỏ dấu tiếng Việt để chống sót khi OCR nhận diện rớt dấu thanh."""
    s = (txt or "").replace("đ", "d").replace("Đ", "D")
    nfd = unicodedata.normalize("NFD", s)
    return "".join(ch for ch in nfd if unicodedata.category(ch) != "Mn")


RE_IMG_SCHOOL = re.compile(
    r"truong\s+(?:mam non|tieu hoc|thcs|thpt|th&thcs)\s+([A-Z][A-Za-z0-9\s]{2,32})",
    re.IGNORECASE,
)
RE_IMG_DEFUNCT = re.compile(
    r"(?:phong\s+giao\s+duc\s+va\s+dao\s+tao|phong\s+gd\s*&?\s*dt|ubnd\s+(?:huyen|quan|thi\s+xa))",
    re.IGNORECASE,
)


@dataclass
class VisualAuditResult:
    ocr_images_scanned: int = 0
    blind_image_leaks: list[str] = field(default_factory=list)       # A01 (tên trường trong ảnh hoặc dấu đỏ)
    pii_image_leaks: list[str] = field(default_factory=list)         # A08 (ảnh lộ mặt rõ chưa mờ hoặc bảng danh sách HS)
    defunct_image_agencies: list[str] = field(default_factory=list)  # E07 (ảnh chụp còn Phòng GD&ĐT cũ)


def _get_ocr_engine():
    global _OCR_SINGLETON
    if not HAS_RAPIDOCR:
        return None
    if _OCR_SINGLETON is None:
        _OCR_SINGLETON = RapidOCR()
    return _OCR_SINGLETON


def _get_face_cascade():
    global _FACE_CASCADE_SINGLETON
    if not HAS_CV2:
        return None
    if _FACE_CASCADE_SINGLETON is None:
        clf = getattr(cv2, "CascadeClassifier", None)
        if clf is not None:
            try:
                hc_path = os.path.join(cv2.data.haarcascades, "haarcascade_frontalface_default.xml")
                if os.path.isfile(hc_path):
                    _FACE_CASCADE_SINGLETON = clf(hc_path)
            except Exception:
                _FACE_CASCADE_SINGLETON = False
        else:
            _FACE_CASCADE_SINGLETON = False
    return _FACE_CASCADE_SINGLETON if _FACE_CASCADE_SINGLETON else None


def _decode_bgr(raw_bytes: bytes):
    if not HAS_CV2 or not raw_bytes:
        return None
    arr = np.frombuffer(raw_bytes, dtype=np.uint8)
    return cv2.imdecode(arr, cv2.IMREAD_COLOR)


def _ocr_bgr_lines(img_bgr) -> list[str]:
    engine = _get_ocr_engine()
    if engine is None or img_bgr is None:
        return []
    try:
        res, _ = engine(img_bgr)
        if not res:
            return []
        lines: list[str] = []
        for item in res:
            if len(item) >= 3 and item[1]:
                score = float(item[2]) if isinstance(item[2], (int, float, str)) else 1.0
                if score >= 0.45:
                    lines.append(str(item[1]).strip())
        return lines
    except Exception:
        return []


def _has_red_official_stamp(img_bgr) -> bool:
    """Nhận diện dấu đỏ tròn/oval của cơ quan hành chính/nhà trường trên trang ảnh/bản scan."""
    if not HAS_CV2 or img_bgr is None:
        return False
    h_img, w_img = img_bgr.shape[:2]
    if h_img < 120 or w_img < 120:
        return False
    hsv = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2HSV)
    mask1 = cv2.inRange(hsv, np.array([0, 90, 70]), np.array([10, 255, 255]))
    mask2 = cv2.inRange(hsv, np.array([168, 90, 70]), np.array([180, 255, 255]))
    mask = cv2.bitwise_or(mask1, mask2)

    kernel = np.ones((5, 5), np.uint8)
    closed = cv2.morphologyEx(mask, cv2.MORPH_CLOSE, kernel)
    contours, _ = cv2.findContours(closed, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    img_area = float(h_img * w_img)
    for cnt in contours:
        x, y, bw, bh = cv2.boundingRect(cnt)
        if bw < 28 or bh < 28:
            continue
        box_area = float(bw * bh)
        aspect = bw / max(1.0, float(bh))
        red_pixels = float(cv2.countNonZero(mask[y: y + bh, x: x + bw]))
        red_density = red_pixels / max(1.0, box_area)
        # Con dấu hành chính gần tròn/vuông (0.70..1.45) với mật độ mực đỏ vòng rỗng 0.08..0.72 (không phải khối đặc >0.82)
        if 0.70 <= aspect <= 1.45 and (0.001 * img_area <= box_area <= 0.18 * img_area) and (0.08 <= red_density <= 0.72):
            return True
    return False


def _count_unblurred_faces(img_bgr, text_lines_count: int = 0) -> int:
    """
    Đếm khuôn mặt chụp rõ nét (bỏ qua mặt đã làm mờ sâu bằng GaussianBlur hoặc icon đơn sắc).
    Ưu tiên Haar Cascade (OpenCV 4.x), tự động dự phòng bằng bộ lọc vùng da YCrCb + độ nét Laplacian (OpenCV 5.x).
    """
    if not HAS_CV2 or img_bgr is None:
        return 0
    h_img, w_img = img_bgr.shape[:2]
    if h_img < 140 or w_img < 140:
        return 0

    gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
    cascade = _get_face_cascade()
    if cascade is not None:
        try:
            gray_eq = cv2.equalizeHist(gray)
            faces = cascade.detectMultiScale(gray_eq, scaleFactor=1.15, minNeighbors=6, minSize=(36, 36))
            sharp_count = 0
            for (x, y, w, h) in faces:
                roi_gray = gray[y: y + h, x: x + w]
                roi_bgr = img_bgr[y: y + h, x: x + w]
                lap_var = float(cv2.Laplacian(roi_gray, cv2.CV_64F).var())
                ycrcb = cv2.cvtColor(roi_bgr, cv2.COLOR_BGR2YCrCb)
                skin_mask = cv2.inRange(ycrcb, np.array([0, 130, 75]), np.array([255, 178, 132]))
                skin_ratio = float(np.count_nonzero(skin_mask)) / max(1.0, float(w * h))
                if lap_var >= 30.0 and skin_ratio >= 0.22:
                    sharp_count += 1
            return sharp_count
        except Exception:
            pass

    # Dự phòng cho OpenCV 5.0+ (không còn CascadeClassifier): chỉ kiểm tra ảnh màu có ít chữ (ảnh hoạt động lớp học)
    if text_lines_count > 10:
        return 0
    hsv = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2HSV)
    if float(np.std(hsv[:, :, 1])) < 18.0:
        return 0
    ycrcb = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2YCrCb)
    skin_mask = cv2.inRange(ycrcb, np.array([50, 135, 80]), np.array([240, 173, 125]))
    kernel = np.ones((7, 7), np.uint8)
    skin_clean = cv2.morphologyEx(skin_mask, cv2.MORPH_OPEN, kernel)
    contours, _ = cv2.findContours(skin_clean, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    img_area = float(h_img * w_img)
    sharp_faces = 0
    for cnt in contours:
        area = cv2.contourArea(cnt)
        x, y, bw, bh = cv2.boundingRect(cnt)
        if bw < 48 or bh < 48:
            continue
        box_area = float(bw * bh)
        aspect = bw / max(1.0, float(bh))
        # Chỉ tính vùng đầu/mặt cân đối chiếm 1.5%..40% khung ảnh và có chi tiết mắt/mũi sắc nét (Laplacian >= 45)
        if 0.65 <= aspect <= 1.35 and (0.015 * img_area <= box_area <= 0.40 * img_area) and (area / max(1.0, box_area) >= 0.45):
            lap_var = float(cv2.Laplacian(gray[y: y + bh, x: x + bw], cv2.CV_64F).var())
            if lap_var >= 45.0:
                sharp_faces += 1
    return sharp_faces


def ocr_scanned_pdf(pdf_path: str, max_pages: int = 16, dpi: int = 150) -> list[str]:
    """Chạy OCR ngoại tuyến cho file PDF dạng scan ảnh (trả về danh sách văn bản theo trang)."""
    if not HAS_CV2 or not HAS_RAPIDOCR:
        return []
    try:
        import fitz
    except ImportError:
        return []

    pages_out: list[str] = []
    try:
        with fitz.open(pdf_path) as pdf_doc:
            n = len(pdf_doc)
            if n <= max_pages:
                indices = list(range(n))
            else:
                indices = list(range(12)) + list(range(max(12, n - (max_pages - 12)), n))
            for idx in indices:
                pg = pdf_doc[idx]
                pix = pg.get_pixmap(dpi=dpi, alpha=False)
                img_rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
                img_bgr = cv2.cvtColor(img_rgb, cv2.COLOR_RGB2BGR)
                lines = _ocr_bgr_lines(img_bgr)
                pages_out.append("\n".join(lines))
    except Exception:
        return []
    return pages_out


def _scan_single_image_bytes(
    label: str,
    raw_bytes: bytes,
    res: VisualAuditResult,
    author_hint: str,
    school_hint: str,
    check_text: bool = True,
):
    img_bgr = _decode_bgr(raw_bytes)
    if img_bgr is None:
        return
    h, w = img_bgr.shape[:2]
    if w < 120 or h < 80:
        return
    res.ocr_images_scanned += 1

    # 1. Dấu đỏ cơ quan trên ảnh/scan
    try:
        if _has_red_official_stamp(img_bgr):
            res.blind_image_leaks.append(f"{label}: phát hiện dấu đỏ xác nhận của nhà trường/cơ quan (lộ đơn vị nếu chấm mù).")
    except Exception:
        pass

    # 2. Quét OCR chữ trong ảnh (chống lộ tên trường/PII giấu trong ảnh chụp màn hình)
    ocr_lines: list[str] = []
    if check_text:
        ocr_lines = _ocr_bgr_lines(img_bgr)
        joined = " ".join(ocr_lines)
        if joined:
            folded = _fold_vi(joined)
            folded_low = folded.lower()

            m_sch = RE_IMG_SCHOOL.search(folded)
            if m_sch:
                tail = m_sch.group(1).strip()
                first_tok = tail.split()[0].upper() if tail.split() else ""
                if first_tok not in ("X", "Y", "Z", "A", "B", "C", "ABC") and not tail.lower().startswith(("cua", "tai", "tren", "nay", "do")):
                    res.blind_image_leaks.append(f"{label} (OCR ảnh): lộ tên '{m_sch.group(0).strip()}'.")

            if author_hint and len(author_hint) > 4 and _fold_vi(author_hint).lower() in folded_low:
                res.blind_image_leaks.append(f"{label} (OCR ảnh): lộ tên tác giả '{author_hint}'.")
            if school_hint and len(school_hint) > 4 and _fold_vi(school_hint).lower() in folded_low:
                res.blind_image_leaks.append(f"{label} (OCR ảnh): lộ tên trường '{school_hint}'.")

            m_def = RE_IMG_DEFUNCT.search(folded)
            if m_def:
                res.defunct_image_agencies.append(f"{label} (OCR ảnh): '{m_def.group(0)}'.")

            if ("ho va ten" in folded_low or "ngay sinh" in folded_low or "danh sach" in folded_low) and (
                re.search(r"\b0[35789]\d{8}\b", joined) or re.search(r"\d{1,2}/\d{1,2}/20\d{2}", joined)
            ):
                res.pii_image_leaks.append(f"{label} (OCR ảnh): ảnh chụp danh sách có họ tên kèm SĐT/ngày sinh học sinh.")

    # 3. Khuôn mặt học sinh rõ nét chưa làm mờ
    try:
        n_faces = _count_unblurred_faces(img_bgr, text_lines_count=len(ocr_lines))
        if n_faces >= 1:
            res.pii_image_leaks.append(
                f"{label}: phát hiện {n_faces} khuôn mặt rõ nét chưa làm mờ (cần che mờ hoặc xin phép phụ huynh theo Luật 91/2025/QH15)."
            )
    except Exception:
        pass


def audit_visual_evidence(
    file_path: str,
    file_ext: str,
    author_hint: str = "",
    school_hint: str = "",
    max_images: int = 12,
    enable_ocr: bool = True,
) -> VisualAuditResult:
    """Kiểm tra toàn bộ ảnh nhúng trong .docx (word/media) hoặc .pdf bằng OCR + Thị giác máy tính."""
    res = VisualAuditResult()
    if not HAS_CV2:
        return res

    scanned = 0
    if file_ext == ".docx":
        try:
            with zipfile.ZipFile(file_path, "r") as zf:
                for name in sorted(zf.namelist()):
                    if scanned >= max_images:
                        break
                    if name.startswith("word/media/") and name.lower().endswith((".png", ".jpg", ".jpeg", ".bmp")):
                        info = zf.getinfo(name)
                        if info.file_size < 7000:
                            continue
                        _scan_single_image_bytes(
                            f"Ảnh {os.path.basename(name)}",
                            zf.read(name),
                            res,
                            author_hint,
                            school_hint,
                            check_text=enable_ocr,
                        )
                        scanned += 1
        except Exception:
            pass
    elif file_ext == ".pdf":
        try:
            import fitz
            seen_xrefs = set()
            with fitz.open(file_path) as pdf_doc:
                # Quét ảnh nhúng
                for p_i, pg in enumerate(pdf_doc, start=1):
                    if scanned >= max_images:
                        break
                    for img_meta in pg.get_images(full=True):
                        xref = img_meta[0]
                        if xref in seen_xrefs or scanned >= max_images:
                            continue
                        seen_xrefs.add(xref)
                        ext_d = pdf_doc.extract_image(xref)
                        raw = ext_d.get("image", b"")
                        if len(raw) < 7000:
                            continue
                        _scan_single_image_bytes(
                            f"Ảnh trang {p_i} (PDF)",
                            raw,
                            res,
                            author_hint,
                            school_hint,
                            check_text=enable_ocr,
                        )
                        scanned += 1
                # Quét dấu đỏ trên trang bìa / trang cuối nếu có chữ ký xác nhận
                for p_idx in sorted({0, len(pdf_doc) - 1}):
                    if 0 <= p_idx < len(pdf_doc):
                        pix = pdf_doc[p_idx].get_pixmap(dpi=110, alpha=False)
                        img_rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
                        img_bgr = cv2.cvtColor(img_rgb, cv2.COLOR_RGB2BGR)
                        if _has_red_official_stamp(img_bgr):
                            res.blind_image_leaks.append(f"Trang {p_idx + 1} (PDF): phát hiện dấu đỏ cơ quan/nhà trường trên trang bìa hoặc xác nhận.")
        except Exception:
            pass

    return res
