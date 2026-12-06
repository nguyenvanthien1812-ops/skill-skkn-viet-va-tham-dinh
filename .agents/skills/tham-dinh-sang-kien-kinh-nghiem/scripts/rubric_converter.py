# -*- coding: utf-8 -*-
"""
rubric_converter.py
───────────────────
Bộ Bóc Tách Quy Chuẩn & Biểu Điểm Địa Phương (Local Spec & Rubric Extractor):
Chuyển đổi 1 hoặc nhiều file Công văn hướng dẫn / Đề cương mẫu / Phiếu chấm Sáng kiến
(file Word .docx/.doc hoặc .pdf, kể cả bản scan ảnh OCR) của các Sở GD&ĐT / UBND Xã-Phường
thành tệp cấu hình `local_profile.json` dùng CHUNG cho cả Skill Viết & Skill Thẩm định.
"""
from __future__ import annotations

import os
import re
import sys
import json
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

from .skkn_extractor import extract_skkn_data

# Thứ tự xuất JSON giữ chuẩn như mau_rubric_cac_cap.json; thứ tự khớp ưu tiên riêng để không nhầm nhóm con
PILLAR_DEFS = [
    ("novelty_creativity", "1. Tính mới & Tính sáng tạo (Nhóm D)", ["D"], 30.0, 0.5,
     ("tính mới", "sáng tạo", "độc đáo", "cải tiến cốt lõi", "giải pháp mới")),
    ("effectiveness_evidence", "2. Hiệu quả thiết thực & Minh chứng (Nhóm F)", ["F"], 35.0, 0.5,
     ("tính hiệu quả", "hiệu quả áp dụng", "hiệu quả của sáng kiến", "hiệu quả", "thực nghiệm", "minh chứng", "lợi ích kinh tế", "kết quả đạt được")),
    ("scientific_scalability", "3. Tính khoa học, Logic & Nhân rộng (Nhóm C, E, H)", ["C", "E", "H"], 25.0, 0.4,
     ("tính khoa học", "ứng dụng thực tiễn", "khả năng nhân rộng", "phạm vi ảnh hưởng", "áp dụng đại trà", "cơ sở lý luận", "thực trạng", "tiềm năng mở rộng", "luận đề", "luận chứng")),
    ("format_compliance", "4. Hình thức trình bày & Thể thức (Nhóm A, B)", ["A", "B"], 10.0, 0.4,
     ("hình thức", "thể thức", "trình bày", "bố cục", "hành chính", "chính tả", "quy định chung")),
]
MATCH_PRIORITY_ORDER = [0, 3, 1, 2]  # Kiểm Tính mới & Hình thức trước Hiệu quả & Khoa học


def _strip_ocr_noise(txt: str) -> str:
    """Chuẩn hóa chuỗi OCR PDF cũ hay lẫn chữ số/dấu (ví dụ 'nhi6u' -> 'nhieu', 'c6' -> 'co')."""
    import unicodedata
    s = unicodedata.normalize("NFD", txt or "")
    s = "".join(ch for ch in s if unicodedata.category(ch) != "Mn")
    s = s.lower().replace("đ", "d")
    # Sửa các lỗi OCR số lẫn vào chữ hay gặp trong bản scan tiếng Việt cũ
    s = re.sub(r"(?<=[a-z])5(?=[a-z])", "s", s)
    s = re.sub(r"(?<=[a-z])6(?=[a-z])", "o", s)
    s = re.sub(r"(?<=[a-z])9(?=[a-z])", "g", s)
    s = re.sub(r"(?<=[a-z])1(?=[a-z])", "i", s)
    s = re.sub(r"(?<=[a-z])0(?=[a-z])", "o", s)
    s = re.sub(r"[^a-z0-9\s\.\:\;\-\(\)\/\,]", " ", s)
    return re.sub(r"\s+", " ", s).strip()


def _extract_first_score(text: str) -> Optional[float]:
    m = re.search(r"(\d+(?:[\.,]\d+)?)\s*(?:điểm|đ)\b", text, re.IGNORECASE)
    if m:
        return float(m.group(1).replace(",", "."))
    m_col = re.search(r"^\s*(\d+(?:[\.,]\d+)?)\s*$", text.strip())
    if m_col:
        val = float(m_col.group(1).replace(",", "."))
        if 0.5 <= val <= 100.0:
            return val
    return None


def _is_parent_or_summary_line(txt_low: str) -> bool:
    """Loại bỏ dòng tiêu đề tổng nhóm hoặc dòng tổng điểm để không cộng trùng điểm con."""
    if re.match(r"^(?:[ivx]+|[a-d]|\d+)[\.\)]\s*nội\s+dung\b", txt_low):
        return True
    if re.search(r"\b(?:tổng\s*(?:số\s*)?điểm|cộng\s*điểm|thang\s*điểm)\b", txt_low):
        return True
    return False


def _match_best_pillar(txt_low: str) -> Optional[str]:
    """Ánh xạ 1 dòng tiêu chí vào đúng 1 trụ cột phù hợp nhất."""
    if _is_parent_or_summary_line(txt_low):
        return None
    for idx in MATCH_PRIORITY_ORDER:
        p_key, _, _, _, _, kws = PILLAR_DEFS[idx]
        if any(kw in txt_low for kw in kws):
            return p_key
    return None


def _parse_grade_thresholds(tables: list, full_low: str, scale_mult: float) -> list[dict]:
    """Bóc tách chính xác bảng xếp loại (5 mức như Xuất sắc/Tốt/Khá/Đạt hoặc 4 mức A/B/C/F)."""
    parsed_rows: list[tuple[int, str, str]] = []  # (min_score, raw_label, extra_scope)

    # 1. Ưu tiên bóc từ bảng (chuẩn xác nhất với Phụ lục 3 HDSK2026 & Phiếu chấm Sở)
    for tbl in tables:
        for row in tbl.rows:
            cells = [c.strip() for c in row if c and c.strip()]
            if len(cells) < 2:
                continue
            r_join = " | ".join(cells).lower()
            if any(hdr in r_join for hdr in ("điểm | xếp loại", "mức điểm |", "tiêu chí | điểm")):
                continue

            min_val: Optional[int] = None
            grade_lbl = ""
            extra_lbl = ""
            for ci, c in enumerate(cells):
                cl = c.lower()
                if min_val is None:
                    # "91 - 100", "81 – dưới 91", "Từ 85 đến 100", "Dưới 50 điểm"
                    if re.search(r"dưới\s+\d+\s*(?:điểm)?$", cl) and not re.search(r"\d+\s*[\-–]", cl):
                        min_val = 0
                        continue
                    m_rng = re.search(r"(?:từ\s*)?(\d+(?:[\.,]\d+)?)\s*(?:[\-–]|đến|trở lên)", cl)
                    if m_rng:
                        v = float(m_rng.group(1).replace(",", "."))
                        min_val = int(round(v * (scale_mult if v <= 10.0 and scale_mult > 1.0 else 1.0)))
                        continue
                if not grade_lbl and any(k in cl for k in ("xuất sắc", "loại a", "tốt", "khá", "đạt yêu cầu", "loại b", "loại c", "không đạt", "chưa đạt")):
                    grade_lbl = c
                    if ci + 1 < len(cells):
                        tails = [x for x in cells[ci + 1:] if x and x.lower() not in ("đơn vị cơ sở",)]
                        if tails:
                            extra_lbl = " / ".join(tails)

            if min_val is not None and grade_lbl:
                parsed_rows.append((min_val, grade_lbl, extra_lbl))

    if len(parsed_rows) >= 3:
        parsed_rows.sort(key=lambda x: x[0], reverse=True)
        out_grades: list[dict] = []
        seen_mins = set()
        pass_idx = 0
        for mv, glbl, ext in parsed_rows:
            if mv in seen_mins:
                continue
            seen_mins.add(mv)
            g_low = glbl.lower()
            is_fail = (mv == 0 or "không đạt" in g_low or "chưa đạt" in g_low)
            if is_fail:
                code = "F"
            else:
                if pass_idx == 0:
                    code = "A"
                elif pass_idx == 1:
                    code = "B"
                elif pass_idx == 2:
                    code = "B2" if len(parsed_rows) >= 5 else "C"
                else:
                    code = "C"
                pass_idx += 1
            lbl_full = f"{glbl} ({ext})" if ext else glbl
            out_grades.append({"min": mv, "label": f"{lbl_full} — Theo biểu điểm đơn vị", "code": code})
        if not any(g["min"] == 0 for g in out_grades):
            out_grades.append({"min": 0, "label": "Không đạt", "code": "F"})
        return out_grades

    # 2. Fallback qua văn bản tự do
    cut_a, cut_b, cut_c = 85, 70, 50
    for pat, target_var in [
        (r"(?:loại\s*a|xuất\s*sắc)[^\d\n]{0,25}(?:từ|>=|≥)?\s*(\d+(?:[\.,]\d+)?)", "A"),
        (r"(?:loại\s*b|khá)[^\d\n]{0,25}(?:từ|>=|≥)?\s*(\d+(?:[\.,]\d+)?)", "B"),
        (r"(?:loại\s*c|đạt)[^\d\n]{0,25}(?:từ|>=|≥)?\s*(\d+(?:[\.,]\d+)?)", "C"),
    ]:
        mg = re.search(pat, full_low)
        if mg:
            raw_num = float(mg.group(1).replace(",", "."))
            v = raw_num * scale_mult if scale_mult > 1.0 else (raw_num * 10.0 if raw_num <= 10.0 else raw_num)
            if target_var == "A" and 70 <= v <= 98:
                cut_a = int(round(v))
            elif target_var == "B" and 55 <= v < cut_a:
                cut_b = int(round(v))
            elif target_var == "C" and 40 <= v < cut_b:
                cut_c = int(round(v))

    return [
        {"min": cut_a, "label": "Xuất sắc (Loại A - Theo biểu điểm đơn vị)", "code": "A"},
        {"min": cut_b, "label": "Khá (Loại B - Theo biểu điểm đơn vị)", "code": "B"},
        {"min": cut_c, "label": "Đạt (Loại C - Theo biểu điểm đơn vị)", "code": "C"},
        {"min": 0, "label": "Không đạt", "code": "F"},
    ]


def _extract_local_rules(all_lines: list[str], full_low: str) -> dict:
    """Trích xuất toàn bộ quy chế đặc thù địa phương (Bìa, Đồng tác giả, Đề mục, Định dạng)."""
    norm_ascii = _strip_ocr_noise(full_low)

    # 1. Rọc phách / Chấm mù vs Công khai tên trên trang bìa (loại trừ "không chấm mù"!)
    has_explicit_blind = bool(re.search(r"(?<!không\s)(?:chấm\s+mù|rọc\s+phách|mã\s+phách|không\s+ghi\s+tên\s+trường|ẩn\s+danh)", full_low))
    has_public_cover = any(
        k in full_low for k in (
            "bìa sáng kiến kinh nghiệm phải được ghi",
            "tên tác giả", "năm thực hiện", "chức danh",
            "không chấm mù", "cấp cơ sở", "công khai tên",
        )
    ) or any(k in norm_ascii for k in ("ten tac gia", "mau bia", "nguoi viet"))
    if has_public_cover and not re.search(r"(?<!không\s)(?:rọc\s+phách|mã\s+phách|ẩn\s+danh)", full_low):
        blind_default = False
    elif has_explicit_blind:
        blind_default = True
    else:
        blind_default = True

    # 2. Đồng tác giả (bắt cả bản chuẩn lẫn bản PDF có lớp OCR nhiễu hoặc câu khẳng định "của từng cá nhân")
    flat_ascii = norm_ascii
    allow_coauthors = not (
        bool(re.search(r"không\s+công\s+nhận\s+(?:các\s+)?sáng\s+kiến\s+của\s+nhiều\s+tác\s+giả|không\s+(?:có|công\s+nhận)\s+đồng\s+tác\s+giả|sản\s+phẩm\s+trí\s+tuệ\s+của\s+từng\s+cá\s+nhân", full_low))
        or bool(re.search(r"kh.{1,4}ng\s+c.{1,4}ng\s+nh.{1,4}n.{0,18}nhi.{1,4}u\s+t[aá]c\s+gi|san\s+pham\s+tri\s+tue\s+cua\s+tung\s+ca\s+nhan", flat_ascii))
    )

    # 3. Trật tự trang bìa nếu quy định rõ ("theo trật tự sau: ...")
    cover_fields: list[str] = []
    for ln in all_lines:
        m_cov = re.search(r"trật\s+tự\s+sau\s*:\s*(.+)", ln, re.IGNORECASE)
        if m_cov:
            raw_seq = m_cov.group(1).strip().rstrip(".")
            parts = [re.sub(r"\s+", " ", p).strip() for p in re.split(r"\s*;\s*", raw_seq) if p.strip()]
            if len(parts) >= 3:
                cover_fields = parts
                break

    # 4. Kiểu dàn ý địa phương (tương thích cả text chuẩn lẫn OCR PDF như 1395)
    outline_style = "mau_5_toan_quoc"
    if (
        ("đề cương sáng kiến" in full_low and "chương 1" in full_low)
        or ("khuyến nghị" in full_low)
        or (re.search(r"ch.{1,4}ng\s*[1l].{0,400}ch.{1,4}ng\s*3", norm_ascii) and ("khuyen ngh" in norm_ascii or "gi.{1,4}i ph.{1,4}p" in norm_ascii))
    ):
        outline_style = "khanh_hoa_1395"
    elif "2829" in full_low or ("chương i" in full_low and "phụ lục 1" in full_low):
        outline_style = "tphcm_2829"
    elif "mẫu m1" in full_low or "mẫu m2" in full_low:
        outline_style = "hai_phong_m1_m2"

    # 5. Tiểu mục bắt buộc đặc thù
    required_subsections = {
        "giat_thuyet": ("giả thuyết nghiên cứu" in full_low or bool(re.search(r"gi.\s*thuy.t\s+nghi", norm_ascii))),
        "chu_dau_tu": ("chủ đầu tư thực hiện" in full_low or bool(re.search(r"ch[uủ]\s*đ[aầ]u\s*t[uư]\s*th[uự]c\s*hi[eệ]n|chu\s*dau\s*tu\s*thuc\s*hien|ch.{1,3}\s*[dđ].{1,3}u\s*t[uư]\s*th.{1,4}c\s*hi.{1,3}n", full_low + "\n" + norm_ascii))),
        "solution_goal": ("mục tiêu của giải pháp" in full_low or "muc tieu cua giai phap" in norm_ascii or "muc tieu cia giai phap" in norm_ascii),
        "solution_type": (
            "thuộc loại gp nào" in full_low
            or ("giải pháp kỹ thuật" in full_low and "giải pháp tác nghiệp" in full_low)
            or bool(re.search(r"xac\s+dinh\s+gp\s+thuoc\s+loai|gp\s+ky\s+thuat", norm_ascii))
        ),
        "solution_pros_cons": (
            ("ưu điểm" in full_low and ("nhược điểm" in full_low or "hạn chế" in full_low))
            or bool(re.search(r"[uư]u\s*[dđ]i[eể]m.{0,40}nh[uư][oơ]c\s*[dđ]i[eể]m|uu\s*diem.{0,40}nhuoc\s*diem|(?:[uư]u|tru)\s*[dđ]i.{1,3}m.{0,45}nh[uư][oơg]{1,2}c\s*[dđ]i.{1,3}m", full_low + "\n" + norm_ascii))
        ),
        "luan_de_luan_chung": ("luận đề" in full_low and "luận điểm" in full_low and "luận chứng" in full_low),
    }

    # 6. Vị trí đặt phiếu nhận xét Hội đồng & Thông số Word
    council_frame_pos = "front" if (
        re.search(r"bìa\s+phụ.{0,80}(?:phiếu\s+đánh\s+giá|nhận\s+xét).{0,80}mục\s+lục", full_low, re.DOTALL)
        or re.search(r"b[iì]a\s+ph[uụ].{0,90}nh[aâ]n\s+x[eé]t.{0,90}m[uụ]c\s+l[uụ]c", norm_ascii, re.DOTALL)
    ) else "end"

    font_sz = 14
    m_fs = re.search(r"cỡ\s+chữ\s*(1[34])", full_low)
    if m_fs:
        font_sz = int(m_fs.group(1))

    line_sp = "single_6pt" if ("dãn dòng đơn" in full_low or "giãn dòng đơn" in full_low or "dan dong don" in norm_ascii) else 1.35

    m_ext = re.search(r"ít\s+nhất\s+0?(\d).{0,80}ngoài\s+cơ\s+sở", full_low, re.DOTALL) or re.search(r"[ií]t\s+nh[aâ]t\s+0?(\d).{0,90}ngo[aà]i\s+c[oơ]\s+s[oở]", norm_ascii, re.DOTALL)
    min_ext_units = int(m_ext.group(1)) if m_ext else 0

    has_legacy_district = bool(re.search(r"ubnd\s+huyện|phòng\s+(?:giáo\s+dục\s+và\s+đào\s+tạo|gd&đt)|ubnd\s+huyen|phong\s+gd", norm_ascii + "\n" + full_low))
    two_tier_note = (
        "Văn bản hướng dẫn có cụm 'UBND huyện / Phòng GD&ĐT' (trước 2025). Theo mô hình Chính quyền 2 cấp 2026, khi viết bìa/kiến nghị hãy tự động đổi sang UBND Xã/Phường hoặc Sở GD&ĐT."
        if has_legacy_district else ""
    )

    return {
        "blind_review_default": blind_default,
        "allow_coauthors": allow_coauthors,
        "cover_fields": cover_fields,
        "outline_style": outline_style,
        "required_subsections": required_subsections,
        "council_frame_position": council_frame_pos,
        "include_sub_cover": bool(re.search(r"b[iì]a\s+ph[uụ]|bia\s+phu", full_low + "\n" + norm_ascii)),
        "typography": {
            "font": "Times New Roman",
            "font_size_pt": font_sz,
            "line_spacing": line_sp,
            "margins_cm": {"top": 2.0, "bottom": 2.0, "left": 3.0, "right": 2.0},
        },
        "min_external_units": min_ext_units,
        "two_tier_gov_warning": two_tier_note,
    }


def convert_rubric_doc_to_json(
    doc_path: str | list[str],
    out_json_path: str = "",
    extra_doc_paths: Optional[list[str]] = None,
) -> dict:
    """
    Bóc tách 1 hoặc nhiều file Công văn / Đề cương / Phiếu chấm Word/PDF của Sở/UBND Xã
    thành tệp `local_profile.json` tương thích cả Skill Viết lẫn Skill Thẩm định.
    """
    if isinstance(doc_path, (list, tuple)):
        paths = [p for p in doc_path if p]
    else:
        paths = [p.strip('"').strip("'") for p in re.split(r"\s*;\s*", str(doc_path)) if p.strip()]
    if extra_doc_paths:
        paths.extend(p for p in extra_doc_paths if p)

    all_lines: list[str] = []
    all_tables: list = []
    src_names: list[str] = []
    per_doc_data: list[tuple[str, list[str], list]] = []
    for p in paths:
        d = extract_skkn_data(p, enable_ocr_pdf=True)
        bname = os.path.basename(p)
        src_names.append(bname)
        p_lines = [par.text.strip() for par in d.paragraphs if par.text and par.text.strip()]
        p_tbls = list(d.tables)
        per_doc_data.append((bname, p_lines, p_tbls))
        all_lines.extend(p_lines)
        all_tables.extend(p_tbls)

    full_low = "\n".join(all_lines).lower()
    rubric_name = f"Quy chuẩn địa phương trích xuất từ {', '.join(src_names)}"
    for ln in all_lines[:20]:
        if any(k in ln.lower() for k in ("phiếu chấm", "thang điểm", "hướng dẫn đánh giá", "tiêu chí đánh giá", "hướng dẫn chấm")):
            rubric_name = ln[:120]
            break

    local_rules = _extract_local_rules(all_lines, full_low)
    blind_default = local_rules["blind_review_default"]
    require_adv_stats = any(k in full_low for k in ("t-test", "độ lệch chuẩn", "cấp tỉnh", "smd", "thống kê toán học"))

    min_pages, max_pages = 12, 35
    m_pg_range = re.search(r"(\d{1,2})\s*[\-–đến]+\s*(\d{1,2})\s*trang", full_low)
    if m_pg_range:
        a, b = int(m_pg_range.group(1)), int(m_pg_range.group(2))
        if 3 <= a < b <= 60:
            min_pages, max_pages = a, b
    else:
        m_pg_max = re.search(r"(?:không\s+quá|tối\s+đa)\s*(\d{1,2})\s*trang", full_low)
        if m_pg_max:
            max_pages = max(10, int(m_pg_max.group(1)))

    def _collect_doc_scoring(d_lines: list[str], d_tbls: list) -> dict[str, float]:
        c_items: list[tuple[str, float]] = []
        seen_stems: set[str] = set()
        for tbl in d_tbls:
            for row in tbl.rows:
                row_txt = " ".join(c for c in row if c)
                r_low = re.sub(r"\s+", " ", row_txt.lower()).strip()
                if not r_low or _is_parent_or_summary_line(r_low):
                    continue
                sc = None
                for cell in reversed(row):
                    sc = _extract_first_score(cell)
                    if sc is not None:
                        break
                if sc is not None and 0.5 <= sc < 95.0:
                    stem = r_low[:45]
                    if stem not in seen_stems:
                        seen_stems.add(stem)
                        c_items.append((r_low, sc))
        for ln in d_lines:
            ln_low = re.sub(r"\s+", " ", ln.lower()).strip()
            if len(ln_low) <= 140 and re.search(r"(?:\b\d+(?:[\.,]\d+)?\s*(?:điểm|đ)\b|[:\-]\s*\d+(?:[\.,]\d+)?\s*$)", ln_low):
                if _is_parent_or_summary_line(ln_low):
                    continue
                sc = _extract_first_score(ln)
                if sc is not None and 0.5 <= sc < 95.0:
                    stem = ln_low[:45]
                    if stem not in seen_stems:
                        seen_stems.add(stem)
                        c_items.append((ln_low, sc))
        pts_map: dict[str, float] = {}
        for t_low, p_val in c_items:
            pk = _match_best_pillar(t_low)
            if pk:
                pts_map[pk] = pts_map.get(pk, 0.0) + p_val
        return pts_map

    # Nếu truyền nhiều file (vd 1395 + Phụ lục 3 2026), ưu tiên file có biểu điểm chuẩn đầy đủ 4 trụ cột / tổng ~100 và năm mới hơn
    raw_pillar_pts: dict[str, float] = {}
    best_score_rank = (-1, -1, 0.0)
    for bname, d_lines, d_tbls in per_doc_data:
        pts_d = _collect_doc_scoring(d_lines, d_tbls)
        s_d = sum(pts_d.values())
        is_recent = 1 if ("2026" in bname or "2025" in bname or "2027" in bname) else 0
        near_100 = 1 if 95.0 <= s_d <= 105.0 else 0
        rank = (len(pts_d), near_100 + is_recent, s_d)
        if rank > best_score_rank and len(pts_d) >= 2:
            best_score_rank = rank
            raw_pillar_pts = pts_d
    if not raw_pillar_pts:
        raw_pillar_pts = _collect_doc_scoring(all_lines, all_tables)

    sum_found = sum(raw_pillar_pts.values())
    if len(raw_pillar_pts) >= 2 and sum_found > 0:
        scale_factor = 100.0 / sum_found
        pillars_out = {}
        running = 0.0
        for idx_p, (p_key, p_lbl, p_grps, def_pts, min_r, _) in enumerate(PILLAR_DEFS):
            base_v = raw_pillar_pts.get(p_key, def_pts * (sum_found / 100.0))
            if idx_p == len(PILLAR_DEFS) - 1:
                scaled_v = round(max(5.0, 100.0 - running), 1)
            else:
                scaled_v = round(base_v * scale_factor, 1)
                running += scaled_v
            pillars_out[p_key] = {
                "label": p_lbl,
                "max_points": scaled_v,
                "min_pass_ratio": min_r,
                "groups": p_grps,
            }
    else:
        pillars_out = {
            p_key: {"label": p_lbl, "max_points": def_pts, "min_pass_ratio": min_r, "groups": p_grps}
            for p_key, p_lbl, p_grps, def_pts, min_r, _ in PILLAR_DEFS
        }

    scale_mult = 10.0 if (0.0 < sum_found <= 12.5) else (5.0 if (12.5 < sum_found <= 24.0) else 1.0)
    grades_out = _parse_grade_thresholds(all_tables, full_low, scale_mult)

    rubric_obj = {
        "name": rubric_name,
        "source_files": src_names,
        "source_file": src_names[0] if src_names else "",
        "blind_review_default": blind_default,
        "min_pages": min_pages,
        "max_pages": max_pages,
        "max_theory_ratio": 0.25,
        "min_solution_ratio": 0.55,
        "require_advanced_stats": require_adv_stats,
        "pillars": pillars_out,
        "grades": grades_out,
        "local_rules": local_rules,
    }

    if out_json_path:
        os.makedirs(os.path.dirname(os.path.abspath(out_json_path)), exist_ok=True)
        with open(out_json_path, "w", encoding="utf-8") as f:
            json.dump(rubric_obj, f, ensure_ascii=False, indent=2)

    return rubric_obj
