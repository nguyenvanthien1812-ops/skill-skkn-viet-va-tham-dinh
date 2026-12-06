# -*- coding: utf-8 -*-
"""
data_auditor.py
───────────────
Kiểm toán Toán học các Bảng Số liệu Thực nghiệm (F01-F05), Kiểm tra Link Minh chứng (F07),
và Quét Chuẩn Danh mục Đánh giá Học sinh / Thuật ngữ GDPT 2018 / Hiệu lực Văn bản 2026 (E01-E04).
Bao gồm kiểm định GRIM (Granularity-Related Inconsistency) phát hiện tỷ lệ % bịa đặt không thể
chia chẵn ra số nguyên học sinh!
"""
from __future__ import annotations

import os
import re
import sys
import urllib.request
import urllib.error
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

from .skkn_extractor import SKKNData, TableInfo
from .stats_calculator import audit_statistical_claims
from .vision_ocr_auditor import audit_visual_evidence
from .online_ref_verifier import RefOnlineCheckResult, verify_references_online


@dataclass
class TableAuditIssue:
    table_index: int        # 1-based
    issue_code: str         # F02, F03, F04
    description: str
    sample_row: str = ""


@dataclass
class LinkCheckResult:
    url: str
    status: str             # OK / DEAD / ACCESS_DENIED / UNCHECKED
    detail: str = ""


@dataclass
class DataAuditReport:
    has_baseline_survey: bool = False
    has_post_experiment_data: bool = False
    has_control_group: bool = False
    has_attitude_or_qualitative_metric: bool = False
    has_unit_confirmation: bool = False
    detected_sample_sizes: list[tuple[str, int]] = field(default_factory=list)
    sample_size_mismatch: bool = False
    table_issues: list[TableAuditIssue] = field(default_factory=list)
    outdated_eval_terms: list[tuple[int, str]] = field(default_factory=list)     # E01
    outdated_gdpt2006_terms: list[tuple[int, str]] = field(default_factory=list) # E02
    expired_legal_docs: list[tuple[int, str, str]] = field(default_factory=list) # E03: (p_idx, old_doc, replacement)
    has_digital_ai_topic: bool = False
    cites_tt02_or_qd3439: bool = False
    link_results: list[LinkCheckResult] = field(default_factory=list)
    defunct_agency_mentions: list[tuple[str, str]] = field(default_factory=list)   # E07
    student_pii_leaks: list[tuple[str, str]] = field(default_factory=list)         # A08: (kind, detail)
    has_advanced_stats: bool = False                                               # F09
    stats_audit_issues: list[str] = field(default_factory=list)                    # F09 kiểm toán toán học
    stats_verified_summaries: list[str] = field(default_factory=list)              # F09 tóm tắt kiểm toán
    pre_post_top_tier_pcts: list[tuple[int, str, float, float]] = field(default_factory=list)
    citation_hallucinations: list[str] = field(default_factory=list)               # G12
    unreferenced_tltk_note: str = ""                                               # G12 TLTK hình thức
    online_ref_results: list[RefOnlineCheckResult] = field(default_factory=list)   # G12 đối chiếu online Crossref/OpenAlex
    visual_images_scanned: int = 0                                                 # OCR/OpenCV
    visual_blind_leaks: list[str] = field(default_factory=list)                    # A01 ảnh / dấu đỏ
    visual_pii_leaks: list[str] = field(default_factory=list)                      # A08 ảnh / mặt học sinh
    activity_overtime_warnings: list[str] = field(default_factory=list)            # E06
    chemical_or_notation_warnings: list[str] = field(default_factory=list)         # E05


# Văn bản đã hết hiệu lực tính đến 11/2026: (regex, tên cũ, mô tả văn bản thay thế, cụm chữ thay thế ngắn dùng cho Auto-Fix)
EXPIRED_LEGAL_MAP = [
    (re.compile(r"(?:luật\s+khoa\s+học\s+và\s+công\s+nghệ\s+(?:năm\s+)?2013|29/2013/QH13)", re.IGNORECASE),
     "Luật KH&CN 2013 (29/2013/QH13)",
     "Luật Khoa học, Công nghệ và Đổi mới sáng tạo số 93/2025/QH15 (hiệu lực 01/10/2025)",
     "Luật Khoa học, Công nghệ và Đổi mới sáng tạo số 93/2025/QH15"),
    (re.compile(r"98/2023/NĐ-CP", re.IGNORECASE), "Nghị định 98/2023/NĐ-CP",
     "Nghị định 368/2026/NĐ-CP (hiệu lực từ 01/10/2026)", "368/2026/NĐ-CP"),
    (re.compile(r"152/2025/NĐ-CP", re.IGNORECASE), "Nghị định 152/2025/NĐ-CP",
     "Nghị định 368/2026/NĐ-CP (hiệu lực từ 01/10/2026)", "368/2026/NĐ-CP"),
    (re.compile(r"01/2024/TT-BNV", re.IGNORECASE), "Thông tư 01/2024/TT-BNV",
     "Thông tư 25/2026/TT-BNV (hiệu lực từ 01/10/2026)", "25/2026/TT-BNV"),
    (re.compile(r"15/2025/TT-BNV", re.IGNORECASE), "Thông tư 15/2025/TT-BNV",
     "Thông tư 25/2026/TT-BNV (hiệu lực từ 01/10/2026)", "25/2026/TT-BNV"),
    (re.compile(r"29/2023/TT-BGDĐT", re.IGNORECASE), "Thông tư 29/2023/TT-BGDĐT",
     "Thông tư 67/2026/TT-BGDĐT (hiệu lực từ 01/10/2026)", "67/2026/TT-BGDĐT"),
    (re.compile(r"07/2026/TT-BGDĐT", re.IGNORECASE), "Thông tư 07/2026/TT-BGDĐT",
     "Thông tư 67/2026/TT-BGDĐT (hiệu lực từ 01/10/2026)", "67/2026/TT-BGDĐT"),
    (re.compile(r"21/2020/TT-BGDĐT", re.IGNORECASE), "Thông tư 21/2020/TT-BGDĐT",
     "Thông tư 67/2026/TT-BGDĐT (hiệu lực từ 01/10/2026)", "67/2026/TT-BGDĐT"),
    (re.compile(r"58/2011/TT-BGDĐT", re.IGNORECASE), "Thông tư 58/2011/TT-BGDĐT",
     "Thông tư 22/2021/TT-BGDĐT (đánh giá HS THCS/THPT)", "22/2021/TT-BGDĐT"),
    (re.compile(r"26/2020/TT-BGDĐT", re.IGNORECASE), "Thông tư 26/2020/TT-BGDĐT",
     "Thông tư 22/2021/TT-BGDĐT (đánh giá HS THCS/THPT)", "22/2021/TT-BGDĐT"),
    (re.compile(r"30/2014/TT-BGDĐT", re.IGNORECASE), "Thông tư 30/2014/TT-BGDĐT",
     "Thông tư 27/2020/TT-BGDĐT (đánh giá HS Tiểu học)", "27/2020/TT-BGDĐT"),
    (re.compile(r"22/2016/TT-BGDĐT", re.IGNORECASE), "Thông tư 22/2016/TT-BGDĐT",
     "Thông tư 27/2020/TT-BGDĐT (đánh giá HS Tiểu học)", "27/2020/TT-BGDĐT"),
]

RE_DEFUNCT_AGENCY = re.compile(
    r"(?:phòng\s+giáo\s+dục\s+và\s+đào\s+tạo|phòng\s+gd\s*&?\s*đt|ubnd\s+(?:huyện|quận|thị\s+xã)(?:\s+[A-ZÀ-Ỹ][a-zà-ỹ]+)?)",
    re.IGNORECASE
)
RE_OLD_CHEM_NAMES = re.compile(
    r"\b(?:axit\s+sunfuric|axit\s+clohidric|axit\s+clohiđric|axit\s+nitric|natri\s+hiđroxit|natri\s+hidroxit|"
    r"đồng\s+sunfat|canxi\s+cacbonat|rượu\s+etylic|sắt\s+(?:iii|ii)?\s*oxit|nhôm\s+oxit)\b",
    re.IGNORECASE
)
RE_FULL_STUDENT_NAME = re.compile(r"^[A-ZÀ-Ỹ][a-zà-ỹ]{1,8}(?:\s+[A-ZÀ-Ỹ][a-zà-ỹ]{1,10}){2,3}$")
RE_DOB_OR_PHONE = re.compile(r"(?:\b\d{1,2}/\d{1,2}/20\d{2}\b|\b0[35789]\d{8}\b)")

RE_OLD_EVAL_THCS_THPT = re.compile(
    r"(?:học lực\s+(?:giỏi|khá|trung bình|yếu|kém)|hạnh kiểm\s+(?:tốt|khá|trung bình|yếu)|"
    r"học sinh\s+(?:giỏi|khá|trung bình|yếu|kém)\s*,\s*(?:yếu|kém)|"
    r"(?:số|tỉ lệ|tỷ lệ)\s+học sinh\s+(?:yếu|kém)\b|"
    r"xếp loại\s+học lực|tỉ lệ\s+yếu\s*[\-\/,]\s*kém|tỷ lệ\s+yếu\s*[\-\/,]\s*kém)",
    re.IGNORECASE
)
RE_OLD_GDPT_2006 = re.compile(
    r"(?:chuẩn kiến thức\s*,?\s*kỹ năng|chuẩn kiến thức\s*,?\s*kĩ năng|chương trình hiện hành\s+2006)",
    re.IGNORECASE
)


def _parse_num(cell: str) -> Optional[float]:
    s = cell.strip().replace("%", "").strip()
    if not s:
        return None
    # Bỏ qua chuỗi dạng năm học hoặc lớp như 8A, 2025-2026
    if re.match(r"^\d{4}\s*[\-\/]\s*\d{4}$", s) or re.search(r"[A-Za-zÀ-ỹ]", s):
        return None
    s_clean = s.replace(",", ".")
    if re.match(r"^\-?\d+(?:\.\d+)?$", s_clean):
        return float(s_clean)
    return None


def _grim_possible(n_total: int, stated_pct: float) -> bool:
    """
    Kiểm định GRIM: Với sĩ số nguyên n_total (5 <= n_total <= 500), kiểm tra xem có tồn tại
    số nguyên học sinh k (0 <= k <= n_total) sao cho k / n_total * 100 khớp với stated_pct
    trong biên độ làm tròn hợp lý (±0.6% cho số nguyên hoặc ±0.15% cho số thập phân).
    """
    if n_total < 5 or n_total > 500:
        return True
    is_decimal = abs(stated_pct - round(stated_pct)) > 0.01
    tol = 0.25 if is_decimal else 0.65
    for k in range(0, n_total + 1):
        exact = (k * 100.0) / n_total
        if abs(exact - stated_pct) <= tol:
            return True
    return False


def _has_outdated_eval_columns(tbl: TableInfo) -> bool:
    """Kiểm tra tiêu đề bảng xếp loại học sinh xem có dùng nhãn cũ Giỏi – Trung bình – Yếu (kể cả khi bảng có cột Điểm)."""
    label_cells: list[str] = []
    for r in tbl.rows[:2]:
        label_cells.extend(c.lower().strip() for c in r if c)
    for r in tbl.rows[1:]:
        if r and r[0]:
            label_cells.append(r[0].lower().strip())
    has_gioi = any(re.search(r"\b(?:học lực\s+)?giỏi\b", c) and "điểm giỏi" not in c for c in label_cells)
    has_tb = any(re.search(r"\btrung bình\b", c) and "điểm trung bình" not in c and "tb cộng" not in c for c in label_cells)
    has_yeu = any(re.search(r"\b(?:yếu|yếu[\s\-/]*kém)\b", c) for c in label_cells)
    return has_gioi and has_tb and has_yeu


def _audit_single_table(tbl: TableInfo, level: str, rpt: DataAuditReport, ctx_n: Optional[int] = None):
    if len(tbl.rows) < 2:
        return
    t_num = tbl.index + 1
    flat_text = " ".join(" ".join(r) for r in tbl.rows).lower()

    # Nhận diện bảng có dùng thang Giỏi - TB - Yếu - Kém cũ ở các cấp học phổ thông / mầm non
    if level in ("thcs", "thpt", "tieu_hoc", "mam_non") and _has_outdated_eval_columns(tbl):
        rpt.outdated_eval_terms.append((
            -t_num,
            f"Bảng số {t_num} dùng thang cũ 'Giỏi – Trung bình – Yếu' thay vì chuẩn TT 22/2021 (Tốt – Khá – Đạt – Chưa đạt) hoặc TT 27/2020."
        ))

    is_pre_tbl = any(k in flat_text for k in ("trước khi áp dụng", "đầu năm", "khảo sát đầu vào", "trước thực nghiệm", "trước tác động"))
    is_post_tbl = any(k in flat_text for k in ("sau khi áp dụng", "cuối năm", "cuối học kỳ", "sau thực nghiệm", "sau tác động", "kết quả đạt được"))
    if is_pre_tbl:
        rpt.has_baseline_survey = True
    if is_post_tbl:
        rpt.has_post_experiment_data = True
    if any(k in flat_text for k in ("đối chứng", "lớp đc", "nhóm đc")):
        rpt.has_control_group = True
    if any(k in flat_text for k in ("hứng thú", "yêu thích", "tích cực", "tự giác", "chủ động", "hài lòng")):
        rpt.has_attitude_or_qualitative_metric = True

    header_row = [c.lower() for c in tbl.rows[0]]
    sub_header_row = [c.lower() for c in tbl.rows[1]] if len(tbl.rows) > 2 else []

    # Kiểm tra A08 (PII học sinh trong bảng) & E07 (Cơ quan cũ trong bảng)
    has_student_col = any(any(k in h for k in ("họ và tên", "họ tên", "tên học sinh", "tên trẻ")) for h in header_row) and not any("tác giả" in h for h in header_row)
    for r_chk in tbl.rows:
        row_joined = " | ".join(c for c in r_chk if c)
        m_def = RE_DEFUNCT_AGENCY.search(row_joined)
        if m_def and not any(skip in row_joined.lower() for skip in ("trước đây", "trước năm 2025")):
            rpt.defunct_agency_mentions.append((f"Bảng {t_num}", m_def.group(0)))
        if has_student_col:
            has_full_name = any(RE_FULL_STUDENT_NAME.match(c.strip()) for c in r_chk if c.strip())
            has_sensitive = bool(RE_DOB_OR_PHONE.search(row_joined) or any(k in row_joined.lower() for k in ("chưa đạt", "yếu", "kém", "cá biệt", "khuyết tật")))
            if has_full_name and has_sensitive:
                rpt.student_pii_leaks.append(("pii_list", f"Bảng {t_num}: lộ họ tên đầy đủ học sinh kèm ngày sinh/SĐT/xếp loại nhạy cảm ('{row_joined[:70]}')."))
                break

    # Kiểu bảng phổ biến 1: Mỗi hàng là 1 lớp/thời điểm, cột 1 (hoặc 2) là Sĩ số N, tiếp theo là các cặp (SL, %)
    pct_col_indices = []
    for c_i, col_name in enumerate(header_row):
        sub_name = sub_header_row[c_i] if c_i < len(sub_header_row) else ""
        combined = col_name + " " + sub_name
        if "%" in combined or "tỉ lệ" in combined or "tỷ lệ" in combined:
            pct_col_indices.append(c_i)

    si_so_col = None
    for c_i, col_name in enumerate(header_row):
        if any(k in col_name for k in ("sĩ số", "tổng số", "số hs", "số học sinh", "sl khảo sát")):
            si_so_col = c_i
            break

    # Chỉ coi hàng 1 là sub-header nếu chứa nhãn cột (SL, %) chứ KHÔNG phải hàng dữ liệu số (như '30,6%' hay STT '1')
    is_real_subhdr = (
        bool(sub_header_row)
        and not (sub_header_row[0].strip().isdigit())
        and not any(re.search(r"\d+[\.,]\d+\s*%", s) for s in sub_header_row)
        and any(re.search(r"(?:^|\b)(?:sl|số lượng|tỉ lệ|tỷ lệ|%)(?:\b|$)", s) for s in sub_header_row)
    )
    data_start_row = 2 if is_real_subhdr else 1

    round_ten_cells = 0
    total_pct_cells = 0

    for r_idx in range(data_start_row, len(tbl.rows)):
        row = tbl.rows[r_idx]
        if not row or not any(row):
            continue
        row_label = row[0].strip()

        # Lấy sĩ số hàng này nếu có
        row_n: Optional[int] = None
        if si_so_col is not None and si_so_col < len(row):
            val_n = _parse_num(row[si_so_col])
            if val_n and val_n >= 5 and float(val_n).is_integer():
                row_n = int(val_n)
                rpt.detected_sample_sizes.append((f"Bảng {t_num} ({row_label})", row_n))

        # Kiểm tra các cột % trong hàng
        if len(pct_col_indices) >= 2:
            row_pcts = []
            for pc in pct_col_indices:
                if pc < len(row):
                    pv = _parse_num(row[pc])
                    if pv is not None and 0.0 <= pv <= 100.0:
                        row_pcts.append((pc, pv))
                        total_pct_cells += 1
                        if pv in (10.0, 20.0, 30.0, 40.0, 50.0, 60.0, 70.0, 80.0, 90.0):
                            round_ten_cells += 1

                        # Kiểm tra cặp (SL ở cột pc-1, % ở cột pc) nếu có sĩ số row_n
                        if row_n and pc - 1 >= 0 and (pc - 1) != si_so_col:
                            cnt_val = _parse_num(row[pc - 1])
                            if cnt_val is not None and 0 <= cnt_val <= row_n and float(cnt_val).is_integer():
                                expected_pct = (cnt_val * 100.0) / row_n
                                if abs(expected_pct - pv) > 0.65:
                                    rpt.table_issues.append(TableAuditIssue(
                                        table_index=t_num,
                                        issue_code="F02",
                                        description=(
                                            f"Bảng {t_num} (dòng '{row_label}'): Số lượng {int(cnt_val)}/{row_n} "
                                            f"tính ra {expected_pct:.1f}% nhưng bảng ghi {pv}% (lệch {abs(expected_pct - pv):.1f}%)."
                                        ),
                                        sample_row=" | ".join(row[:6])
                                    ))
                        elif row_n and not _grim_possible(row_n, pv):
                            rpt.table_issues.append(TableAuditIssue(
                                table_index=t_num,
                                issue_code="F04",
                                description=(
                                    f"Bảng {t_num} (dòng '{row_label}'): Với sĩ số N={row_n}, không thể có số nguyên học sinh nào "
                                    f"tạo ra tỷ lệ {pv}% (kiểm định GRIM phát hiện số liệu ước lượng/ngụy tạo)."
                                ),
                                sample_row=" | ".join(row[:6])
                            ))

            # Nếu số cột % là 3, 4 hoặc 5 mức phân loại trên cùng 1 tập khách thể, tổng % phải = 100%
            if 3 <= len(row_pcts) <= 5:
                sum_pct = round(sum(v for _, v in row_pcts), 2)
                if 85.0 <= sum_pct <= 115.0 and abs(sum_pct - 100.0) > 0.35:
                    rpt.table_issues.append(TableAuditIssue(
                        table_index=t_num,
                        issue_code="F02",
                        description=(
                            f"Bảng {t_num} (dòng '{row_label}'): Tổng các cột tỷ lệ phần trăm cộng lại bằng {sum_pct}% "
                            f"(lệch chuẩn 100%)."
                        ),
                        sample_row=" | ".join(row[:8])
                    ))
                # Ghi nhận cặp Tốt cao nhất / Chưa đạt thấp nhất cho bảng Pre/Post (dòng đầu tiên của bảng)
                if r_idx == data_start_row:
                    if is_pre_tbl and not is_post_tbl:
                        rpt.pre_post_top_tier_pcts.append((t_num, "pre", row_pcts[0][1], row_pcts[-1][1]))
                    elif is_post_tbl and not is_pre_tbl:
                        rpt.pre_post_top_tier_pcts.append((t_num, "post", row_pcts[0][1], row_pcts[-1][1]))

    # Kiểu bảng phổ biến 2: Mỗi hàng là 1 mức xếp loại (Tốt / Khá / Đạt / Chưa đạt) hoặc 1 tiêu chí khảo sát, cột cuối là Tỷ lệ %
    if len(pct_col_indices) == 1:
        pc = pct_col_indices[0]
        col_pcts = []
        five_mult_cells = 0
        grim_fails_single: list[float] = []
        has_sl_col = any(re.search(r"\b(?:sl|số lượng|số hs)\b", h) for h in header_row)
        for r_idx in range(data_start_row, len(tbl.rows)):
            r = tbl.rows[r_idx]
            if not r or pc >= len(r):
                continue
            lbl = r[0].lower()
            if "tổng" in lbl or "cộng" in lbl:
                continue
            pv = _parse_num(r[pc])
            if pv is not None and 0.0 <= pv <= 100.0:
                col_pcts.append(pv)
                total_pct_cells += 1
                if pv in (10.0, 20.0, 30.0, 40.0, 50.0, 60.0, 70.0, 80.0, 90.0):
                    round_ten_cells += 1
                if pv > 0 and pv < 100 and abs(pv % 5.0) < 0.01:
                    five_mult_cells += 1
                if ctx_n and si_so_col is None and not has_sl_col and not _grim_possible(ctx_n, pv):
                    grim_fails_single.append(pv)
        if grim_fails_single:
            bad_s = ", ".join(f"{v:g}%" for v in grim_fails_single[:4])
            rpt.table_issues.append(TableAuditIssue(
                table_index=t_num,
                issue_code="F04",
                description=(
                    f"Bảng {t_num} (chỉ ghi tỷ lệ %, thiếu cột Số lượng): Với sĩ số N={ctx_n}, "
                    f"không tồn tại số nguyên học sinh nào chia ra {bad_s} (lỗi kiểm định GRIM — dấu hiệu ước lượng/tạo số)."
                ),
            ))
        elif len(col_pcts) >= 4 and not has_sl_col and (five_mult_cells / len(col_pcts)) >= 0.75 and sum(col_pcts) > 120.0:
            rpt.table_issues.append(TableAuditIssue(
                table_index=t_num,
                issue_code="F04",
                description=(
                    f"Bảng {t_num}: Có {five_mult_cells}/{len(col_pcts)} chỉ số đồng loạt tròn bội số 5%/10% "
                    f"và không kèm cột Số lượng (SL) học sinh để kiểm chứng."
                ),
            ))
        if 3 <= len(col_pcts) <= 6:
            sum_col = round(sum(col_pcts), 2)
            if 85.0 <= sum_col <= 115.0 and abs(sum_col - 100.0) > 0.35:
                rpt.table_issues.append(TableAuditIssue(
                    table_index=t_num,
                    issue_code="F02",
                    description=f"Bảng {t_num}: Tổng cột Tỷ lệ % của các mức phân loại bằng {sum_col}% (không khớp 100%).",
                ))

    if total_pct_cells >= 4 and round_ten_cells >= 4 and (round_ten_cells / total_pct_cells) >= 0.75:
        rpt.table_issues.append(TableAuditIssue(
            table_index=t_num,
            issue_code="F04",
            description=(
                f"Bảng {t_num}: Có {round_ten_cells}/{total_pct_cells} ô tỷ lệ % là số chẵn chục tròn trịa bất thường "
                f"(10%, 20%, 60%...) — dấu hiệu điển hình của số liệu ước chừng hoặc do AI tự sinh."
            ),
        ))


def _check_single_url(url: str, timeout: float = 4.0) -> LinkCheckResult:
    clean_url = url.rstrip(".,;:)")
    req = urllib.request.Request(
        clean_url,
        headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) SKKNAuditor/1.0"}
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            final_url = resp.geturl()
            code = resp.getcode() or 200
            if "accounts.google.com" in final_url or "ServiceLogin" in final_url:
                return LinkCheckResult(url=clean_url, status="ACCESS_DENIED", detail="Link Google Drive/Docs chưa mở quyền truy cập công khai (yêu cầu đăng nhập).")
            if code >= 400:
                return LinkCheckResult(url=clean_url, status="DEAD", detail=f"Mã phản hồi lỗi HTTP {code}.")
            return LinkCheckResult(url=clean_url, status="OK", detail=f"Hoạt động tốt (HTTP {code}).")
    except urllib.error.HTTPError as he:
        if he.code in (401, 403):
            return LinkCheckResult(url=clean_url, status="ACCESS_DENIED", detail=f"Bị chặn quyền truy cập (HTTP {he.code}).")
        if he.code == 404:
            return LinkCheckResult(url=clean_url, status="DEAD", detail="Link không tồn tại / đã bị xóa (HTTP 404).")
        return LinkCheckResult(url=clean_url, status="OK", detail=f"Phản hồi máy chủ HTTP {he.code}.")
    except Exception as exc:
        return LinkCheckResult(url=clean_url, status="UNCHECKED", detail=f"Không kết nối được hoặc đang Offline ({type(exc).__name__}).")


def run_data_and_policy_audit(
    data: SKKNData,
    check_links_online: bool = False,
    enable_visual_ocr: bool = True,
    author_name_hint: str = "",
    school_name_hint: str = "",
    verify_refs_online: bool = False,
) -> DataAuditReport:
    """Chạy kiểm toán số liệu, chính sách hiện hành, pháp y ảnh OCR và đối chiếu TLTK."""
    rpt = DataAuditReport()

    for p in data.paragraphs:
        txt = p.text.strip()
        if not txt:
            continue
        p_num = p.index + 1
        low = txt.lower()

        # E01: Thuật ngữ xếp loại cũ (cho Mầm non/Tiểu học/THCS/THPT)
        if data.detected_level in ("thcs", "thpt", "tieu_hoc", "mam_non"):
            m_old = RE_OLD_EVAL_THCS_THPT.search(txt)
            if m_old and len(rpt.outdated_eval_terms) < 10:
                rpt.outdated_eval_terms.append((p_num, m_old.group(0)))

        # E02: Thuật ngữ chương trình 2006 cũ
        m_2006 = RE_OLD_GDPT_2006.search(txt)
        if m_2006 and len(rpt.outdated_gdpt2006_terms) < 10:
            rpt.outdated_gdpt2006_terms.append((p_num, m_2006.group(0)))

        # E03: Văn bản pháp lý hết hiệu lực
        for reg, old_name, new_name, _ in EXPIRED_LEGAL_MAP:
            if reg.search(txt):
                rpt.expired_legal_docs.append((p_num, old_name, new_name))

        # E07: Cơ quan đã giải thể theo Chính quyền địa phương 2 cấp
        if p.section_role != "references":
            m_def = RE_DEFUNCT_AGENCY.search(txt)
            if m_def and not any(skip in low for skip in ("trước đây", "trước năm 2025", "trước sáp nhập", "trước khi bỏ cấp huyện")):
                rpt.defunct_agency_mentions.append((f"Đoạn {p_num}", m_def.group(0)))

        # E05: Danh pháp hóa học cũ chưa chuẩn hóa IUPAC theo CT GDPT 2018
        m_chem = RE_OLD_CHEM_NAMES.search(txt)
        if m_chem and len(rpt.chemical_or_notation_warnings) < 6:
            rpt.chemical_or_notation_warnings.append(f"Đoạn {p_num}: dùng danh pháp cũ '{m_chem.group(0)}' chưa chuẩn hóa IUPAC theo CT GDPT 2018")

        # E06: Thời lượng hoạt động vượt trần tiết học
        if p.section_role in ("solutions", "appendix"):
            mins = [int(m) for m in re.findall(r"\b(\d{1,2})\s*phút\b", low)]
            if len(mins) >= 3 and ("tiết" in low or "hoạt động 1" in low):
                tot_m = sum(mins)
                ceil_m = 35 if data.detected_level == "mam_non" else (40 if data.detected_level == "tieu_hoc" else 50)
                if tot_m > ceil_m:
                    rpt.activity_overtime_warnings.append(f"Đoạn {p_num}: tổng thời gian các hoạt động trong tiết minh họa là {tot_m} phút (vượt trần {ceil_m} phút)")

        # A08: Cảnh báo PII / ảnh trẻ em không làm mờ
        if any(k in low for k in ("ảnh chân dung", "ảnh chụp học sinh", "ảnh khuôn mặt trẻ", "ảnh mặt học sinh")) and not any(
            ok in low for ok in ("làm mờ", "che mặt", "đã xin phép", "đồng ý của phụ huynh")
        ):
            rpt.student_pii_leaks.append(("photo_notice", f"Đoạn {p_num}: có nhắc ảnh chụp cận mặt học sinh nhưng chưa ghi chú che mờ / xin phép phụ huynh theo Luật 91/2025/QH15."))

        # F09: Chỉ số thống kê thực nghiệm nâng cao (X_bar, SD, t-test, p-value, SMD)
        if any(k in low for k in ("điểm trung bình", "giá trị trung bình", "độ lệch chuẩn", "t-test", "p-value", "p < 0,05", "p < 0.05", "smd", "mức độ ảnh hưởng", "kiểm định t")):
            rpt.has_advanced_stats = True

        # G12: Ảo giác trích dẫn (sai đuôi văn bản pháp quy hoặc năm xuất bản tương lai > 2026)
        if re.search(r"(?:thông tư\s+(?:số\s+)?\d+/\d{4}/nđ-cp|nghị định\s+(?:số\s+)?\d+/\d{4}/tt-)", low):
            rpt.citation_hallucinations.append(f"Đoạn {p_num}: ghép sai loại văn bản với cơ quan ban hành (vd: Thông tư .../NĐ-CP).")
        if p.section_role == "references":
            m_fut = re.search(r"\((202[7-9]|203\d)\)", txt)
            if m_fut:
                rpt.citation_hallucinations.append(f"Đoạn {p_num} (TLTK): năm xuất bản tương lai bất thường ({m_fut.group(0)}).")

        # E04: Chủ đề số / AI & dẫn chiếu TT02/2025 hoặc QĐ 3439
        if any(k in low for k in ("năng lực số", "chuyển đổi số", "trí tuệ nhân tạo", "chatgpt", "gemini", "canva", "padlet", "quizizz", "kahoot", "phần mềm")):
            rpt.has_digital_ai_topic = True
        if any(k in low for k in ("02/2025/tt-bgdđt", "thông tư 02/2025", "3439/qđ-bgdđt", "2422/qđ-bgdđt")):
            rpt.cites_tt02_or_qd3439 = True

        # F05, F06, F08 trong văn bản
        if any(k in low for k in ("lớp đối chứng", "nhóm đối chứng")):
            rpt.has_control_group = True
        if p.section_role == "effectiveness" and any(k in low for k in ("mức độ hứng thú", "khảo sát hứng thú", "thái độ học tập", "năng lực tự học")):
            rpt.has_attitude_or_qualitative_metric = True
        if any(k in low for k in ("xác nhận của thủ trưởng", "xác nhận của hiệu trưởng", "xác nhận của đơn vị", "hội đồng sáng kiến", "ý kiến nhận xét của tổ chuyên môn")):
            rpt.has_unit_confirmation = True

        # Bắt sĩ số nêu trong câu văn giới thiệu đối tượng khảo sát
        for m_ss in re.finditer(r"(?:khảo sát(?:\s+trên)?|thực nghiệm(?:\s+trên)?|tổng số|sĩ số|với|\()\s*(\d{2,3})\s*(?:học sinh|em|trẻ)\b", low):
            n_val = int(m_ss.group(1))
            if 10 <= n_val <= 600:
                rpt.detected_sample_sizes.append((f"Đoạn {p_num}", n_val))

    # Xác định sĩ số mặc định nếu bài khảo sát duy nhất 1 tập khách thể (dùng kiểm định GRIM cho bảng % không có cột SL)
    uniq_text_ns = {n for _, n in rpt.detected_sample_sizes}
    global_single_n = next(iter(uniq_text_ns)) if len(uniq_text_ns) == 1 else None

    # Kiểm toán từng bảng biểu
    for tbl in data.tables:
        ctx_n = None
        if 0 <= tbl.preceding_para_index < len(data.paragraphs):
            win_txt = " ".join(
                p.text.lower() for p in data.paragraphs[max(0, tbl.preceding_para_index - 2): tbl.preceding_para_index + 1]
            )
            m_cn = re.search(r"\b(\d{2,3})\s*(?:học sinh|em|trẻ)\b", win_txt)
            if m_cn:
                v_cn = int(m_cn.group(1))
                if 10 <= v_cn <= 600:
                    ctx_n = v_cn
        _audit_single_table(tbl, data.detected_level, rpt, ctx_n=ctx_n or global_single_n)

    # F04: Đối chiếu Delta % Trước - Sau giữa bảng Pre và bảng Post
    pre_entries = [e for e in rpt.pre_post_top_tier_pcts if e[1] == "pre"]
    post_entries = [e for e in rpt.pre_post_top_tier_pcts if e[1] == "post"]
    if pre_entries and post_entries:
        t_pre, _, pre_top, pre_low = pre_entries[0]
        t_post, _, post_top, post_low = post_entries[-1]
        if post_top < pre_top - 0.5:
            rpt.table_issues.append(TableAuditIssue(
                table_index=t_post,
                issue_code="F04",
                description=(
                    f"Mâu thuẫn ngược chiều (Bảng {t_pre} vs Bảng {t_post}): Tỷ lệ mức Tốt sau áp dụng ({post_top}%) "
                    f"lại thấp hơn trước áp dụng ({pre_top}%)."
                ),
            ))
        elif (post_top - pre_top) >= 55.0 and post_low == 0.0 and pre_low >= 20.0:
            rpt.table_issues.append(TableAuditIssue(
                table_index=t_post,
                issue_code="F04",
                description=(
                    f"Biến thiên số liệu nhảy vọt phi thực tế (Bảng {t_pre} -> Bảng {t_post}): mức Tốt tăng vọt "
                    f"+{post_top - pre_top:.1f}% trong khi mức Chưa đạt giảm thẳng từ {pre_low}% về 0%."
                ),
            ))

    # F03: Kiểm tra mâu thuẫn Sĩ số giữa các bảng cùng tên lớp
    by_class: dict[str, set[int]] = {}
    for src, n_val in rpt.detected_sample_sizes:
        m_cls = re.search(r"(\d{1,2}[a-z]\d?)", src.lower())
        if m_cls:
            cls_key = m_cls.group(1).upper()
            by_class.setdefault(cls_key, set()).add(n_val)
    for cls_key, vals in by_class.items():
        if len(vals) > 1:
            rpt.sample_size_mismatch = True
            rpt.table_issues.append(TableAuditIssue(
                table_index=1,
                issue_code="F03",
                description=f"Mâu thuẫn sĩ số lớp {cls_key} giữa các bảng khảo sát: lúc ghi {sorted(vals)[0]} HS, lúc ghi {sorted(vals)[1]} HS."
            ))

    # F09: Kiểm toán toán học các chỉ số thống kê công bố (X̄, S, p-value, SMD)
    full_text_all = "\n".join(p.text for p in data.paragraphs if p.text)
    st_audit = audit_statistical_claims(full_text_all, data.tables)
    rpt.stats_audit_issues.extend(st_audit.issues)
    rpt.stats_verified_summaries.extend(st_audit.verified_summaries)

    # G12: Đối chiếu chéo Trích dẫn trong bài <-> Danh mục Tài liệu Tham khảo
    _audit_citations_vs_references(data, rpt)

    # G12 (Mở rộng Online): Kiểm tra DOI & công trình học thuật qua Crossref / OpenAlex (nếu bật)
    if verify_refs_online:
        ref_res = verify_references_online(data)
        rpt.online_ref_results = ref_res
        for rr in ref_res:
            if rr.status == "SUSPECT_FAKE":
                rpt.citation_hallucinations.append(f"TLTK '{rr.entry[:60]}...': {rr.detail}")

    # A01 / A08 / E07 (Thị giác & OCR ảnh nhúng / trang scan)
    visual_path = data.converted_docx_path or data.file_path
    if enable_visual_ocr and (data.image_count > 0 or data.is_scanned_pdf or data.file_ext == ".pdf"):
        vis = audit_visual_evidence(
            file_path=visual_path,
            file_ext=data.file_ext,
            author_hint=author_name_hint,
            school_hint=school_name_hint,
            enable_ocr=enable_visual_ocr,
        )
        rpt.visual_images_scanned = vis.ocr_images_scanned
        rpt.visual_blind_leaks = vis.blind_image_leaks
        rpt.visual_pii_leaks = vis.pii_image_leaks
        for df_img in vis.defunct_image_agencies:
            rpt.defunct_agency_mentions.append(("Ảnh minh chứng", df_img))

    # F07: Kiểm tra đường link minh chứng
    for u in data.all_urls[:15]:
        if check_links_online:
            rpt.link_results.append(_check_single_url(u))
        else:
            rpt.link_results.append(LinkCheckResult(url=u, status="UNCHECKED", detail="Chế độ Offline (thêm --check-links để kiểm tra trực tuyến)."))

    return rpt


NON_AUTHOR_PAREN = {
    "hà nội", "tp.hcm", "tp hcm", "việt nam", "chủ biên", "tái bản",
    "ban hành", "hiệu lực", "sửa đổi", "bổ sung", "chỉnh lý", "bộ mới",
    "tháng", "năm học", "học kỳ", "sau áp dụng", "trước áp dụng",
}


def _audit_citations_vs_references(data: SKKNData, rpt: DataAuditReport):
    """Đối chiếu chéo trích dẫn số [n] và trích dẫn (Tác giả, 20xx) trong thân bài với mục TLTK (G12)."""
    ref_paras = [p.text.strip() for p in data.paragraphs if p.section_role == "references" and p.text.strip()]
    # Loại bỏ dòng tiêu đề "TÀI LIỆU THAM KHẢO"
    ref_entries = [
        t for t in ref_paras
        if not re.match(r"^(?:[ivx0-9\.]+\s*)?(?:danh mục\s+)?tài liệu tham khảo\s*$", t, re.IGNORECASE)
    ]
    if not ref_entries:
        return

    ref_text_low = "\n".join(ref_entries).lower()
    max_ref_num = len(ref_entries)
    for re_entry in ref_entries:
        m_num = re.match(r"^[\[\(]?(\d{1,2})[\]\.\)]\s+", re_entry)
        if m_num:
            max_ref_num = max(max_ref_num, int(m_num.group(1)))

    body_paras = [p for p in data.paragraphs if p.section_role in ("intro", "theory", "reality", "solutions", "effectiveness", "conclusion")]

    # 1. Trích dẫn số [1], [5] vượt số mục TLTK (bỏ qua nếu nằm đầu dòng dạng đề mục)
    for p in body_paras:
        p_num = p.index + 1
        for m_c in re.finditer(r"(?<!\d)\[(\d{1,2}(?:\s*,\s*\d{1,2})*)\](?!\d)", p.text):
            if m_c.start() == 0:
                continue
            nums = [int(x.strip()) for x in m_c.group(1).split(",") if x.strip().isdigit()]
            over = [n for n in nums if n > max_ref_num]
            if over and len(rpt.citation_hallucinations) < 5:
                rpt.citation_hallucinations.append(
                    f"Đoạn {p_num}: trích dẫn số [{over[0]}] trong bài không có trong Danh mục TLTK (chỉ có {max_ref_num} mục)."
                )

    # 2. Trích dẫn (Tác giả, 20xx) không xuất hiện trong TLTK
    missing_author_cites = []
    for p in body_paras:
        p_num = p.index + 1
        for m_ay in re.finditer(r"\(([A-ZÀ-Ỹ][A-Za-zÀ-ỹ\.\-\s&]{2,35}?)(?:\s+et\s+al\.|\s+và\s+cs\.?)?,\s*((?:19|20)\d{2})\)", p.text):
            author_part = m_ay.group(1).strip()
            year_part = m_ay.group(2)
            a_low = author_part.lower()
            if any(bad in a_low for bad in NON_AUTHOR_PAREN) or re.search(r"^(?:tháng|ngày|quý|năm|lớp|tập|trường|nguồn|xem)\b", a_low):
                continue
            if ("gd&đt" in a_low or "gdđt" in a_low) and ("giáo dục và đào tạo" in ref_text_low or year_part in ref_text_low):
                continue
            tokens = [t.strip(".,") for t in a_low.split() if len(t.strip(".,")) >= 2]
            if not tokens:
                continue
            surname_or_last = tokens[-1]
            if surname_or_last not in ref_text_low and a_low not in ref_text_low:
                missing_author_cites.append(f"Đoạn {p_num}: '({author_part}, {year_part})'")

    if missing_author_cites:
        rpt.citation_hallucinations.append(
            f"Trích dẫn ({'; '.join(missing_author_cites[:2])}) trong bài nhưng không thấy đối ứng trong Danh mục TLTK."
        )

    # 3. Phát hiện mục TLTK nghi ảo giác / dẫn danh nhân cổ đại / thiếu năm xuất bản hợp lệ
    for re_e in ref_entries:
        re_low = re_e.lower()
        if re.search(r"\b(?:pythagoras|euclid|archimedes|aristotle|plato)\b", re_low) and not re.search(r"\b(?:19|20)\d{2}\b", re_e):
            rpt.citation_hallucinations.append(
                f"TLTK dẫn nguồn nhân vật cổ đại không có ấn phẩm thực tế ('{re_e[:75]}...') — dấu hiệu AI bịa TLTK."
            )

    # 4. Kiểm tra TLTK có được dẫn chiếu ngược lại ở bài (nếu có >= 5 tài liệu)
    if len(ref_entries) >= 5:
        body_all_low = "\n".join(p.text.lower() for p in body_paras)
        matched_any = False
        # Khớp mã văn bản (22/2021, 02/2025, 5512, 13/2012) hoặc tên tác giả/năm trong TLTK
        for m_doc in re.finditer(r"\b(\d{1,3}/20\d{2}|5512|2345|3439|2557)\b", ref_text_low):
            if m_doc.group(1) in body_all_low:
                matched_any = True
                break
        if not matched_any:
            for re_e in ref_entries:
                m_yr = re.search(r"\b((?:19|20)\d{2})\b", re_e)
                if m_yr and m_yr.group(1) in body_all_low:
                    matched_any = True
                    break
        if not matched_any:
            rpt.unreferenced_tltk_note = (
                f"Danh mục TLTK có {len(ref_entries)} tài liệu nhưng phần nội dung không thấy dẫn chiếu chéo "
                f"(năm xuất bản hoặc số hiệu văn bản) tới danh mục này."
            )
