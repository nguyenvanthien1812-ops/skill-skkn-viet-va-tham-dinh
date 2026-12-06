# -*- coding: utf-8 -*-
"""
stats_calculator.py
───────────────────
Công cụ tính toán và kiểm toán thống kê suy luận cho SKKN cấp Tỉnh/Sở & NCKHSPƯD (Tiêu chí F09):
  - Tính Điểm trung bình cộng (X̄), Độ lệch chuẩn (S), Kiểm định t-test (Welch's t, df, p-value 2 phía),
    và Mức độ ảnh hưởng Cohen's d (SMD) từ bảng phân bố điểm hoặc dữ liệu tóm tắt / thô.
  - Kiểm toán ngược các chỉ số X̄, S, p, SMD mà tác giả công bố trong SKKN nhằm phát hiện lỗi tính toán
    hoặc ngụy tạo giá trị p < 0,05.
"""
from __future__ import annotations

import math
import os
import re
import sys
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
    from scipy import stats as scipy_stats
    HAS_SCIPY = True
except ImportError:
    HAS_SCIPY = False


def _betacf(a: float, b: float, x: float) -> float:
    """Lentz continued fraction cho hàm Beta không đầy đủ chuẩn hóa I_x(a, b)."""
    maxit = 200
    eps = 3.0e-12
    fpmin = 1.0e-30
    qab = a + b
    qap = a + 1.0
    qam = a - 1.0
    c = 1.0
    d = 1.0 - qab * x / qap
    if abs(d) < fpmin:
        d = fpmin
    d = 1.0 / d
    h = d
    for m in range(1, maxit + 1):
        m2 = 2 * m
        aa = m * (b - m) * x / ((qam + m2) * (a + m2))
        d = 1.0 + aa * d
        if abs(d) < fpmin:
            d = fpmin
        c = 1.0 + aa / c
        if abs(c) < fpmin:
            c = fpmin
        d = 1.0 / d
        h *= d * c
        aa = -(a + m) * (qab + m) * x / ((a + m2) * (qap + m2))
        d = 1.0 + aa * d
        if abs(d) < fpmin:
            d = fpmin
        c = 1.0 + aa / c
        if abs(c) < fpmin:
            c = fpmin
        d = 1.0 / d
        del_v = d * c
        h *= del_v
        if abs(del_v - 1.0) < eps:
            break
    return h


def _betainc_reg(a: float, b: float, x: float) -> float:
    if x <= 0.0:
        return 0.0
    if x >= 1.0:
        return 1.0
    bt = math.exp(
        math.lgamma(a + b) - math.lgamma(a) - math.lgamma(b)
        + a * math.log(x) + b * math.log(1.0 - x)
    )
    if x < (a + 1.0) / (a + b + 2.0):
        return bt * _betacf(a, b, x) / a
    return 1.0 - bt * _betacf(b, a, 1.0 - x) / b


def two_tailed_t_pvalue(t_stat: float, df: float) -> float:
    """Tính p-value 2 phía của phân phối Student-t (ưu tiên SciPy, dự phòng toán học thuần)."""
    if df <= 0:
        return 1.0
    if HAS_SCIPY:
        return float(scipy_stats.t.sf(abs(t_stat), df) * 2.0)
    x = df / (df + t_stat * t_stat)
    p = _betainc_reg(df / 2.0, 0.5, x)
    return max(0.0, min(1.0, p))


def stats_from_raw_scores(scores: list[float]) -> dict:
    """Tính N, X̄ và độ lệch chuẩn mẫu S (chia N-1) từ danh sách điểm thô."""
    n = len(scores)
    if n == 0:
        return {"n": 0, "mean": 0.0, "sd": 0.0}
    mean_v = sum(scores) / n
    if n == 1:
        return {"n": 1, "mean": round(mean_v, 3), "sd": 0.0}
    var_v = sum((x - mean_v) ** 2 for x in scores) / (n - 1)
    return {"n": n, "mean": round(mean_v, 3), "sd": round(math.sqrt(var_v), 3)}


def stats_from_grouped_counts(midpoints: list[float], counts: list[int]) -> dict:
    """Tính N, X̄ và S từ bảng tần số nhóm điểm."""
    n = sum(counts)
    if n == 0 or len(midpoints) != len(counts):
        return {"n": 0, "mean": 0.0, "sd": 0.0}
    mean_v = sum(m * c for m, c in zip(midpoints, counts)) / n
    if n == 1:
        return {"n": 1, "mean": round(mean_v, 3), "sd": 0.0}
    var_v = sum(c * ((m - mean_v) ** 2) for m, c in zip(midpoints, counts)) / (n - 1)
    return {"n": n, "mean": round(mean_v, 3), "sd": round(math.sqrt(var_v), 3)}


def welch_t_and_smd_from_summary(
    n_exp: int, mean_exp: float, sd_exp: float,
    n_ctrl: int, mean_ctrl: float, sd_ctrl: float,
) -> dict:
    """
    Tính Welch's t-test (2 mẫu độc lập), độ tự do df, p-value 2 phía và Cohen's d (SMD)
    theo chuẩn NCKHSPƯD / SKKN cấp Tỉnh.
    """
    if n_exp < 2 or n_ctrl < 2 or sd_exp < 0 or sd_ctrl < 0:
        return {
            "valid": False,
            "error": "Sĩ số phải >= 2 và độ lệch chuẩn >= 0.",
        }

    v1 = (sd_exp ** 2) / n_exp
    v2 = (sd_ctrl ** 2) / n_ctrl
    se_diff = math.sqrt(v1 + v2)
    if se_diff == 0.0:
        t_val = 0.0 if abs(mean_exp - mean_ctrl) < 1e-12 else 999.0
        df_val = float(n_exp + n_ctrl - 2)
    else:
        t_val = (mean_exp - mean_ctrl) / se_diff
        denom = (v1 ** 2) / (n_exp - 1) + (v2 ** 2) / (n_ctrl - 1)
        df_val = ((v1 + v2) ** 2) / denom if denom > 0 else float(n_exp + n_ctrl - 2)

    p_val = 0.0 if t_val == 999.0 else two_tailed_t_pvalue(t_val, df_val)

    # Pooled SD và Cohen's d / SMD
    pooled_var = (((n_exp - 1) * (sd_exp ** 2)) + ((n_ctrl - 1) * (sd_ctrl ** 2))) / max(1, (n_exp + n_ctrl - 2))
    pooled_sd = math.sqrt(max(0.0, pooled_var))
    if pooled_sd > 0:
        smd = (mean_exp - mean_ctrl) / pooled_sd
    else:
        smd = 0.0

    # Phân loại mức độ ảnh hưởng theo bảng Cohen (1988)
    abs_smd = abs(smd)
    if abs_smd >= 1.0:
        smd_level = "Rất lớn (≥ 1.0)"
    elif abs_smd >= 0.8:
        smd_level = "Lớn (0.80 – 0.99)"
    elif abs_smd >= 0.5:
        smd_level = "Trung bình (0.50 – 0.79)"
    elif abs_smd >= 0.2:
        smd_level = "Nhỏ (0.20 – 0.49)"
    else:
        smd_level = "Không đáng kể (< 0.20)"

    if p_val < 0.001:
        p_str = "p < 0,001"
    elif p_val < 0.01:
        p_str = f"p = {p_val:.4f} (< 0,01)"
    elif p_val < 0.05:
        p_str = f"p = {p_val:.4f} (< 0,05 — Có ý nghĩa thống kê)"
    else:
        p_str = f"p = {p_val:.4f} (≥ 0,05 — Chưa đủ ý nghĩa thống kê)"

    return {
        "valid": True,
        "n_exp": n_exp,
        "mean_exp": round(mean_exp, 3),
        "sd_exp": round(sd_exp, 3),
        "n_ctrl": n_ctrl,
        "mean_ctrl": round(mean_ctrl, 3),
        "sd_ctrl": round(sd_ctrl, 3),
        "mean_diff": round(mean_exp - mean_ctrl, 3),
        "t_stat": round(t_val, 3),
        "df": round(df_val, 2),
        "p_value": round(p_val, 6),
        "p_label": p_str,
        "significant_05": bool(p_val < 0.05),
        "smd": round(smd, 3),
        "smd_level": smd_level,
    }


def _parse_float_vn(s: str) -> Optional[float]:
    if not s:
        return None
    s_clean = s.strip().replace(",", ".")
    try:
        return float(s_clean)
    except ValueError:
        return None


def _parse_score_interval_midpoint(label: str) -> Optional[float]:
    """Nhận diện tiêu đề cột/hàng dạng điểm số ('Điểm 8', '9 - 10', '[6,5; 8)', '< 5') để tính X̄ ước lượng."""
    low = label.lower().strip()
    m_single = re.match(r"^(?:điểm\s*)?(10|[0-9](?:[\.,]5)?)$", low)
    if m_single:
        return float(m_single.group(1).replace(",", "."))
    m_range = re.match(
        r"^(?:điểm\s*)?[\[\(]?\s*(\d+(?:[\.,]\d+)?)\s*[\-–;]\s*(\d+(?:[\.,]\d+)?)\s*[\]\)]?$",
        low
    )
    if m_range:
        a = float(m_range.group(1).replace(",", "."))
        b = float(m_range.group(2).replace(",", "."))
        if 0 <= a <= b <= 10:
            return (a + b) / 2.0
    if re.match(r"^(?:dưới|<)\s*5(?:[\.,]0)?$", low):
        return 3.5
    return None


@dataclass
class StatsAuditResult:
    issues: list[str] = field(default_factory=list)
    verified_summaries: list[str] = field(default_factory=list)


def audit_statistical_claims(full_text: str, tables: list) -> StatsAuditResult:
    """
    Kiểm toán tính hợp lệ toán học của các chỉ số thống kê công bố (X̄, S, p-value, SMD)
    và kiểm tra ngược bằng bảng phân bố điểm (nếu có).
    """
    res = StatsAuditResult()
    low = (full_text or "").replace("\xa0", " ").replace("\xad", "-").lower()
    claims_sig_05 = bool(re.search(r"\bp\s*<\s*0[\.,]0[51]\b", low))

    # 1. Kiểm tra tính hợp lệ toán học của các giá trị công bố rời rạc
    uses_high_scale = any(k in low for k in ("thang điểm 20", "thang điểm 30", "thang điểm 100", "trên 100 điểm"))
    if not uses_high_scale:
        for m_x in re.finditer(r"(?:điểm\s+trung\s+bình(?:\s+cộng)?|giá\s+trị\s+trung\s+bình|\bx̄)\s*(?:đạt|=|:)?\s*(\-?\d+(?:[\.,]\d+)?)\b", low):
            xv = _parse_float_vn(m_x.group(1))
            if xv is not None and (xv < 0.0 or xv > 10.0):
                res.issues.append(f"Chỉ số Điểm trung bình công bố = {xv} bất hợp lý trên thang điểm 10.")

    for m_sd in re.finditer(r"(?:độ\s+lệch\s+chuẩn(?:\s+s)?|\bsd\b)\s*(?:=|là|:)?\s*(\-?\d+(?:[\.,]\d+)?)\b", low):
        sv = _parse_float_vn(m_sd.group(1))
        if sv is not None and (sv < 0.0 or (not uses_high_scale and sv > 4.5)):
            res.issues.append(f"Độ lệch chuẩn S = {sv} bất hợp lý về mặt toán học (S < 0 hoặc quá lớn trên thang 10).")

    for m_p in re.finditer(r"\bp[\-\s]*(?:value)?\s*(=|<)\s*(\-?\d+(?:[\.,]\d+)?)", low):
        op, p_raw = m_p.group(1), _parse_float_vn(m_p.group(2))
        if p_raw is not None and (p_raw < 0.0 or p_raw > 1.0):
            res.issues.append(f"Giá trị xác suất p {op} {p_raw} sai quy chuẩn (xác suất p chỉ nằm trong khoảng [0; 1]).")

    # 2. Nếu có bảng phân bố điểm số rõ ràng cho Thực nghiệm (TN) & Đối chứng (ĐC), tự tính toán đối chiếu
    for tbl in tables:
        if len(tbl.rows) < 3:
            continue
        hdr = tbl.rows[0]
        score_cols: list[tuple[int, float]] = []
        for ci, hcell in enumerate(hdr):
            mp = _parse_score_interval_midpoint(hcell)
            if mp is not None:
                score_cols.append((ci, mp))

        if len(score_cols) >= 3:
            exp_row_stats = None
            ctrl_row_stats = None
            for row in tbl.rows[1:]:
                r_lbl = (row[0] if row else "").lower()
                counts: list[int] = []
                mids: list[float] = []
                for ci, mp in score_cols:
                    if ci < len(row):
                        v = _parse_float_vn(row[ci].replace("%", ""))
                        if v is not None and v >= 0 and float(v).is_integer():
                            counts.append(int(v))
                            mids.append(mp)
                if len(counts) == len(score_cols) and sum(counts) >= 5:
                    st = stats_from_grouped_counts(mids, counts)
                    if any(k in r_lbl for k in ("thực nghiệm", "lớp tn", "nhóm tn")):
                        exp_row_stats = st
                    elif any(k in r_lbl for k in ("đối chứng", "lớp đc", "nhóm đc")):
                        ctrl_row_stats = st

            if exp_row_stats and ctrl_row_stats:
                comp = welch_t_and_smd_from_summary(
                    exp_row_stats["n"], exp_row_stats["mean"], exp_row_stats["sd"],
                    ctrl_row_stats["n"], ctrl_row_stats["mean"], ctrl_row_stats["sd"],
                )
                if comp.get("valid"):
                    res.verified_summaries.append(
                        f"Bảng {tbl.index + 1}: TN (N={comp['n_exp']}, X̄≈{comp['mean_exp']}, S≈{comp['sd_exp']}) "
                        f"vs ĐC (N={comp['n_ctrl']}, X̄≈{comp['mean_ctrl']}, S≈{comp['sd_ctrl']}) → "
                        f"t={comp['t_stat']}, {comp['p_label']}, SMD={comp['smd']} [{comp['smd_level']}]."
                    )
                    if claims_sig_05 and comp["p_value"] > 0.08:
                        res.issues.append(
                            f"Mâu thuẫn kiểm định t-test tại Bảng {tbl.index + 1}: bài viết khẳng định p < 0,05 "
                            f"nhưng tính lại từ bảng phân bố điểm thu được p = {comp['p_value']:.4f} (> 0,05)."
                        )

        # Kiểm tra bảng tổng hợp thông số nếu bảng ghi sẵn cột X̄ / S / N cho 2 dòng TN & ĐC
        mean_col = next(
            (i for i, c in enumerate(hdr) if any(k in c.lower() for k in ("điểm tb", "trung bình", "x̄"))),
            None,
        )
        sd_col = next(
            (
                i for i, c in enumerate(hdr)
                if i != mean_col and (
                    any(k in c.lower() for k in ("độ lệch chuẩn", "lệch chuẩn"))
                    or re.search(r"(?:^|[\s\(])(?:s|sd)(?:[\s\)]|$)", c.lower())
                )
            ),
            None,
        )
        n_col = next(
            (
                i for i, c in enumerate(hdr)
                if i not in (0, mean_col, sd_col) and (
                    any(k in c.lower() for k in ("sĩ số", "số hs", "số học sinh", "khách thể"))
                    or re.search(r"\bn\b", c.lower())
                )
            ),
            None,
        )
        if mean_col is not None and sd_col is not None and n_col is not None:
            exp_s, ctrl_s = None, None
            for row in tbl.rows[1:]:
                if max(mean_col, sd_col, n_col) >= len(row):
                    continue
                rl = row[0].lower()
                nv = _parse_float_vn(row[n_col])
                mv = _parse_float_vn(row[mean_col])
                sv = _parse_float_vn(row[sd_col])
                if nv and mv is not None and sv is not None and nv >= 5:
                    tup = (int(nv), mv, sv)
                    if any(k in rl for k in ("thực nghiệm", "lớp tn", "nhóm tn", "(tn)")):
                        exp_s = tup
                    elif any(k in rl for k in ("đối chứng", "lớp đc", "nhóm đc", "(đc)")):
                        ctrl_s = tup
            if exp_s and ctrl_s:
                comp = welch_t_and_smd_from_summary(*exp_s, *ctrl_s)
                if comp.get("valid"):
                    res.verified_summaries.append(
                        f"Bảng {tbl.index + 1} (Kiểm toán t-test): t={comp['t_stat']} (df={comp['df']}), {comp['p_label']}, SMD={comp['smd']} [{comp['smd_level']}]."
                    )
                    if claims_sig_05 and comp["p_value"] > 0.06:
                        res.issues.append(
                            f"Mâu thuẫn kiểm định t-test tại Bảng {tbl.index + 1}: từ N, X̄, S trong bảng tính lại được "
                            f"p = {comp['p_value']:.4f} (không đạt p < 0,05 như bài viết nêu)."
                        )

    return res


def format_stats_report_text(
    exp_raw: Optional[list[float]] = None,
    ctrl_raw: Optional[list[float]] = None,
    summary_args: Optional[tuple[int, float, float, int, float, float]] = None,
) -> str:
    """Xuất đoạn báo cáo thống kê chuẩn NCKHSPƯD để giáo viên dán thẳng vào SKKN cấp Tỉnh/Sở."""
    if exp_raw is not None and ctrl_raw is not None:
        s1 = stats_from_raw_scores(exp_raw)
        s2 = stats_from_raw_scores(ctrl_raw)
        comp = welch_t_and_smd_from_summary(s1["n"], s1["mean"], s1["sd"], s2["n"], s2["mean"], s2["sd"])
    elif summary_args is not None:
        comp = welch_t_and_smd_from_summary(*summary_args)
    else:
        return "[LỖI] Cần truyền điểm thô 2 lớp hoặc (N1, X1, S1, N2, X2, S2)."

    if not comp.get("valid"):
        return f"[LỖI] {comp.get('error', 'Dữ liệu không hợp lệ.')}"

    sig_txt = (
        "Sự chênh lệch điểm trung bình giữa hai nhóm CÓ Ý NGHĨA THỐNG KÊ (p < 0,05), chứng tỏ kết quả không phải do ngẫu nhiên."
        if comp["significant_05"]
        else "Chênh lệch điểm trung bình CHƯA ĐẠT ý nghĩa thống kê ở ngưỡng α = 0,05 (p ≥ 0,05)."
    )
    lines = [
        "════════════════════════════════════════════════════════════════════",
        "  KẾT QUẢ TÍNH TOÁN THỐNG KÊ THỰC NGHIỆM (CHUẨN CẤP TỈNH / NCKHSPƯD)",
        "════════════════════════════════════════════════════════════════════",
        f"  • Nhóm Thực nghiệm (TN): N = {comp['n_exp']}, Điểm TB (X̄) = {comp['mean_exp']}, Độ lệch chuẩn (S) = {comp['sd_exp']}",
        f"  • Nhóm Đối chứng   (ĐC): N = {comp['n_ctrl']}, Điểm TB (X̄) = {comp['mean_ctrl']}, Độ lệch chuẩn (S) = {comp['sd_ctrl']}",
        f"  • Chênh lệch TB (TN - ĐC): {comp['mean_diff']:+.3f}",
        f"  • Kiểm định t-test (Welch): t = {comp['t_stat']}, df = {comp['df']}, {comp['p_label']}",
        f"  • Mức độ ảnh hưởng (SMD) : {comp['smd']} — Mức: {comp['smd_level']}",
        "",
        "  [Đoạn văn mẫu gợi ý đưa vào Mục 'Hiệu quả của sáng kiến']:",
        (
            f"  \"Qua xử lý số liệu kiểm tra sau thực nghiệm, nhóm Thực nghiệm (N = {comp['n_exp']}) đạt giá trị trung bình "
            f"X̄ = {comp['mean_exp']:.2f} (độ lệch chuẩn S = {comp['sd_exp']:.2f}), cao hơn nhóm Đối chứng (N = {comp['n_ctrl']}, "
            f"X̄ = {comp['mean_ctrl']:.2f}, S = {comp['sd_ctrl']:.2f}) là {comp['mean_diff']:+.2f} điểm. Kiểm định t-test độc lập "
            f"cho t = {comp['t_stat']:.2f} ({comp['p_label']}). Giá trị mức độ ảnh hưởng SMD = {comp['smd']:.2f} ({comp['smd_level']}). "
            f"{sig_txt}\""
        ),
        "════════════════════════════════════════════════════════════════════",
    ]
    return "\n".join(lines)
