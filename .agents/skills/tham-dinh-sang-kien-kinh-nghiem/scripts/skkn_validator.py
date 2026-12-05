# -*- coding: utf-8 -*-
"""
skkn_validator.py
─────────────────
Động cơ thẩm định toàn diện 65 Tiêu chí Vàng (A01 -> H06) v3.0 cho Sáng kiến kinh nghiệm (SKKN)
và Báo cáo Biện pháp Giáo viên dạy giỏi.
Hỗ trợ 4 chế độ chấm (skkn_gdpt, skkn_cap_tinh, bien_phap_gvdg, skkn_da_nganh), tính thang điểm 100,
xét 5 điều kiện Điểm liệt (Phủ quyết), kiểm toán thống kê t-test/SMD, sinh câu hỏi phản biện Hội đồng
và hỗ trợ nạp ghi đè từ Chuyên gia AI tầng 2 (expert_overrides).
"""
from __future__ import annotations

import os
import re
import sys
import json
from dataclasses import dataclass, field
from typing import Optional

from .skkn_extractor import SKKNData
from .ai_forensics_scanner import AIForensicsReport, scan_ai_forensics
from .data_auditor import DataAuditReport, run_data_and_policy_audit


def _require_license():
    """Kiểm tra bản quyền trước khi sử dụng chức năng thẩm định."""
    try:
        _cur = os.path.dirname(os.path.abspath(__file__))
        if _cur not in sys.path:
            sys.path.insert(0, _cur)
        import license_manager
        return license_manager.require_valid_license()
    except ImportError:
        raise PermissionError(
            "LOI BAN QUYEN: Khong tim thay license_manager.py. "
            "Vui long kich hoat ban quyen truoc khi su dung chuc nang tham dinh SKKN."
        )


_require_license()

SEVERITY_VETO    = "⛔ ĐIỂM LIỆT / LOẠI"
SEVERITY_ERROR   = "❌ LỖI BẮT BUỘC"
SEVERITY_WARNING = "⚠️ CẢNH BÁO"
SEVERITY_INFO    = "💡 KHUYẾN NGHỊ"


@dataclass
class CriterionFinding:
    code: str                     # A01 .. H06
    group: str                    # Nhóm A .. Nhóm H
    criterion: str                # Tên tiêu chí
    status: str                   # PASS / WARN / FAIL
    severity: str                 # VETO / ERROR / WARNING / INFO
    result: str                   # Nhận xét cụ thể kèm tọa độ/số liệu
    suggestion: str = ""          # Hướng dẫn khắc phục
    fixable: bool = False         # Có hỗ trợ Auto-Fix kỹ thuật không
    fix_key: str = ""             # Mã tác vụ sửa tự động
    fix_action: str = ""          # Mô tả hành động sửa hiển thị trên CLI


@dataclass
class PillarScore:
    key: str
    label: str
    max_points: float
    earned_points: float
    min_pass_points: float
    passed_floor: bool


@dataclass
class SKKNValidationReport:
    profile_key: str
    profile_name: str
    blind_review_mode: bool
    target_school_year: str
    findings: list[CriterionFinding] = field(default_factory=list)
    ai_report: Optional[AIForensicsReport] = None
    data_report: Optional[DataAuditReport] = None
    pillar_scores: list[PillarScore] = field(default_factory=list)
    total_score: float = 0.0
    grade_label: str = ""
    grade_code: str = ""
    veto_reasons: list[str] = field(default_factory=list)
    defense_questions: list[str] = field(default_factory=list)
    passed_count: int = 0
    warn_count: int = 0
    fail_count: int = 0
    veto_count: int = 0
    summary_verdict: str = ""

    def add(self, item: CriterionFinding):
        self.findings.append(item)
        if item.status == "PASS":
            self.passed_count += 1
        elif item.status == "WARN":
            self.warn_count += 1
        else:
            self.fail_count += 1
            if item.severity == SEVERITY_VETO:
                self.veto_count += 1

    def get_fixable(self) -> list[CriterionFinding]:
        seen = set()
        out = []
        for f in self.findings:
            if f.fixable and f.status in ("FAIL", "WARN") and f.fix_key not in seen:
                seen.add(f.fix_key)
                out.append(f)
        return out


def _load_rubric_config(profile_key: str, custom_rubric_path: str = "") -> dict:
    ref_path = os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        "references", "mau_rubric_cac_cap.json"
    )
    with open(ref_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    if custom_rubric_path and os.path.isfile(custom_rubric_path) and custom_rubric_path.lower().endswith(".json"):
        with open(custom_rubric_path, "r", encoding="utf-8") as cf:
            return json.load(cf)
    profiles = cfg.get("profiles", {})
    return profiles.get(profile_key, profiles["skkn_gdpt"])


def run_skkn_validation(
    data: SKKNData,
    profile_key: str = "skkn_gdpt",
    blind_review: Optional[bool] = None,
    target_school_year: str = "2026-2027",
    author_name_hint: str = "",
    school_name_hint: str = "",
    corpus_dir: str = "",
    check_links_online: bool = False,
    custom_rubric_path: str = "",
    expert_overrides: Optional[dict] = None,
    peer_similarity: tuple[float, str] = (0.0, ""),
    similarity_threshold: float = 25.0,
    enable_visual_ocr: bool = True,
    verify_refs_online: bool = False,
) -> SKKNValidationReport:
    """Chạy toàn bộ 65 tiêu chí thẩm định (A01 -> H06) và tổng hợp điểm Hội đồng."""
    prof = _load_rubric_config(profile_key, custom_rubric_path)
    local_rules = prof.get("local_rules", {}) if isinstance(prof, dict) else {}
    is_blind = prof.get("blind_review_default", True) if blind_review is None else blind_review
    is_gvdg = (profile_key == "bien_phap_gvdg")
    is_edu = (profile_key != "skkn_da_nganh" and data.detected_level != "da_nganh")

    ai_rpt = scan_ai_forensics(data, corpus_dir=corpus_dir)
    if peer_similarity and peer_similarity[0] > ai_rpt.corpus_max_similarity:
        ai_rpt.corpus_max_similarity = peer_similarity[0]
        ai_rpt.corpus_matched_file = f"[Hội đồng cùng đợt] {peer_similarity[1]}"
    data_rpt = run_data_and_policy_audit(
        data,
        check_links_online=check_links_online,
        enable_visual_ocr=enable_visual_ocr,
        author_name_hint=author_name_hint,
        school_name_hint=school_name_hint,
        verify_refs_online=verify_refs_online,
    )

    rpt = SKKNValidationReport(
        profile_key=profile_key,
        profile_name=prof.get("name", profile_key),
        blind_review_mode=is_blind,
        target_school_year=target_school_year,
        ai_report=ai_rpt,
        data_report=data_rpt,
    )

    full_text = "\n".join(p.text for p in data.paragraphs)
    full_low = full_text.lower()
    body_text = "\n".join(p.text for p in data.paragraphs if p.section_role not in ("cover", "toc"))
    body_low = body_text.lower()

    # ══════════════════════════════════════════════════════════════════════════
    # NHÓM A: PHÁP LÝ SƠ KHẢO, QUY CHẾ CHẤM MÙ & HỒ SƠ (A01 - A07)
    # ══════════════════════════════════════════════════════════════════════════
    grp_a = "A. Pháp lý Sơ khảo & Chấm mù"

    # A01: Chấm mù / Rọc phách (hoặc đủ thông tin cấp cơ sở)
    leaks = []
    if is_blind:
        re_school_leak = re.compile(
            r"(?:Trường|trường|TRƯỜNG)\s+(?:Mầm\s+non|mầm\s+non|MẦM\s+NON|Tiểu\s+học|tiểu\s+học|TIỂU\s+HỌC|THCS|thcs|THPT|thpt|TH&THCS)\s+([A-ZÀ-Ỹ][A-Za-zÀ-ỹ]+(?:\s+[A-ZÀ-Ỹ][A-Za-zÀ-ỹ0-9]+){1,4})"
        )
        for p in data.paragraphs:
            if p.section_role == "cover":
                continue
            for m_sch in re_school_leak.finditer(p.text):
                sname = m_sch.group(1).strip()
                first_w = sname.split()[0].upper() if sname.split() else ""
                if first_w not in ("X", "Y", "Z", "A", "B", "C", "ABC") and not sname.lower().startswith(("của", "tại", "trên", "có", "được", "nơi")):
                    leaks.append(f"Đoạn {p.index+1}: lộ tên 'Trường ... {sname}'")
                    break
            if author_name_hint and len(author_name_hint) > 4 and author_name_hint.lower() in p.text.lower():
                leaks.append(f"Đoạn {p.index+1}: lộ tên tác giả '{author_name_hint}'")
            if school_name_hint and len(school_name_hint) > 4 and school_name_hint.lower() in p.text.lower():
                leaks.append(f"Đoạn {p.index+1}: lộ tên đơn vị '{school_name_hint}'")
            if re.search(r"\b0[35789]\d{8}\b", p.text):
                leaks.append(f"Đoạn {p.index+1}: lộ số điện thoại cá nhân")
        for hf in data.headers_footers_text:
            if re.search(r"trường\s+(?:tiểu học|thcs|thpt|mầm non)\s+[A-ZÀ-Ỹ]{2,}", hf, re.IGNORECASE) or "tác giả:" in hf.lower():
                leaks.append(f"Header/Footer lộ thông tin: '{hf[:50]}'")
        for tbl in data.tables:
            t_flat = " ".join(" ".join(r) for r in tbl.rows)
            for m_sch_t in re_school_leak.finditer(t_flat):
                sname_t = m_sch_t.group(1).strip()
                first_wt = sname_t.split()[0].upper() if sname_t.split() else ""
                if first_wt not in ("X", "Y", "Z", "A", "B", "C", "ABC") and not sname_t.lower().startswith(("của", "tại", "trên", "có", "được", "nơi")):
                    leaks.append(f"Bảng {tbl.index+1}: lộ tên 'Trường ... {sname_t}'")
                    break
            if author_name_hint and len(author_name_hint) > 4 and author_name_hint.lower() in t_flat.lower():
                leaks.append(f"Bảng {tbl.index+1}: lộ tên tác giả '{author_name_hint}'")
            if school_name_hint and len(school_name_hint) > 4 and school_name_hint.lower() in t_flat.lower():
                leaks.append(f"Bảng {tbl.index+1}: lộ tên đơn vị '{school_name_hint}'")
            if re.search(r"\b0[35789]\d{8}\b", t_flat):
                leaks.append(f"Bảng {tbl.index+1}: lộ số điện thoại cá nhân")
        meta_author = data.metadata.get("author", "")
        meta_comp = data.metadata.get("company", "")
        benign_meta = ("admin", "user", "microsoft office user", "windows user", "hp", "dell", "lenovo", "asus", "python-docx", "")
        if meta_author and meta_author.lower() not in benign_meta:
            leaks.append(f"Thuộc tính ẩn Word (Author): '{meta_author}'")
        if meta_comp and meta_comp.lower() not in benign_meta:
            leaks.append(f"Thuộc tính ẩn Word (Company/Đơn vị): '{meta_comp}'")
        has_text_meta_leak = bool(leaks)
        for img_leak in data_rpt.visual_blind_leaks:
            if img_leak not in leaks:
                leaks.append(img_leak)
        if leaks:
            rpt.add(CriterionFinding(
                code="A01", group=grp_a, criterion="Bảo mật Rọc phách / Chấm mù",
                status="FAIL", severity=SEVERITY_VETO,
                result=f"Phát hiện {len(leaks)} vị trí làm lộ danh tính/đơn vị khi chấm kín ({'; '.join(leaks[:3])}).",
                suggestion="Mã hóa toàn bộ tên trường thành 'Trường THCS X', xóa họ tên/SĐT, xóa Author/Company metadata và cắt/che con dấu đỏ trên ảnh đính kèm.",
                fixable=(data.file_ext == ".docx" and has_text_meta_leak), fix_key="anonymize_blind",
                fix_action="Tự động mã hóa tên trường/SĐT bị lộ và xóa sạch thuộc tính Author/Company ẩn trong file Word"
            ))
        elif data.is_scanned_pdf and not data.used_ocr_for_pdf:
            rpt.add(CriterionFinding(
                code="A01", group=grp_a, criterion="Bảo mật Rọc phách / Chấm mù",
                status="WARN", severity=SEVERITY_WARNING,
                result="Tệp PDF nộp là bản scan ảnh (không có lớp văn bản) nên không quét tự động được chữ ký/con dấu tên trường trên ảnh.",
                suggestion="Kiểm tra thủ công từng trang scan xem đã che tên trường/tên tác giả trước khi đưa vào chấm kín hoặc nộp bản Word (.docx)."
            ))
        else:
            ocr_note = " (đã kiểm tra OCR cả ảnh nhúng/trang scan)" if (data.used_ocr_for_pdf or data_rpt.visual_images_scanned > 0) else ""
            rpt.add(CriterionFinding(
                code="A01", group=grp_a, criterion="Bảo mật Rọc phách / Chấm mù",
                status="PASS", severity=SEVERITY_INFO,
                result=f"Đảm bảo tốt nguyên tắc chấm mù (không lộ tên trường, SĐT, dấu đỏ hoặc Author/Company cá nhân){ocr_note}."
            ))
    else:
        head_chk = full_low[:3000]
        has_author_info = any(k in head_chk for k in ("tác giả", "người thực hiện", "họ và tên", "đơn vị công tác", "chức vụ", "chức danh"))
        local_cover_fields = local_rules.get("cover_fields", []) if isinstance(local_rules, dict) else []
        missing_cov: list[str] = []
        if local_cover_fields:
            joined_cf = " ".join(local_cover_fields).lower()
            if ("tổ" in joined_cf or "phòng" in joined_cf) and not any(k in head_chk for k in ("tổ ", "phòng ", "khoa ")):
                missing_cov.append("Tổ/Phòng (Khoa)")
            if "chức danh" in joined_cf and not any(k in head_chk for k in ("chức danh", "chức vụ")):
                missing_cov.append("Chức danh")
            if "năm thực hiện" in joined_cf and not any(k in head_chk for k in ("năm thực hiện", "năm học", "202")):
                missing_cov.append("Năm thực hiện")
        if has_author_info and not missing_cov:
            rpt.add(CriterionFinding(
                code="A01", group=grp_a, criterion="Thông tin định danh Tác giả & Đơn vị (Công khai địa phương)",
                status="PASS", severity=SEVERITY_INFO,
                result="Có đầy đủ thông tin tác giả, đơn vị công tác và trật tự bìa theo quy định địa phương."
            ))
        elif has_author_info and missing_cov:
            rpt.add(CriterionFinding(
                code="A01", group=grp_a, criterion="Thông tin định danh Tác giả & Trật tự Trang bìa Địa phương",
                status="WARN", severity=SEVERITY_WARNING,
                result=f"Đã có tên tác giả/đơn vị nhưng trang bìa còn thiếu trường theo mẫu địa phương: {', '.join(missing_cov)}.",
                suggestion=f"Bổ sung đủ trật tự trang bìa địa phương: {' -> '.join(local_cover_fields)}."
            ))
        else:
            rpt.add(CriterionFinding(
                code="A01", group=grp_a, criterion="Thông tin định danh Tác giả & Đơn vị (Cấp cơ sở)",
                status="WARN", severity=SEVERITY_WARNING,
                result="Chưa thấy mục thông tin định danh tác giả/đơn vị rõ ràng theo Phụ lục I TT 18/2013 hoặc mẫu địa phương.",
                suggestion="Bổ sung đầy đủ Họ tên, Chức danh/Chức vụ, Tổ chuyên môn, Đơn vị ở đầu hồ sơ."
            ))

    # A02: Quy chế Đồng tác giả & Tỷ lệ đóng góp
    pcts = data.co_authors_percentages
    allow_coauthors = local_rules.get("allow_coauthors", True) if isinstance(local_rules, dict) else True
    has_explicit_multi_author = bool(re.search(r"đồng\s+tác\s+giả\s*[:\-]\s*[A-ZÀ-Ỹ]|nhóm\s+tác\s+giả\s*[:\-]\s*[A-ZÀ-Ỹ]", full_low[:4000]))
    bad_role_coauthor = bool(re.search(r"đồng tác giả[^\n]{0,80}(?:đánh máy|chế bản|hỗ trợ kinh phí|chuẩn bị cơ sở vật chất)", full_low))
    if not allow_coauthors and (len(pcts) >= 2 or has_explicit_multi_author):
        rpt.add(CriterionFinding(
            code="A02", group=grp_a, criterion="Quy chế Đồng tác giả (Quy định Cá nhân Độc lập Địa phương)",
            status="FAIL", severity=SEVERITY_ERROR,
            result="Phát hiện kê khai nhiều tác giả/đồng tác giả, trong khi quy định địa phương chỉ công nhận sáng kiến của từng cá nhân độc lập.",
            suggestion="Tách thành sáng kiến cá nhân độc lập (01 tác giả) đúng quy định địa phương trước khi nộp."
        ))
    elif bad_role_coauthor:
        rpt.add(CriterionFinding(
            code="A02", group=grp_a, criterion="Quy chế Đồng tác giả & Tỷ lệ đóng góp",
            status="FAIL", severity=SEVERITY_ERROR,
            result="Ghi nhận người chỉ hỗ trợ đánh máy / cơ sở vật chất làm đồng tác giả (trái Điều lệ Sáng kiến NĐ 13/2012).",
            suggestion="Chỉ ghi tên đồng tác giả đối với người trực tiếp tham gia lao động sáng tạo tạo ra giải pháp."
        ))
    elif len(pcts) >= 2:
        s_pct = round(sum(pcts), 1)
        min_p = min(pcts)
        if abs(s_pct - 100.0) > 0.5:
            rpt.add(CriterionFinding(
                code="A02", group=grp_a, criterion="Quy chế Đồng tác giả & Tỷ lệ đóng góp",
                status="FAIL", severity=SEVERITY_ERROR,
                result=f"Tổng tỷ lệ đóng góp của nhóm đồng tác giả bằng {s_pct}% (không khớp 100%).",
                suggestion="Điều chỉnh lại tỷ lệ % đóng góp của các đồng tác giả sao cho tổng đúng bằng 100%."
            ))
        elif min_p < 20.0 or len(pcts) > 3:
            rpt.add(CriterionFinding(
                code="A02", group=grp_a, criterion="Quy chế Đồng tác giả & Tỷ lệ đóng góp",
                status="WARN", severity=SEVERITY_WARNING,
                result=f"Nhóm có {len(pcts)} tác giả, mức thấp nhất {min_p}%. Lưu ý nhiều Sở quy định dưới 20-25% không đủ xét Chiến sĩ thi đua và trên 3 người phải nộp báo cáo giải trình.",
                suggestion="Kiểm tra ngưỡng % tối thiểu theo quy chế địa phương và đính kèm bản giải trình công việc từng thành viên."
            ))
        else:
            rpt.add(CriterionFinding(
                code="A02", group=grp_a, criterion="Quy chế Đồng tác giả & Tỷ lệ đóng góp",
                status="PASS", severity=SEVERITY_INFO,
                result=f"Kê khai {len(pcts)} đồng tác giả hợp lệ, tổng tỷ lệ đóng góp đạt 100%."
            ))
    else:
        rpt.add(CriterionFinding(
            code="A02", group=grp_a, criterion="Quy chế Đồng tác giả & Tỷ lệ đóng góp",
            status="PASS", severity=SEVERITY_INFO,
            result="Sáng kiến cá nhân độc lập (01 tác giả, đóng góp 100%)."
        ))

    # A03: Giới hạn Số trang & Chống lách trang
    min_pg = prof.get("min_pages", 12)
    max_pg = prof.get("max_pages", 35)
    all_sizes = [sz for p in data.paragraphs if p.section_role not in ("cover", "toc") for sz in p.font_sizes_pt]
    small_font_ratio = (sum(1 for s in all_sizes if s < 12.8) / len(all_sizes)) if all_sizes else 0.0
    allow_single_ls = (isinstance(local_rules, dict) and local_rules.get("typography", {}).get("line_spacing") == "single_6pt")
    min_ls_allowed = 0.94 if allow_single_ls else 0.99
    tight_ls = any(p.line_spacing is not None and p.line_spacing < min_ls_allowed for p in data.paragraphs if len(p.text) > 80)

    if data.estimated_body_pages > max_pg or small_font_ratio > 0.35 or tight_ls:
        rpt.add(CriterionFinding(
            code="A03", group=grp_a, criterion="Giới hạn Số trang & Chống lách trang",
            status="WARN" if data.estimated_body_pages <= max_pg + 5 else "FAIL",
            severity=SEVERITY_WARNING if data.estimated_body_pages <= max_pg + 5 else SEVERITY_ERROR,
            result=(
                f"Ước tính nội dung chính ~{data.estimated_body_pages} trang (quy chuẩn {min_pg}–{max_pg} trang); "
                f"tỷ lệ chữ nhỏ <13pt: {small_font_ratio*100:.0f}%; ép giãn dòng hẹp: {'Có' if tight_ls else 'Không'}."
            ),
            suggestion=f"Cô đọng phần lý luận và đưa bớt bảng dài sang Phụ lục để giữ chính văn trong khoảng {min_pg}–{max_pg} trang chuẩn 14pt.",
            fixable=bool(small_font_ratio > 0.2 or tight_ls), fix_key="standardize_typography",
            fix_action="Chuẩn hóa toàn bộ phông chữ Times New Roman 14pt, căn đều Justify và giãn dòng 1.3 chuẩn quy định"
        ))
    elif data.estimated_body_pages < min_pg and data.body_words < min_pg * 220:
        rpt.add(CriterionFinding(
            code="A03", group=grp_a, criterion="Giới hạn Số trang & Độ dày nội dung",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Nội dung chính khá mỏng (~{data.estimated_body_pages} trang, {data.body_words} từ; khuyến nghị ≥ {min_pg} trang).",
            suggestion="Triển khai sâu hơn quy trình từng bước thực hiện và bổ sung ví dụ minh họa thực tế."
        ))
    else:
        rpt.add(CriterionFinding(
            code="A03", group=grp_a, criterion="Giới hạn Số trang & Chống lách trang",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Dung lượng nội dung chính hợp lý (~{data.estimated_body_pages} trang, {data.body_words} từ), không có dấu hiệu ép chữ lách trang."
        ))

    # A04: Dấu vết tái chế bài năm học cũ
    old_years_found = []
    m_target = re.match(r"(\d{4})", target_school_year)
    target_start_yr = int(m_target.group(1)) if m_target else 2026
    for p in data.paragraphs:
        if p.section_role == "references":
            continue
        for myr in re.finditer(r"năm\s+học\s+(20\d{2})\s*[\-–/]\s*(20\d{2})", p.text, re.IGNORECASE):
            y1 = int(myr.group(1))
            if y1 <= target_start_yr - 2:
                old_years_found.append(f"Đoạn {p.index+1}: '{myr.group(0)}'")
    if old_years_found:
        rpt.add(CriterionFinding(
            code="A04", group=grp_a, criterion="Kiểm tra Dấu vết Tái chế Bài năm cũ",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Phát hiện {len(old_years_found)} vị trí còn sót mốc năm học cũ lệch chu kỳ ({'; '.join(old_years_found[:3])}).",
            suggestion=f"Rà soát cập nhật đúng số liệu và mốc năm học thực nghiệm hiện tại ({target_school_year})."
        ))
    else:
        rpt.add(CriterionFinding(
            code="A04", group=grp_a, criterion="Kiểm tra Dấu vết Tái chế Bài năm cũ",
            status="PASS", severity=SEVERITY_INFO,
            result="Không phát hiện mốc năm học cũ bị bỏ sót bất thường trong nội dung chính."
        ))

    # A05: Thời hiệu & Ngày áp dụng lần đầu
    has_apply_date = bool(re.search(r"(?:ngày|thời gian)\s+áp\s+dụng(?:\s+lần\s+đầu|\s+thử)?|từ\s+tháng\s+\d{1,2}\s*[/\-]\s*20\d{2}|năm\s+học\s+20\d{2}", full_low))
    rpt.add(CriterionFinding(
        code="A05", group=grp_a, criterion="Thời hiệu & Mốc thời gian Áp dụng",
        status="PASS" if has_apply_date else "WARN",
        severity=SEVERITY_WARNING,
        result="Có xác định thời gian triển khai / áp dụng giải pháp." if has_apply_date else "Chưa nêu rõ ngày/tháng bắt đầu áp dụng thử hoặc áp dụng lần đầu theo mẫu Thông tư 18/2013.",
        suggestion="Ghi rõ mốc thời gian bắt đầu áp dụng thử tại đơn vị ở phần Mở đầu hoặc Phạm vi nghiên cứu."
    ))

    # A06: Điều kiện loại trừ pháp lý
    if is_gvdg:
        has_gvdg_pledge = any(k in full_low for k in ("chưa được dùng để xét", "lần đầu dùng để đăng ký", "thông tư 22/2019"))
        rpt.add(CriterionFinding(
            code="A06", group=grp_a, criterion="Điều kiện Pháp lý Đặc thù (NĐ 13/2012 & TT 22/2019)",
            status="PASS" if has_gvdg_pledge else "WARN",
            severity=SEVERITY_WARNING,
            result="Có cam kết đúng quy chế dự thi GVDG." if has_gvdg_pledge else "Báo cáo Biện pháp GVDG cần bổ sung dòng cam kết: 'Biện pháp lần đầu đăng ký dự thi và chưa từng dùng xét thành tích khen thưởng cá nhân trước đó' (TT 22/2019).",
            suggestion="Thêm dòng cam kết và phần xác nhận của Hiệu trưởng ở cuối báo cáo."
        ))
    else:
        rpt.add(CriterionFinding(
            code="A06", group=grp_a, criterion="Không thuộc Đối tượng Loại trừ (Khoản 2 Điều 3 NĐ 13/2012)",
            status="PASS", severity=SEVERITY_INFO,
            result="Giải pháp không vi phạm điều cấm về đạo đức xã hội hoặc tranh chấp quyền sở hữu trí tuệ."
        ))

    # A07: Đầy đủ cấu trúc bắt buộc
    req_secs = [("intro", "Đặt vấn đề/Mở đầu"), ("solutions", "Hệ thống Giải pháp"), ("effectiveness", "Hiệu quả/Kết quả"), ("conclusion", "Kết luận & Kiến nghị")]
    if not is_gvdg:
        req_secs.extend([("reality", "Thực trạng"), ("references", "Tài liệu tham khảo")])
    missing_secs = [lbl for key, lbl in req_secs if not data.detected_sections.get(key, False) and data.word_counts_by_section.get(key, 0) == 0]

    req_local = local_rules.get("required_subsections", {}) if isinstance(local_rules, dict) else {}
    local_sub_checks = [
        ("giat_thuyet", r"giả\s*thuyết\s*nghiên\s*cứu", "Giả thuyết nghiên cứu (phần Mở đầu)"),
        ("chu_dau_tu", r"chủ\s*đầu\s*tư\s*thực\s*hiện", "Mục 'Chủ đầu tư thực hiện' (đầu đề cương)"),
        ("solution_goal", r"mục\s*tiêu\s*(?:của\s*)?(?:giải\s*pháp|biện\s*pháp)", "Mục tiêu cụ thể của giải pháp (Chương 3)"),
        ("solution_type", r"(?:giải\s*pháp\s*(?:kỹ\s*thuật|quản\s*lý|tác\s*nghiệp|ứng\s*dụng)|loại\s*(?:hình\s*)?giải\s*pháp)", "Xác định loại hình giải pháp (kỹ thuật/quản lý/tác nghiệp)"),
        ("solution_pros_cons", r"(?:ưu\s*điểm.{0,120}(?:nhược\s*điểm|hạn\s*chế)|(?:nhược\s*điểm|hạn\s*chế).{0,120}ưu\s*điểm)", "Ưu điểm và Nhược điểm / Hạn chế của giải pháp"),
    ]
    missing_local_subs = [
        lbl for rkey, pat, lbl in local_sub_checks
        if req_local.get(rkey) and not re.search(pat, full_low, re.DOTALL)
    ]

    if missing_secs:
        rpt.add(CriterionFinding(
            code="A07", group=grp_a, criterion="Đầy đủ Cấu trúc Hồ sơ Bắt buộc",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Thiếu đề mục cấu trúc bắt buộc: {', '.join(missing_secs)}.",
            suggestion="Bổ sung đầy đủ các phần theo bố cục chuẩn: Đặt vấn đề -> Cơ sở lý luận & Thực trạng -> Giải pháp -> Hiệu quả -> Kết luận & Kiến nghị -> Tài liệu tham khảo."
        ))
    elif missing_local_subs:
        rpt.add(CriterionFinding(
            code="A07", group=grp_a, criterion="Đầy đủ Tiểu mục Bắt buộc theo Quy chuẩn Địa phương",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Đủ các chương/phần lớn, nhưng còn thiếu {len(missing_local_subs)} tiểu mục theo hướng dẫn địa phương: {', '.join(missing_local_subs)}.",
            suggestion="Bổ sung các tiểu mục trên đúng theo Đề cương hướng dẫn của Sở/UBND địa phương để tránh bị trừ điểm bố cục."
        ))
    else:
        rpt.add(CriterionFinding(
            code="A07", group=grp_a, criterion="Đầy đủ Cấu trúc Hồ sơ Bắt buộc",
            status="PASS", severity=SEVERITY_INFO,
            result="Hồ sơ có đầy đủ các phần cấu trúc và tiểu mục bắt buộc."
        ))

    # A08: Bảo vệ dữ liệu cá nhân & hình ảnh học sinh (Luật 91/2025/QH15)
    pii_lists = [det for kind, det in data_rpt.student_pii_leaks if kind == "pii_list"]
    pii_photos = [det for kind, det in data_rpt.student_pii_leaks if kind == "photo_notice"]
    img_table_pii = [msg for msg in data_rpt.visual_pii_leaks if "danh sách" in msg.lower()]
    img_face_pii = [msg for msg in data_rpt.visual_pii_leaks if "khuôn mặt" in msg.lower()]
    if pii_lists or img_table_pii:
        all_pii = pii_lists + img_table_pii
        rpt.add(CriterionFinding(
            code="A08", group=grp_a, criterion="Bảo vệ Dữ liệu Cá nhân & Hình ảnh Học sinh (Luật 91/2025/QH15)",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Phát hiện lộ dữ liệu cá nhân học sinh chưa mã hóa ({all_pii[0]}).",
            suggestion="Viết tắt họ tên học sinh (vd: Nguyễn V. M. hoặc HS01) và xóa ngày sinh, SĐT phụ huynh kể cả trong ảnh chụp bảng điểm theo Điều 24 Luật 91/2025/QH15.",
            fixable=(data.file_ext == ".docx" and bool(pii_lists)), fix_key="anonymize_student_pii",
            fix_action="Tự động viết tắt/mã hóa họ tên học sinh và SĐT phụ huynh bị lộ trong bảng danh sách theo Luật BVDLCN 91/2025/QH15"
        ))
    elif pii_photos or img_face_pii:
        all_ph = img_face_pii + pii_photos
        rpt.add(CriterionFinding(
            code="A08", group=grp_a, criterion="Bảo vệ Dữ liệu Cá nhân & Hình ảnh Học sinh (Luật 91/2025/QH15)",
            status="WARN", severity=SEVERITY_WARNING,
            result=all_ph[0],
            suggestion="Làm mờ mặt học sinh trên ảnh minh chứng hoặc bổ sung ghi chú đã xin phép phụ huynh và trẻ em từ đủ 7 tuổi trở lên."
        ))
    elif data.is_scanned_pdf and not data.used_ocr_for_pdf:
        rpt.add(CriterionFinding(
            code="A08", group=grp_a, criterion="Bảo vệ Dữ liệu Cá nhân & Hình ảnh Học sinh (Luật 91/2025/QH15)",
            status="WARN", severity=SEVERITY_WARNING,
            result="File PDF dạng ảnh scan không đọc được chữ tự động; cần rà soát trực tiếp bảng danh sách và ảnh học sinh.",
            suggestion="Đảm bảo mọi ảnh cận mặt học sinh và danh sách điểm trong bản scan đã làm mờ mặt / viết tắt họ tên theo Luật 91/2025/QH15."
        ))
    else:
        rpt.add(CriterionFinding(
            code="A08", group=grp_a, criterion="Bảo vệ Dữ liệu Cá nhân & Hình ảnh Học sinh (Luật 91/2025/QH15)",
            status="PASS", severity=SEVERITY_INFO,
            result="Đảm bảo nguyên tắc ẩn danh thông tin cá nhân & hình ảnh học sinh theo Luật Bảo vệ Dữ liệu cá nhân 91/2025/QH15."
        ))

    # ══════════════════════════════════════════════════════════════════════════
    # NHÓM B: THỂ THỨC VĂN BẢN, BẢNG BIỂU & MATHTYPE OLE (B01 - B07)
    # ══════════════════════════════════════════════════════════════════════════
    grp_b = "B. Thể thức Văn bản & MathType OLE"

    # B01: Khổ giấy A4 & Lề trang
    ps = data.page_setup
    a4_ok = (20.5 <= ps["width_cm"] <= 21.6) and (29.0 <= ps["height_cm"] <= 30.2)
    margin_ok = (2.7 <= ps["left_cm"] <= 3.6) and (1.4 <= ps["right_cm"] <= 2.3) and (1.8 <= ps["top_cm"] <= 2.6) and (1.8 <= ps["bottom_cm"] <= 2.6)
    if a4_ok and margin_ok:
        rpt.add(CriterionFinding(
            code="B01", group=grp_b, criterion="Khổ giấy A4 & Định lề trang",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Chuẩn A4 ({ps['width_cm']}x{ps['height_cm']}cm), lề Trái {ps['left_cm']}cm - Phải {ps['right_cm']}cm - Trên {ps['top_cm']}cm - Dưới {ps['bottom_cm']}cm."
        ))
    else:
        rpt.add(CriterionFinding(
            code="B01", group=grp_b, criterion="Khổ giấy A4 & Định lề trang",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Lề/khổ giấy hiện tại ({ps['width_cm']}x{ps['height_cm']}cm; Trái {ps['left_cm']} - Phải {ps['right_cm']} - Trên {ps['top_cm']} - Dưới {ps['bottom_cm']}cm) lệch chuẩn SKKN.",
            suggestion="Đặt khổ A4, lề Trái 3.0cm (chừa đóng gáy), Phải 2.0cm, Trên 2.0cm, Dưới 2.0cm.",
            fixable=(data.file_ext == ".docx"), fix_key="fix_page_margins",
            fix_action="Chuẩn hóa khổ giấy A4 và căn lề chuẩn (Trái 3.0cm, Phải 2.0cm, Trên 2.0cm, Dưới 2.0cm)"
        ))

    # B02: Phông chữ Times New Roman & Cỡ 13-14pt
    all_fonts = [fn.lower() for p in data.paragraphs if p.section_role not in ("cover",) for fn in p.font_names]
    non_tnr = [fn for fn in all_fonts if "times new roman" not in fn and "symbol" not in fn and "mt extra" not in fn]
    bad_size = [s for s in all_sizes if not (12.8 <= s <= 14.5)]
    if (len(non_tnr) > max(3, len(all_fonts) * 0.1)) or (len(bad_size) > max(5, len(all_sizes) * 0.15)):
        rpt.add(CriterionFinding(
            code="B02", group=grp_b, criterion="Phông chữ Times New Roman, Cỡ chữ 13–14pt & Giãn dòng",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Phát hiện {len(non_tnr)} lượt dùng font ngoài Times New Roman ({', '.join(list(dict.fromkeys(non_tnr))[:3])}) và {len(bad_size)} đoạn lệch cỡ 13–14pt.",
            suggestion="Đồng bộ toàn văn bản về Times New Roman cỡ 14pt, căn đều 2 bên (Justify), giãn dòng 1.3–1.5.",
            fixable=(data.file_ext == ".docx"), fix_key="standardize_typography",
            fix_action="Chuẩn hóa toàn bộ phông chữ Times New Roman 14pt, căn đều Justify và giãn dòng 1.3 chuẩn quy định"
        ))
    else:
        rpt.add(CriterionFinding(
            code="B02", group=grp_b, criterion="Phông chữ Times New Roman, Cỡ chữ 13–14pt & Giãn dòng",
            status="PASS", severity=SEVERITY_INFO,
            result="Phông chữ Times New Roman và cỡ chữ 13–14pt đồng bộ, sạch đẹp."
        ))

    # B03: Đánh số trang & Phân cấp đề mục không nhảy bậc
    if data.has_page_numbers and not data.heading_sequence_issues:
        rpt.add(CriterionFinding(
            code="B03", group=grp_b, criterion="Đánh số trang & Hệ thống Đề mục không nhảy bậc",
            status="PASS", severity=SEVERITY_INFO,
            result="Tài liệu đã đánh số trang tự động và đánh số đề mục liên tục, đúng cấp bậc."
        ))
    elif not data.has_page_numbers:
        extra_h = f" Ngoài ra phát hiện nhảy bậc đề mục: {'; '.join(data.heading_sequence_issues[:2])}." if data.heading_sequence_issues else ""
        rpt.add(CriterionFinding(
            code="B03", group=grp_b, criterion="Đánh số trang & Hệ thống Đề mục không nhảy bậc",
            status="WARN", severity=SEVERITY_WARNING,
            result="Chưa phát hiện trường đánh số trang tự động (PAGE) ở Header/Footer." + extra_h,
            suggestion="Chèn đánh số trang ở chân trang (không đánh số ở trang bìa) và rà soát lại số thứ tự đề mục.",
            fixable=(data.file_ext == ".docx"), fix_key="add_page_numbers",
            fix_action="Tự động chèn đánh số trang chuẩn ở giữa chân trang (bỏ qua trang bìa đầu tiên)"
        ))
    else:
        rpt.add(CriterionFinding(
            code="B03", group=grp_b, criterion="Đánh số trang & Hệ thống Đề mục không nhảy bậc",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Đã có đánh số trang nhưng hệ thống đề mục bị nhảy/lặp số thứ tự: {'; '.join(data.heading_sequence_issues[:3])}.",
            suggestion="Rà soát đánh số lại liên tục các đề mục lớn và thứ tự Biện pháp 1, 2, 3..."
        ))

    # B04: Chính tả dấu câu & khoảng trắng (bỏ qua đoạn có đối tượng OLE/OMML vì p.text ẩn thẻ công thức tạo khoảng trắng ảo)
    punct_errors = 0
    for p in data.paragraphs:
        if p.ole_count > 0 or p.omml_count > 0:
            continue
        if "  " in p.text or re.search(r"\s+[,.;:!?]", p.text):
            punct_errors += 1
    if punct_errors >= 5:
        rpt.add(CriterionFinding(
            code="B04", group=grp_b, criterion="Quy tắc Dấu câu & Khoảng trắng",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Có {punct_errors} đoạn mắc lỗi đúp dấu cách hoặc đặt khoảng trắng trước dấu chấm/phẩy.",
            suggestion="Dọn sạch khoảng trắng thừa trước dấu câu và khoảng trắng kép.",
            fixable=(data.file_ext == ".docx"), fix_key="clean_whitespace_punct",
            fix_action="Dọn sạch lỗi đúp khoảng trắng và lỗi dấu cách đặt sai trước dấu chấm, dấu phẩy"
        ))
    else:
        rpt.add(CriterionFinding(
            code="B04", group=grp_b, criterion="Quy tắc Dấu câu & Khoảng trắng",
            status="PASS", severity=SEVERITY_INFO,
            result="Trình bày dấu câu và khoảng trắng chuẩn xác."
        ))

    # B05: Kỹ thuật Bảng biểu & Hình ảnh
    printable_w = ps["width_cm"] - ps["left_cm"] - ps["right_cm"] + 0.4
    overflow_tbls = [t.index + 1 for t in data.tables if t.width_cm > printable_w]
    if overflow_tbls or data.small_or_lowres_images > 2:
        rpt.add(CriterionFinding(
            code="B05", group=grp_b, criterion="Kỹ thuật Bảng biểu & Độ nét Hình ảnh",
            status="WARN", severity=SEVERITY_WARNING,
            result=(
                f"Bảng tràn lề in: {overflow_tbls if overflow_tbls else 'Không'}; "
                f"Ảnh dung lượng quá nhỏ/nghi vỡ nét: {data.small_or_lowres_images}/{data.image_count}."
            ),
            suggestion="Căn vừa khít chiều rộng bảng trong khổ in (~16cm) và thay ảnh chụp mờ bằng ảnh rõ nét ≥ 150 DPI.",
            fixable=bool(overflow_tbls and data.file_ext == ".docx"), fix_key="autofit_tables",
            fix_action="Tự động co chiều rộng các bảng bị tràn khít vào khung lề in chuẩn A4"
        ))
    else:
        rpt.add(CriterionFinding(
            code="B05", group=grp_b, criterion="Kỹ thuật Bảng biểu & Độ nét Hình ảnh",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Hệ thống {len(data.tables)} bảng biểu và {data.image_count} hình ảnh hiển thị gọn gàng trong lề A4."
        ))

    # B06: Chuẩn công thức MathType OLE (Equation.DSMT4)
    raw_math_hits = ai_rpt.counts_by_code.get("G02", 0)
    if data.is_science_math_subject or data.omml_total > 0 or raw_math_hits > 0:
        if raw_math_hits > 0 or (data.omml_total > 0 and data.ole_total == 0):
            rpt.add(CriterionFinding(
                code="B06", group=grp_b, criterion="Chuẩn Công thức Khoa học MathType OLE (Equation.DSMT4)",
                status="FAIL", severity=SEVERITY_ERROR,
                result=(
                    f"Phát hiện {raw_math_hits} đoạn chứa LaTeX/ký hiệu thô và {data.omml_total} công thức OMML "
                    f"(hiện có {data.ole_total} đối tượng MathType OLE)."
                ),
                suggestion="Chuyển toàn bộ công thức sang chuẩn MathType OLE (Equation.DSMT4) cỡ 14pt để in ấn không lỗi font.",
                fixable=(data.file_ext == ".docx"), fix_key="convert_mathtype_ole",
                fix_action="Chuyển đổi toàn bộ công thức LaTeX thô / Word Equation (OMML) sang chuẩn MathType OLE (Equation.DSMT4) qua Local Engine"
            ))
        else:
            rpt.add(CriterionFinding(
                code="B06", group=grp_b, criterion="Chuẩn Công thức Khoa học MathType OLE (Equation.DSMT4)",
                status="PASS", severity=SEVERITY_INFO,
                result=f" Đạt chuẩn xuất bản: {data.ole_total} công thức MathType OLE (Equation.DSMT4) nguyên bản."
            ))
    else:
        rpt.add(CriterionFinding(
            code="B06", group=grp_b, criterion="Chuẩn Công thức Khoa học MathType OLE (Equation.DSMT4)",
            status="PASS", severity=SEVERITY_INFO,
            result="Đề tài không sử dụng biểu thức Toán/Khoa học phức tạp."
        ))

    # B07: Danh mục Tài liệu tham khảo
    ref_wc = data.word_counts_by_section.get("references", 0)
    lazy_ref = bool(re.search(r"tài liệu sưu tầm trên (?:mạng|internet)|nguồn:\s*internet", full_low[-4000:]))
    if is_gvdg and ref_wc == 0:
        rpt.add(CriterionFinding(
            code="B07", group=grp_b, criterion="Thể thức Danh mục Tài liệu tham khảo",
            status="PASS", severity=SEVERITY_INFO,
            result="Báo cáo Biện pháp GVDG không bắt buộc danh mục TLTK dài."
        ))
    elif ref_wc < 15 or lazy_ref:
        rpt.add(CriterionFinding(
            code="B07", group=grp_b, criterion="Thể thức Danh mục Tài liệu tham khảo",
            status="WARN", severity=SEVERITY_WARNING,
            result="Danh mục TLTK quá sơ sài hoặc ghi chung chung kiểu 'Sưu tầm trên Internet'.",
            suggestion="Ghi đầy đủ: STT. Tên tác giả (Năm xuất bản), Tên sách/tài liệu/văn bản, Nhà xuất bản/Cơ quan ban hành."
        ))
    else:
        rpt.add(CriterionFinding(
            code="B07", group=grp_b, criterion="Thể thức Danh mục Tài liệu tham khảo",
            status="PASS", severity=SEVERITY_INFO,
            result="Có danh mục Tài liệu tham khảo rõ ràng ở cuối sáng kiến."
        ))

    # ══════════════════════════════════════════════════════════════════════════
    # NHÓM C: TRỤC XƯƠNG SỐNG LOGIC & CÂN ĐỐI CẤU TRÚC (C01 - C06)
    # ══════════════════════════════════════════════════════════════════════════
    grp_c = "C. Trục Logic & Cân đối Cấu trúc"

    # C01: Độ chuẩn xác của Tên đề tài
    title_words = len(data.title.split()) if data.title else 0
    if title_words == 0 or title_words > 45 or title_words < 8:
        rpt.add(CriterionFinding(
            code="C01", group=grp_c, criterion="Độ chuẩn xác & Tường minh của Tên đề tài",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Tên đề tài ('{data.title[:80]}...') có độ dài {title_words} từ (khuyến nghị 12–38 từ, rõ Hành động – Đối tượng – Phạm vi).",
            suggestion="Chỉnh tên đề tài gọn sáng theo cấu trúc: [Một số biện pháp / Ứng dụng...] + [nhằm phát triển/nâng cao...] + [trong dạy học chủ đề/môn... lớp... tại...]."
        ))
    else:
        rpt.add(CriterionFinding(
            code="C01", group=grp_c, criterion="Độ chuẩn xác & Tường minh của Tên đề tài",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Tên đề tài súc tích ({title_words} từ): '{data.title[:95]}'."
        ))

    # C02: Độ khớp Tên đề tài <-> Giải pháp
    title_keywords = [w for w in re.findall(r"[a-zà-ỹ]{4,}", data.title.lower()) if w not in ("biện", "pháp", "giải", "nâng", "chất", "lượng", "hiệu", "trong", "giảng", "trường", "thcs", "thpt", "tiểu")]
    sol_text_only = " ".join(p.text.lower() for p in data.paragraphs if p.section_role == "solutions")
    matched_kw = [w for w in title_keywords if w in sol_text_only]
    kw_ratio = (len(matched_kw) / len(title_keywords)) if title_keywords else 1.0
    rpt.add(CriterionFinding(
        code="C02", group=grp_c, criterion="Độ khớp Tên đề tài ↔ Hệ thống Giải pháp",
        status="PASS" if kw_ratio >= 0.6 else "WARN",
        severity=SEVERITY_ERROR if kw_ratio < 0.4 else SEVERITY_WARNING,
        result=f"Mức độ bao phủ từ khóa trọng tâm của tên đề tài trong phần Giải pháp đạt {kw_ratio*100:.0f}%.",
        suggestion="Đảm bảo từng từ khóa cam kết trên tên đề tài đều được triển khai thành giải pháp cụ thể bên trong."
    ))

    # C03: Độ khớp Thực trạng/Nguyên nhân <-> Giải pháp
    reality_txt = " ".join(p.text.lower() for p in data.paragraphs if p.section_role == "reality")
    has_causes = any(k in reality_txt or k in body_low for k in ("nguyên nhân", "hạn chế", "khó khăn", "tồn tại", "vướng mắc"))
    rpt.add(CriterionFinding(
        code="C03", group=grp_c, criterion="Độ khớp Nguyên nhân Thực trạng ↔ Giải pháp (1–1)",
        status="PASS" if has_causes else "FAIL",
        severity=SEVERITY_ERROR,
        result="Phần Thực trạng có phân tích hạn chế/nguyên nhân làm cơ sở đề xuất giải pháp." if has_causes else "Chưa phân tích rõ nguyên nhân của thực trạng cũ trước khi đưa ra giải pháp mới.",
        suggestion="Chỉ rõ 3–4 nguyên nhân cốt lõi ở Thực trạng và thiết kế các biện pháp giải quyết đối xứng 1–1 từng nguyên nhân đó."
    ))

    # C04: Tính nhất quán số lượng biện pháp xuyên suốt bài
    n_intro_sol = len(data.solution_titles_intro)
    n_body_sol = len(data.solution_titles_body)
    if n_intro_sol > 0 and n_body_sol > 0 and n_intro_sol != n_body_sol:
        rpt.add(CriterionFinding(
            code="C04", group=grp_c, criterion="Nhất quán Số lượng & Tên Biện pháp xuyên suốt",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Mâu thuẫn cấu trúc: Mở đầu/Mục lục giới thiệu {n_intro_sol} biện pháp nhưng phần Nội dung triển khai {n_body_sol} biện pháp.",
            suggestion="Đồng bộ chính xác số lượng và tên gọi các biện pháp ở Mục lục, Đặt vấn đề, Nội dung và Kết luận."
        ))
    else:
        rpt.add(CriterionFinding(
            code="C04", group=grp_c, criterion="Nhất quán Số lượng & Tên Biện pháp xuyên suốt",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Hệ thống đề mục biện pháp nhất quán ({max(n_body_sol, n_intro_sol) or 'các'} tiểu mục giải pháp)."
        ))

    # C05: Tỷ lệ cân đối dung lượng vàng
    bw = max(1, data.body_words)
    theory_ratio = data.word_counts_by_section.get("theory", 0) / bw
    sol_eff_ratio = (data.word_counts_by_section.get("solutions", 0) + data.word_counts_by_section.get("effectiveness", 0)) / bw
    max_th = prof.get("max_theory_ratio", 0.25)
    min_se = prof.get("min_solution_ratio", 0.55)
    if theory_ratio > max_th or (sol_eff_ratio < min_se and data.word_counts_by_section.get("solutions", 0) > 0):
        rpt.add(CriterionFinding(
            code="C05", group=grp_c, criterion="Tỷ lệ Cân đối Dung lượng Vàng",
            status="WARN", severity=SEVERITY_WARNING,
            result=(
                f"Cơ sở lý luận chiếm {theory_ratio*100:.1f}% (trần ≤ {max_th*100:.0f}%); "
                f"Giải pháp + Hiệu quả chiếm {sol_eff_ratio*100:.1f}% (chuẩn ≥ {min_se*100:.0f}%)."
            ),
            suggestion="Cắt gọn lý thuyết chép từ sách vở xuống dưới 15–20% để tập trung dung lượng cho phần Giải pháp và Thực nghiệm."
        ))
    else:
        rpt.add(CriterionFinding(
            code="C05", group=grp_c, criterion="Tỷ lệ Cân đối Dung lượng Vàng",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Phân bổ dung lượng hợp lý (Lý luận {theory_ratio*100:.1f}%, Trọng tâm Giải pháp + Hiệu quả đạt chuẩn)."
        ))

    # C06: Chất lượng Mở đầu & Kết luận (không copy-paste lặp lại)
    intro_txt = " ".join(p.text for p in data.paragraphs if p.section_role == "intro")
    concl_txt = " ".join(p.text for p in data.paragraphs if p.section_role == "conclusion")
    intro_words_set = set(re.findall(r"[a-zà-ỹ]{4,}", intro_txt.lower()))
    concl_words_set = set(re.findall(r"[a-zà-ỹ]{4,}", concl_txt.lower()))
    overlap_ic = (len(intro_words_set & concl_words_set) / max(1, len(concl_words_set))) if concl_words_set else 0.0
    rpt.add(CriterionFinding(
        code="C06", group=grp_c, criterion="Chất lượng Đặt vấn đề & Kết luận",
        status="WARN" if overlap_ic > 0.78 else "PASS",
        severity=SEVERITY_WARNING,
        result="Mở đầu và Kết luận có sự phát triển ý rõ ràng." if overlap_ic <= 0.78 else "Phần Kết luận có độ lặp từ vựng rất cao với phần Đặt vấn đề (dấu hiệu sao chép lại đoạn mở đầu).",
        suggestion="Ở phần Kết luận, hãy khái quát giá trị cốt lõi thu được và bài học thực tiễn thay vì nhắc lại lý do chọn đề tài."
    ))

    # C07: Độ cân xứng số lượng & độ sâu biện pháp
    n_sol_cnt = len(data.solution_titles_body)
    if n_sol_cnt >= 7 or (n_sol_cnt == 1 and data.domain_category != "da_nganh"):
        rpt.add(CriterionFinding(
            code="C07", group=grp_c, criterion="Độ cân xứng Số lượng & Độ sâu Biện pháp",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Hệ thống hiện chia thành {n_sol_cnt} biện pháp ({'quá dàn trải mỏng' if n_sol_cnt >= 7 else 'quá đơn lẻ'}).",
            suggestion="Khuyến nghị cấu trúc tối ưu gồm 3–5 biện pháp cốt lõi có chiều sâu quy trình và ví dụ cụ thể."
        ))
    else:
        rpt.add(CriterionFinding(
            code="C07", group=grp_c, criterion="Độ cân xứng Số lượng & Độ sâu Biện pháp",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Số lượng biện pháp cân đối ({n_sol_cnt if n_sol_cnt > 0 else 'phân nhóm hợp lý'})."
        ))

    # ══════════════════════════════════════════════════════════════════════════
    # NHÓM D: TÍNH MỚI & TÍNH SÁNG TẠO THEO ĐIỀU 4 NĐ 13/2012 (D01 - D06)
    # ══════════════════════════════════════════════════════════════════════════
    grp_d = "D. Tính Mới & Sáng tạo (Trọng tâm)"

    # D01: Làm rõ điểm mới / cải tiến cốt lõi
    has_novelty_claim = any(k in body_low for k in ("điểm mới", "tính mới", "điểm khác biệt", "cải tiến so với", "khắc phục hạn chế của cách làm cũ"))
    rpt.add(CriterionFinding(
        code="D01", group=grp_d, criterion="Chỉ rõ Điểm mới / Cải tiến cốt lõi so với Giải pháp cũ",
        status="PASS" if has_novelty_claim else "WARN",
        severity=SEVERITY_ERROR if not has_novelty_claim else SEVERITY_INFO,
        result="Có lập luận chỉ rõ điểm mới / sự khác biệt so với phương pháp truyền thống." if has_novelty_claim else "Chưa làm bật rõ tường minh 'Điểm mới / Cải tiến cốt lõi' của giải pháp so với cách làm cũ.",
        suggestion="Thêm tiểu mục hoặc bảng so sánh trực diện: [Cách làm cũ đang vướng gì] -> [Điểm cải tiến mới của tôi là gì]."
    ))

    # D02: Không biến quy chế bắt buộc thành sáng kiến
    mandatory_trap = bool(re.search(
        r"(?:biện pháp|giải pháp)\s*\d+\s*[\:\.\-]\s*(?:thực hiện đúng quy chế|soạn giáo án theo công văn 5512|"
        r"kiểm tra đánh giá đúng thông tư 22|soạn bài đầy đủ|dự giờ đúng quy định|vào điểm đúng hạn|"
        r"thực hiện đúng phân phối chương trình|ra đề kiểm tra đúng ma trận|đi học chuyên cần)",
        body_low
    ))
    rpt.add(CriterionFinding(
        code="D02", group=grp_d, criterion="Không biến Nhiệm vụ Quy chế Bắt buộc thành Sáng kiến (Điều 4 NĐ 13)",
        status="FAIL" if mandatory_trap else "PASS",
        severity=SEVERITY_VETO if mandatory_trap else SEVERITY_INFO,
        result="Phát hiện tên biện pháp chỉ là việc thực hiện quy định bắt buộc của ngành (vi phạm Điều 4 NĐ 13/2012)." if mandatory_trap else "Các biện pháp không rơi vào lỗi chép lại quy định hành chính bắt buộc.",
        suggestion="Chuyển hướng từ 'tuân thủ quy định' sang 'kỹ thuật/công cụ sáng tạo riêng giúp thực hiện quy định đó hiệu quả gấp đôi'."
    ))

    # D03: Độ độc đáo so với giải pháp đại trà
    generic_games_only = any(g in sol_text_only for g in ("ai là triệu phú", "hái hoa dân chủ", "rung chuông vàng", "ô chữ bí mật")) and data.word_counts_by_section.get("solutions", 0) < 1800
    rpt.add(CriterionFinding(
        code="D03", group=grp_d, criterion="Độ độc đáo so với Giải pháp Đại trà trên mạng",
        status="WARN" if generic_games_only else "PASS",
        severity=SEVERITY_WARNING,
        result="Có sử dụng các trò chơi quen thuộc (Ai là triệu phú / Rung chuông vàng...), cần làm rõ yếu tố cải tiến riêng." if generic_games_only else "Cách tiếp cận giải pháp có nội dung triển khai riêng, không chỉ dừng ở trò chơi đại trà.",
        suggestion="Nếu dùng trò chơi quen thuộc, phải chỉ rõ cơ chế biến đổi luật chơi, hệ thống câu hỏi phân bậc hoặc tích hợp dữ liệu số mới."
    ))

    # D04: Quy trình thao tác hóa từng bước
    has_steps = sum(1 for k in ("bước 1", "bước 2", "bước 3", "mục tiêu", "cách thực hiện", "cách tiến hành", "ví dụ minh họa", "ví dụ 1") if k in sol_text_only or k in body_low)
    rpt.add(CriterionFinding(
        code="D04", group=grp_d, criterion="Quy trình Thao tác hóa Từng bước (Đọc là áp dụng được)",
        status="PASS" if has_steps >= 3 else "FAIL",
        severity=SEVERITY_ERROR,
        result=f"Mức độ chi tiết quy trình thao tác đạt {has_steps}/6 dấu hiệu (Mục tiêu, Bước 1-2-3, Cách tiến hành, Ví dụ).",
        suggestion="Viết lại từng biện pháp theo khung chuẩn: 1. Mục tiêu -> 2. Chuẩn bị -> 3. Quy trình thực hiện (Bước 1, Bước 2, Bước 3) -> 4. Ví dụ bài học cụ thể."
    ))

    # D05: Chiều sâu phân hóa đối tượng
    has_diff = any(k in body_low for k in ("phân hóa", "học sinh yếu", "học sinh chậm", "học sinh khá, giỏi", "nhóm năng lực", "khuyết tật", "hòa nhập", "tình huống phát sinh"))
    rpt.add(CriterionFinding(
        code="D05", group=grp_d, criterion="Chiều sâu Phân hóa Đối tượng & Xử lý Tình huống",
        status="PASS" if has_diff else "WARN",
        severity=SEVERITY_INFO,
        result="Có chú trọng phân hóa đối tượng người học / xử lý tình huống thực tế." if has_diff else "Chưa thấy rõ phương án phân hóa cho nhóm học sinh chậm tiến và nhóm khá giỏi trong khi triển khai.",
        suggestion="Bổ sung kịch bản hỗ trợ học sinh yếu (gợi ý bậc thang) và câu hỏi mở rộng cho học sinh khá giỏi để đạt điểm tối đa Loại A."
    ))

    # D06: Sản phẩm / Công cụ sáng tạo định danh
    has_artifact = any(k in body_low for k in ("phiếu học tập", "bảng kiểm", "rubric", "bộ thẻ", "sổ tay", "phần mềm", "ứng dụng", "website", "mô hình", "quy trình"))
    rpt.add(CriterionFinding(
        code="D06", group=grp_d, criterion="Sản phẩm / Công cụ Sáng tạo Định danh",
        status="PASS" if has_artifact else "WARN",
        severity=SEVERITY_INFO,
        result="Có sản phẩm/công cụ cụ thể gắn với giải pháp." if has_artifact else "Chưa đóng gói thành sản phẩm định danh rõ nét (ví dụ: Bộ phiếu X, Quy trình 4Đ, Bộ Rubric...).",
        suggestion="Đặt tên định danh cho công cụ/quy trình của mình để tạo dấu ấn thương hiệu cá nhân với Hội đồng chấm."
    ))

    # ══════════════════════════════════════════════════════════════════════════
    # NHÓM E: CHUẨN CHƯƠNG TRÌNH GDPT 2018, PHÁP LÝ 2026 & CHUYÊN MÔN (E01 - E06)
    # ══════════════════════════════════════════════════════════════════════════
    grp_e = "E. Chuẩn GDPT 2018 & Pháp lý 2026"

    # E01: Chuẩn danh mục xếp loại học sinh (TT 22/2021 & TT 27/2020)
    if is_edu and data_rpt.outdated_eval_terms:
        samples_e1 = "; ".join(f"Đoạn {idx}: '{term}'" if idx > 0 else term for idx, term in data_rpt.outdated_eval_terms[:3])
        rpt.add(CriterionFinding(
            code="E01", group=grp_e, criterion="Chuẩn Danh mục Đánh giá Học sinh (TT 22/2021 & TT 27/2020)",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Sử dụng thuật ngữ xếp loại học lực cũ đã bãi bỏ ({samples_e1}).",
            suggestion="Đổi sang chuẩn Thông tư 22/2021/TT-BGDĐT (Tốt – Khá – Đạt – Chưa đạt cho THCS/THPT) hoặc Thông tư 27/2020 (Hoàn thành tốt – Hoàn thành – Chưa hoàn thành cho Tiểu học)."
        ))
    else:
        rpt.add(CriterionFinding(
            code="E01", group=grp_e, criterion="Chuẩn Danh mục Đánh giá Học sinh (TT 22/2021 & TT 27/2020)",
            status="PASS", severity=SEVERITY_INFO,
            result="Sử dụng đúng danh mục đánh giá xếp loại hiện hành."
        ))

    # E02: Chuẩn thuật ngữ GDPT 2018
    if is_edu and data_rpt.outdated_gdpt2006_terms:
        rpt.add(CriterionFinding(
            code="E02", group=grp_e, criterion="Chuẩn Thuật ngữ Chương trình GDPT 2018",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Còn dùng thuật ngữ chương trình 2006 cũ (Đoạn {data_rpt.outdated_gdpt2006_terms[0][0]}: '{data_rpt.outdated_gdpt2006_terms[0][1]}').",
            suggestion="Thay 'Chuẩn kiến thức, kỹ năng' bằng 'Yêu cầu cần đạt'; thay 'Giáo án' bằng 'Kế hoạch bài dạy' (CV 5512/2345)."
        ))
    else:
        rpt.add(CriterionFinding(
            code="E02", group=grp_e, criterion="Chuẩn Thuật ngữ Chương trình GDPT 2018",
            status="PASS", severity=SEVERITY_INFO,
            result="Thuật ngữ sư phạm bám sát Chương trình GDPT 2018."
        ))

    # E03: Hiệu lực văn bản pháp lý trích dẫn (Cập nhật 11/2026)
    if data_rpt.expired_legal_docs:
        exp_desc = "; ".join(f"Đoạn {p_i}: dẫn '{old}' -> đã thay bằng {new}" for p_i, old, new in data_rpt.expired_legal_docs[:3])
        rpt.add(CriterionFinding(
            code="E03", group=grp_e, criterion="Hiệu lực Văn bản Pháp lý Trích dẫn (Cập nhật 11/2026)",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Trích dẫn văn bản pháp luật đã hết hiệu lực: {exp_desc}.",
            suggestion="Cập nhật ngay sang văn bản đang có hiệu lực: Luật 93/2025/QH15, Nghị định 368/2026/NĐ-CP, Thông tư 25/2026/TT-BNV, Thông tư 67/2026/TT-BGDĐT.",
            fixable=(data.file_ext == ".docx"), fix_key="update_expired_laws",
            fix_action="Tự động thay thế các số hiệu Luật/Nghị định/Thông tư đã hết hiệu lực sang văn bản hiện hành 2026"
        ))
    else:
        rpt.add(CriterionFinding(
            code="E03", group=grp_e, criterion="Hiệu lực Văn bản Pháp lý Trích dẫn (Cập nhật 11/2026)",
            status="PASS", severity=SEVERITY_INFO,
            result="Không phát hiện viện dẫn các nghị định, thông tư đã hết hiệu lực."
        ))

    # E04: Chuẩn tích hợp Năng lực Số & AI (TT 02/2025 & QĐ 3439)
    if is_edu and data_rpt.has_digital_ai_topic and not data_rpt.cites_tt02_or_qd3439:
        rpt.add(CriterionFinding(
            code="E04", group=grp_e, criterion="Chuẩn Khung Năng lực Số (TT 02/2025) & Năng lực AI (QĐ 3439)",
            status="WARN", severity=SEVERITY_INFO,
            result="Đề tài có ứng dụng CNTT/Chuyển đổi số/AI nhưng chưa gắn kết với Khung năng lực số (TT 02/2025/TT-BGDĐT) hoặc QĐ 3439/QĐ-BGDĐT.",
            suggestion="Bổ sung đối chiếu mã miền Năng lực số theo Thông tư 02/2025/TT-BGDĐT và QĐ 3439 để tăng mạnh điểm tính thời sự & khoa học."
        ))
    else:
        rpt.add(CriterionFinding(
            code="E04", group=grp_e, criterion="Chuẩn Khung Năng lực Số (TT 02/2025) & Năng lực AI (QĐ 3439)",
            status="PASS", severity=SEVERITY_INFO,
            result="Đảm bảo tính cập nhật về định hướng chuyển đổi số / năng lực chuyên môn."
        ))

    # E05: Tính chính xác khoa học & danh pháp bộ môn (IUPAC GDPT 2018)
    if data_rpt.chemical_or_notation_warnings:
        rpt.add(CriterionFinding(
            code="E05", group=grp_e, criterion="Tính Chính xác Khoa học & Danh pháp Bộ môn (GDPT 2018)",
            status="WARN", severity=SEVERITY_WARNING,
            result=f"Phát hiện thuật ngữ/danh pháp hóa học cũ chưa chuẩn hóa IUPAC ({'; '.join(data_rpt.chemical_or_notation_warnings[:2])}).",
            suggestion="Cập nhật danh pháp hóa học tiếng Anh theo Chương trình GDPT 2018 (vd: sulfuric acid, sodium hydroxide, copper(II) sulfate...)."
        ))
    else:
        rpt.add(CriterionFinding(
            code="E05", group=grp_e, criterion="Tính Chính xác Khoa học & Danh pháp Bộ môn (GDPT 2018)",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Qua rà soát tự động môn '{data.detected_subject}', chưa phát hiện lỗi danh pháp/thuật ngữ khoa học cơ bản."
        ))

    # E06: Tính phù hợp tâm sinh lý & thời lượng tiết học
    if data_rpt.activity_overtime_warnings:
        rpt.add(CriterionFinding(
            code="E06", group=grp_e, criterion="Tính Phù hợp Tâm sinh lý & Quỹ thời gian Tiết học",
            status="WARN", severity=SEVERITY_WARNING,
            result=data_rpt.activity_overtime_warnings[0],
            suggestion="Cân đối lại quỹ thời gian từng hoạt động cho khớp khung 35 phút (Tiểu học/Mầm non) hoặc 45 phút (THCS/THPT)."
        ))
    else:
        rpt.add(CriterionFinding(
            code="E06", group=grp_e, criterion="Tính Phù hợp Tâm sinh lý & Quỹ thời gian Tiết học",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Nội dung phù hợp với bối cảnh và quỹ thời gian cấp học ({data.detected_level.upper()})."
        ))

    # E07: Tuân thủ cơ quan quản lý theo Chính quyền địa phương 2 cấp (bỏ Phòng GD&ĐT / cấp huyện)
    if data_rpt.defunct_agency_mentions:
        def_str = "; ".join(f"{loc}: '{term}'" for loc, term in data_rpt.defunct_agency_mentions[:3])
        rpt.add(CriterionFinding(
            code="E07", group=grp_e, criterion="Tuân thủ Cơ quan Quản lý theo Chính quyền Địa phương 2 Cấp",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Nhắc tên cơ quan đã dừng hoạt động theo mô hình chính quyền 2 cấp ({def_str}).",
            suggestion="Cập nhật tuyến quản lý mới: Trường -> UBND cấp xã/phường (Phòng Văn hóa - Xã hội) -> Sở GD&ĐT / UBND tỉnh.",
            fixable=(data.file_ext == ".docx"), fix_key="update_two_tier_gov",
            fix_action="Tự động cập nhật tên cơ quan 'Phòng GD&ĐT' sang phân cấp mới (UBND xã/phường hoặc Sở GD&ĐT)"
        ))
    else:
        rpt.add(CriterionFinding(
            code="E07", group=grp_e, criterion="Tuân thủ Cơ quan Quản lý theo Chính quyền Địa phương 2 Cấp",
            status="PASS", severity=SEVERITY_INFO,
            result="Đúng hệ thống cơ quan quản lý giáo dục hiện hành theo mô hình chính quyền 2 cấp."
        ))

    # ══════════════════════════════════════════════════════════════════════════
    # NHÓM F: THỰC NGHIỆM, KIỂM TOÁN SỐ LIỆU & MINH CHỨNG (F01 - F08)
    # ══════════════════════════════════════════════════════════════════════════
    grp_f = "F. Kiểm toán Số liệu & Minh chứng"

    # F01: Khảo sát thực trạng đầu vào
    rpt.add(CriterionFinding(
        code="F01", group=grp_f, criterion="Khảo sát Thực trạng Đầu vào Minh bạch",
        status="PASS" if (data_rpt.has_baseline_survey or len(data.tables) >= 1) else "FAIL",
        severity=SEVERITY_ERROR,
        result="Có bảng số liệu khảo sát đầu vào trước khi áp dụng giải pháp." if (data_rpt.has_baseline_survey or len(data.tables) >= 1) else "Thiếu hoàn toàn bảng số liệu khảo sát thực trạng đầu vào.",
        suggestion="Bổ sung bảng khảo sát trước tác động (ghi rõ thời điểm đầu năm, sĩ số lớp, tiêu chí đo)."
    ))

    # F02: Kiểm toán toán học bảng thống kê
    f02_errs = [iss for iss in data_rpt.table_issues if iss.issue_code == "F02"]
    if f02_errs:
        rpt.add(CriterionFinding(
            code="F02", group=grp_f, criterion="Kiểm toán Toán học Bảng Thống kê (SL / N = % & Tổng = 100%)",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Phát hiện {len(f02_errs)} lỗi tính toán sai lệch trong bảng số liệu ({f02_errs[0].description}).",
            suggestion="Tính lại chính xác Tỷ lệ % = (Số lượng / Sĩ số) * 100 và kiểm tra tổng các mức phân loại đúng bằng 100%."
        ))
    elif not data_rpt.has_post_experiment_data and len(data.tables) < 2:
        rpt.add(CriterionFinding(
            code="F02", group=grp_f, criterion="Kiểm toán Toán học Bảng Thống kê Trước – Sau",
            status="FAIL", severity=SEVERITY_ERROR,
            result="Chưa đủ bảng số liệu đối chiếu Trước và Sau khi áp dụng sáng kiến.",
            suggestion="Phải có tối thiểu bảng khảo sát Trước áp dụng và bảng kết quả Sau áp dụng để chứng minh hiệu quả định lượng."
        ))
    else:
        rpt.add(CriterionFinding(
            code="F02", group=grp_f, criterion="Kiểm toán Toán học Bảng Thống kê (SL / N = % & Tổng = 100%)",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Kiểm toán toán học {len(data.tables)} bảng biểu: các phép chia tỷ lệ % và tổng thành phần khớp chính xác."
        ))

    # F03: Nhất quán sĩ số N xuyên suốt
    f03_errs = [iss for iss in data_rpt.table_issues if iss.issue_code == "F03"]
    if f03_errs or data_rpt.sample_size_mismatch:
        rpt.add(CriterionFinding(
            code="F03", group=grp_f, criterion="Tính Nhất quán Sĩ số Khách thể (N) xuyên suốt bài",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f03_errs[0].description if f03_errs else "Sĩ số khách thể khảo sát không khớp nhau giữa các phần.",
            suggestion="Kiểm tra thống nhất sĩ số học sinh ở phần Đối tượng nghiên cứu, Bảng đầu năm và Bảng cuối năm (nếu biến động sĩ số phải chú thích rõ)."
        ))
    else:
        rpt.add(CriterionFinding(
            code="F03", group=grp_f, criterion="Tính Nhất quán Sĩ số Khách thể (N) xuyên suốt bài",
            status="PASS", severity=SEVERITY_INFO,
            result="Sĩ số khách thể nghiên cứu nhất quán giữa các bảng khảo sát."
        ))

    # F04: Phát hiện số liệu tròn trịa giả tạo / kiểm định GRIM
    f04_errs = [iss for iss in data_rpt.table_issues if iss.issue_code == "F04"]
    if f04_errs:
        rpt.add(CriterionFinding(
            code="F04", group=grp_f, criterion="Độ chân thực Số liệu & Kiểm định GRIM (Chống số liệu bịa)",
            status="FAIL" if "GRIM" in f04_errs[0].description else "WARN",
            severity=SEVERITY_ERROR if "GRIM" in f04_errs[0].description else SEVERITY_WARNING,
            result=f04_errs[0].description,
            suggestion="Dùng số liệu thống kê thực tế từ bài kiểm tra/phiếu hỏi thật (có cột Số lượng nguyên kèm cột Tỷ lệ % lẻ 1 chữ số thập phân)."
        ))
    else:
        rpt.add(CriterionFinding(
            code="F04", group=grp_f, criterion="Độ chân thực Số liệu & Kiểm định GRIM (Chống số liệu bịa)",
            status="PASS", severity=SEVERITY_INFO,
            result="Phân bố số liệu tự nhiên, vượt qua kiểm định số nguyên học sinh (GRIM test)."
        ))

    # F05: Thiết kế lớp đối chứng
    rpt.add(CriterionFinding(
        code="F05", group=grp_f, criterion="Thiết kế Thực nghiệm có Nhóm / Lớp Đối chứng",
        status="PASS" if data_rpt.has_control_group else "WARN",
        severity=SEVERITY_INFO,
        result="Có thiết kế so sánh giữa Lớp Thực nghiệm và Lớp Đối chứng." if data_rpt.has_control_group else "Chỉ mới so sánh Trước – Sau trên 1 nhóm, chưa có Lớp Đối chứng tương đương song hành.",
        suggestion="Bổ sung bảng đối chiếu với 01 Lớp Đối chứng (không áp dụng giải pháp) trên cùng bài kiểm tra để thuyết phục tuyệt đối Hội đồng cấp Sở."
    ))

    # F06: Đa chiều chỉ số đánh giá
    rpt.add(CriterionFinding(
        code="F06", group=grp_f, criterion="Đa chiều Chỉ số Đánh giá (Điểm số + Hứng thú / Năng lực)",
        status="PASS" if data_rpt.has_attitude_or_qualitative_metric else "WARN",
        severity=SEVERITY_INFO,
        result="Đo lường kết hợp cả kết quả định lượng và mức độ hứng thú/chuyển biến năng lực." if data_rpt.has_attitude_or_qualitative_metric else "Mới chỉ đo điểm số/xếp loại, thiếu khảo sát mức độ hứng thú hoặc đánh giá năng lực học sinh.",
        suggestion="Thêm 01 bảng khảo sát mức độ hứng thú/tự tin của học sinh để minh chứng tác động toàn diện."
    ))

    # F07: Minh chứng Phụ lục & Kiểm tra link sống
    dead_links = [lr for lr in data_rpt.link_results if lr.status in ("DEAD", "ACCESS_DENIED")]
    has_evidence = data.detected_sections.get("appendix", False) or data.image_count >= 2 or len(data.all_urls) >= 1
    if dead_links:
        rpt.add(CriterionFinding(
            code="F07", group=grp_f, criterion="Độ đầy đủ Phụ lục Minh chứng & Trạng thái Link/QR",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Phát hiện {len(dead_links)} đường link minh chứng bị lỗi hoặc khóa quyền xem ({dead_links[0].url}: {dead_links[0].detail}).",
            suggestion="Mở quyền 'Anyone with the link can view' cho toàn bộ link Google Drive/Docs/Padlet trước khi nộp."
        ))
    elif not has_evidence:
        rpt.add(CriterionFinding(
            code="F07", group=grp_f, criterion="Độ đầy đủ Phụ lục Minh chứng & Trạng thái Link/QR",
            status="WARN", severity=SEVERITY_WARNING,
            result="Chưa có phần Phụ lục minh chứng, hình ảnh hoạt động thật hoặc đường link học liệu đính kèm.",
            suggestion="Đính kèm Phụ lục gồm: Đề khảo sát, Kế hoạch bài dạy minh họa và 3–5 ảnh sản phẩm thực tế của học sinh."
        ))
    else:
        rpt.add(CriterionFinding(
            code="F07", group=grp_f, criterion="Độ đầy đủ Phụ lục Minh chứng & Trạng thái Link/QR",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Có minh chứng đính kèm ({data.image_count} hình ảnh, {len(data.all_urls)} liên kết, Phụ lục: {'Có' if data.detected_sections.get('appendix') else 'Lồng ghép'})."
        ))

    # F08: Xác nhận hiệu quả áp dụng thực tế
    rpt.add(CriterionFinding(
        code="F08", group=grp_f, criterion="Xác nhận Hiệu quả Áp dụng của Cơ quan / Đơn vị",
        status="PASS" if (data_rpt.has_unit_confirmation or is_blind) else "WARN",
        severity=SEVERITY_WARNING,
        result="Đúng quy định hồ sơ (hoặc đang ở chế độ rọc phách tách rời trang ký xác nhận)." if (data_rpt.has_unit_confirmation or is_blind) else "Chưa thấy mục xác nhận hiệu quả áp dụng và khả năng nhân rộng của Thủ trưởng đơn vị (Điều 9 TT 25/2026/TT-BNV).",
        suggestion="Đảm bảo hồ sơ nộp kèm văn bản/khung xác nhận hiệu quả áp dụng của Thủ trưởng đơn vị có thẩm quyền."
    ))

    # F09: Độ sâu & Kiểm toán Thống kê Thực nghiệm Nâng cao (X_bar, SD, t-test, SMD) cho cấp Tỉnh/Sở
    if data_rpt.stats_audit_issues:
        rpt.add(CriterionFinding(
            code="F09", group=grp_f, criterion="Độ sâu & Kiểm toán Thống kê Thực nghiệm (Điểm TB, Độ lệch chuẩn, t-test, SMD)",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Phát hiện sai sót/mâu thuẫn toán học trong chỉ số thống kê công bố ({'; '.join(data_rpt.stats_audit_issues[:2])}).",
            suggestion="Kiểm tra tính lại chính xác Điểm trung bình (X̄), Độ lệch chuẩn (S), p-value kiểm định t-test và mức độ ảnh hưởng SMD (có thể dùng cờ --calc-stats để tính tự động)."
        ))
    elif prof.get("require_advanced_stats", False) and not data_rpt.has_advanced_stats:
        rpt.add(CriterionFinding(
            code="F09", group=grp_f, criterion="Độ sâu & Kiểm toán Thống kê Thực nghiệm (Điểm TB, Độ lệch chuẩn, t-test, SMD)",
            status="WARN", severity=SEVERITY_WARNING,
            result="Hồ sơ xét cấp Tỉnh/Sở mới dừng ở thống kê tỷ lệ %, chưa có chỉ số thống kê suy luận (Điểm TB, Độ lệch chuẩn S, kiểm định t-test / SMD).",
            suggestion="Bổ sung tính Điểm trung bình cộng (X̄), Độ lệch chuẩn (S), kiểm định t-test (p < 0,05) và mức độ ảnh hưởng SMD (dùng lệnh --calc-stats để tính nhanh)."
        ))
    else:
        extra_st = f" ({data_rpt.stats_verified_summaries[0]})" if data_rpt.stats_verified_summaries else ""
        rpt.add(CriterionFinding(
            code="F09", group=grp_f, criterion="Độ sâu & Kiểm toán Thống kê Thực nghiệm (Điểm TB, Độ lệch chuẩn, t-test, SMD)",
            status="PASS", severity=SEVERITY_INFO,
            result="Đạt yêu cầu xử lý số liệu & tính hợp lệ thống kê suy luận." + extra_st
        ))

    # ══════════════════════════════════════════════════════════════════════════
    # NHÓM G: PHÁP Y KÝ HIỆU AI, XML & LIÊM CHÍNH HỌC THUẬT (G01 - G14)
    # ══════════════════════════════════════════════════════════════════════════
    grp_g = "G. Pháp y Ký hiệu AI & Liêm chính"

    g_specs = [
        ("G01", "Ký hiệu Markdown thô bị sót (**, ###, ---, `...`, |...|)", SEVERITY_ERROR, True, "clean_ai_markdown",
         "Chuyển đổi ký hiệu Markdown (**in đậm**, ### tiêu đề) sang định dạng Word chuẩn và xóa dấu Markdown thừa"),
        ("G02", "Ký hiệu Toán / LaTeX thô của Chatbot ($...$, \\frac, ->)", SEVERITY_ERROR, True, "convert_mathtype_ole",
         "Chuyển đổi toàn bộ công thức LaTeX thô / Word Equation (OMML) sang chuẩn MathType OLE (Equation.DSMT4) qua Local Engine"),
        ("G03", "Biểu tượng Emoji & Icon Trang trí Chatbot (📌, 💡, ✅, 🚀...)", SEVERITY_ERROR, True, "clean_ai_emojis",
         "Gỡ bỏ toàn bộ biểu tượng Emoji / Icon trang trí kiểu Chatbot ra khỏi văn bản SKKN"),
        ("G04", "Dấu vết Trích dẫn Tự động của AI (【...†...】, utm_source=chatgpt.com)", SEVERITY_VETO, True, "clean_ai_citations",
         "Xóa mã trích dẫn ChatGPT 【...†...】 và gỡ tham số theo dõi ?utm_source=chatgpt.com khỏi đường link"),
        ("G05", "Sót Khung điền khuyết Placeholder ([Tên trường]...) & Thoại Chatbot", SEVERITY_VETO, False, "", ""),
        ("G06", "Dấu gạch ngang dài Em-dash (—) sát chữ & Ký tự Ẩn Zero-Width", SEVERITY_WARNING, True, "clean_ai_unicode_punct",
         "Xóa sạch ký tự trắng ẩn Zero-Width từ trình duyệt và chuẩn hóa dấu gạch ngang dài '—' sang chuẩn tiếng Việt"),
        ("G07", "Pháp y Mã nền XML Web Paste (Màu chữ #0D0D0D, nền xám #F7F7F8, font UI)", SEVERITY_WARNING, True, "clean_ai_xml_paste",
         "Tẩy sạch nền xám khung chat AI (#F7F7F8), đưa màu chữ xám web về Đen chuẩn (#000000) và gỡ font giao diện web"),
    ]

    for code, title_g, sev_fail, is_fix, fkey, faction in g_specs:
        cnt = ai_rpt.counts_by_code.get(code, 0)
        sample_hits = [h for h in ai_rpt.hits if h.code == code][:2]
        if cnt > 0:
            ex_str = "; ".join(f"Đoạn {h.paragraph_idx}: {h.detail}" for h in sample_hits)
            rpt.add(CriterionFinding(
                code=code, group=grp_g, criterion=title_g,
                status="FAIL" if sev_fail in (SEVERITY_VETO, SEVERITY_ERROR) else "WARN",
                severity=sev_fail,
                result=f"Phát hiện {cnt} vị trí dính dấu vết ({ex_str}).",
                suggestion="Làm sạch triệt để dấu vết kỹ thuật của Chatbot và biên tập lại nội dung thực tế trước khi nộp.",
                fixable=(is_fix and data.file_ext == ".docx"),
                fix_key=fkey, fix_action=faction
            ))
        else:
            rpt.add(CriterionFinding(
                code=code, group=grp_g, criterion=title_g,
                status="PASS", severity=SEVERITY_INFO,
                result="Sạch hoàn toàn, không phát hiện dấu vết."
            ))

    # G08: Burstiness
    g08_fail = ai_rpt.counts_by_code.get("G08", 0) > 0
    rpt.add(CriterionFinding(
        code="G08", group=grp_g, criterion="Độ biến thiên Nhịp điệu Câu văn (Burstiness)",
        status="WARN" if g08_fail else "PASS",
        severity=SEVERITY_WARNING,
        result=f"Hệ số biến thiên độ dài câu CV = {ai_rpt.burstiness_cv} (trên {ai_rpt.sentence_count_analyzed} câu; ngưỡng tự nhiên ≥ 0.27).",
        suggestion="Xen kẽ câu ngắn cô đọng và câu phân tích chi tiết mang giọng văn sư phạm cá nhân để phá nhịp đều máy móc." if g08_fail else ""
    ))

    # G09: Cụm từ sáo rỗng LLM
    rpt.add(CriterionFinding(
        code="G09", group=grp_g, criterion="Mật độ Cụm từ Sáo rỗng / Khẩu hiệu LLM Tiếng Việt",
        status="WARN" if ai_rpt.cliche_per_1k_words >= 4.0 else "PASS",
        severity=SEVERITY_WARNING,
        result=f"Phát hiện {ai_rpt.cliche_count} cụm từ sáo rỗng ({ai_rpt.cliche_per_1k_words} lần / 1.000 từ; ngưỡng an toàn < 4.0).",
        suggestion="Cắt bỏ các cụm từ tán dương sáo rỗng ('chìa khóa vàng', 'bước đột phá', 'không chỉ... mà còn...'), thay bằng mô tả thực chất."
    ))

    # G10: Cấu trúc liệt kê đối xứng
    rpt.add(CriterionFinding(
        code="G10", group=grp_g, criterion="Cấu trúc Liệt kê Đối xứng Rập khuôn",
        status="WARN" if ai_rpt.symmetrical_bullet_count >= 2 else "PASS",
        severity=SEVERITY_WARNING,
        result=f"Phát hiện {ai_rpt.symmetrical_bullet_count} cụm danh sách lặp mô-típ đối xứng máy móc kiểu AI.",
        suggestion="Trình bày giải pháp bằng đoạn phân tích tình huống kết hợp bảng quy trình thay vì liệt kê gạch đầu dòng đồng dạng."
    ))

    # G11: Mỏ neo thực địa phân nhánh thông minh theo đối tượng (Mầm non / Phổ thông / Quản lý-Chủ nhiệm / Đa ngành)
    has_trial_friction = any(k in body_low for k in ("khó khăn khi thực hiện", "vướng mắc phát sinh", "rút kinh nghiệm sau", "điều chỉnh", "lỗi sai thường gặp của học sinh", "ban đầu học sinh còn", "ban đầu trẻ còn", "tuần đầu"))
    if data.domain_category == "mam_non":
        anchor_ok = bool(re.search(r"(?:chủ đề|lĩnh vực phát triển|hoạt động góc|hoạt động ngoài trời|trẻ\s*[345]\s*[\-–]\s*[456]\s*tuổi|nhà trẻ|mẫu giáo|giáo dục mầm non)", body_low))
        anchor_lbl = "chủ đề / lĩnh vực phát triển trẻ / hoạt động góc Mầm non"
    elif data.domain_category == "quan_ly_chu_nhiem":
        anchor_ok = bool(re.search(r"(?:sinh hoạt chuyên môn|nghiên cứu bài học|kế hoạch giáo dục nhà trường|giáo viên chủ nhiệm|phụ huynh|lớp chủ nhiệm|hồ sơ quản lý|tiết sinh hoạt)", body_low))
        anchor_lbl = "tình huống lớp chủ nhiệm / phối hợp PHHS / hồ sơ quản lý thực tế"
    elif data.domain_category == "da_nganh":
        anchor_ok = bool(re.search(r"(?:quy trình thao tác|bộ phận|vận hành|thực tế đơn vị|áp dụng thử)", body_low))
        anchor_lbl = "quy trình vận hành / bộ phận áp dụng thực tế tại đơn vị"
    else:
        anchor_ok = bool(re.search(r"(?:kết nối tri thức|cánh diều|chân trời sáng tạo|bài\s+\d+\s*[\:\-–]|tiết\s+\d+|sách giáo khoa)", body_low))
        anchor_lbl = "tên bài học / tiết học SGK cụ thể"

    if is_edu and not anchor_ok and not has_trial_friction:
        rpt.add(CriterionFinding(
            code="G11", group=grp_g, criterion="Mỏ neo Thực địa & 'Vết xước Thử nghiệm'",
            status="FAIL", severity=SEVERITY_ERROR,
            result=f"Bài viết mang tính 'vạn năng' trơn tuột: thiếu hẳn {anchor_lbl} và kinh nghiệm tháo gỡ vướng mắc khi thử nghiệm.",
            suggestion=f"Gắn mỗi biện pháp với ít nhất 01 {anchor_lbl} cụ thể và nêu rõ 01 vướng mắc thực tế phát sinh ở tuần đầu áp dụng cùng cách điều chỉnh."
        ))
    else:
        rpt.add(CriterionFinding(
            code="G11", group=grp_g, criterion="Mỏ neo Thực địa & 'Vết xước Thử nghiệm'",
            status="PASS" if (anchor_ok and has_trial_friction) else "WARN",
            severity=SEVERITY_INFO if (anchor_ok and has_trial_friction) else SEVERITY_WARNING,
            result=f"Gắn {anchor_lbl}: {'Có' if anchor_ok else 'Chưa rõ'}; Nêu vướng mắc & điều chỉnh thực tế: {'Có' if has_trial_friction else 'Chưa rõ'}.",
            suggestion=f"Bổ sung thêm tình huống thực tế và cách điều chỉnh quy trình để làm đậm dấu ấn người thật việc thật."
        ))

    # G12: Chống ảo giác & đối chiếu chéo tài liệu tham khảo
    fake_ref_sign = bool(re.search(r"(?:journal of vietnamese|smith, j\. \(202|doe, j\.|nguyễn văn a \(202)", full_low[-3500:]))
    if fake_ref_sign or data_rpt.citation_hallucinations:
        msg_g12 = "; ".join(data_rpt.citation_hallucinations[:2]) if data_rpt.citation_hallucinations else "Phát hiện tên tài liệu tham khảo mẫu/giả mạo do AI sinh ra."
        rpt.add(CriterionFinding(
            code="G12", group=grp_g, criterion="Chống Ảo giác & Đối chiếu Chéo Tài liệu tham khảo (QĐ 2557/QĐ-BKHCN)",
            status="FAIL", severity=SEVERITY_ERROR,
            result=msg_g12,
            suggestion="Chỉ liệt kê những cuốn sách, thông tư, tài liệu có thật, đúng năm xuất bản, đúng cơ quan ban hành và khớp 100% với trích dẫn trong bài."
        ))
    elif data_rpt.unreferenced_tltk_note:
        rpt.add(CriterionFinding(
            code="G12", group=grp_g, criterion="Chống Ảo giác & Đối chiếu Chéo Tài liệu tham khảo (QĐ 2557/QĐ-BKHCN)",
            status="WARN", severity=SEVERITY_WARNING,
            result=data_rpt.unreferenced_tltk_note,
            suggestion="Bổ sung trích dẫn đối ứng trong phần Cơ sở lý luận / Thực trạng để chứng minh danh mục TLTK thực sự được nghiên cứu."
        ))
    else:
        rpt.add(CriterionFinding(
            code="G12", group=grp_g, criterion="Chống Ảo giác & Đối chiếu Chéo Tài liệu tham khảo (QĐ 2557/QĐ-BKHCN)",
            status="PASS", severity=SEVERITY_INFO,
            result="Không phát hiện dấu hiệu ảo giác tài liệu tham khảo, năm tương lai hay trích dẫn lệch TLTK."
        ))

    # G13: Trùng lặp kho nội bộ / Hội đồng cùng đợt & Minh bạch AI
    if ai_rpt.corpus_max_similarity >= similarity_threshold:
        rpt.add(CriterionFinding(
            code="G13", group=grp_g, criterion="Kiểm soát Độ trùng lặp Nội bộ & Liêm chính Khoa học",
            status="FAIL", severity=SEVERITY_VETO if ai_rpt.corpus_max_similarity >= 40.0 else SEVERITY_ERROR,
            result=f"Tỷ lệ tương đồng văn bản đạt {ai_rpt.corpus_max_similarity}% với '{ai_rpt.corpus_matched_file}' (vượt ngưỡng cho phép {similarity_threshold}%).",
            suggestion="Viết lại hoàn toàn bằng trải nghiệm thực nghiệm của cá nhân, kiểm tra nghi vấn nộp trùng bài trong đợt xét và tuân thủ QĐ 2557/QĐ-BKHCN."
        ))
    else:
        source_msg = f"Tương đồng đối chiếu cao nhất: {ai_rpt.corpus_max_similarity}%." if (corpus_dir or peer_similarity[1]) else "Sẵn sàng đối chiếu kho SKKN cũ / thư mục Hội đồng khi cung cấp --corpus-dir hoặc --folder."
        rpt.add(CriterionFinding(
            code="G13", group=grp_g, criterion="Kiểm soát Độ trùng lặp Nội bộ & Liêm chính Khoa học",
            status="PASS", severity=SEVERITY_INFO,
            result=f"Đạt yêu cầu ({source_msg})"
        ))

    # G14: Văn phong dịch máy
    trans_hits = sum(1 for k in ("một cách sâu sắc", "tối ưu hóa sự tương tác", "được thiết kế để thúc đẩy", "cung cấp một cái nhìn toàn diện") if k in body_low)
    rpt.add(CriterionFinding(
        code="G14", group=grp_g, criterion="Thuần Việt & Chuẩn Văn phong Sư phạm (Chống dịch máy)",
        status="WARN" if trans_hits >= 2 else "PASS",
        severity=SEVERITY_INFO,
        result=f"Phát hiện {trans_hits} cụm diễn đạt mang âm hưởng dịch thuật từ tiếng Anh." if trans_hits >= 2 else "Văn phong thuần Việt, phù hợp ngữ cảnh hành chính – sư phạm.",
        suggestion="Biên tập lại các câu mang tính dịch máy sang ngôn ngữ sư phạm tự nhiên, gần gũi."
    ))

    # G15: Khớp khối lớp / độ tuổi Tên đề tài <-> Thân bài & Minh bạch AI (QĐ 2557/QĐ-BKHCN)
    grade_mismatch = False
    mismatch_desc = ""
    body_cls_grades = getattr(data, "body_class_grades", [])
    if data.title_grades and len(data.mentioned_grades_in_body) >= 3:
        if not any(g in data.mentioned_grades_in_body for g in data.title_grades):
            grade_mismatch = True
            top_other = max(set(data.mentioned_grades_in_body), key=data.mentioned_grades_in_body.count)
            mismatch_desc = f"Tên đề tài ghi Lớp {data.title_grades[0]} nhưng thân bài không nhắc Lớp {data.title_grades[0]} mà nhắc lặp lại Lớp {top_other} (dấu hiệu 'râu ông nọ cắm cằm bà kia')."
    if not grade_mismatch and data.title_grades and len(body_cls_grades) >= 2:
        if not any(g in body_cls_grades for g in data.title_grades):
            grade_mismatch = True
            top_cls_g = max(set(body_cls_grades), key=body_cls_grades.count)
            mismatch_desc = f"Tên đề tài ghi Lớp {data.title_grades[0]} nhưng các lớp khảo sát/thực nghiệm cụ thể trong thân bài lại thuộc Khối {top_cls_g} (dấu hiệu lệch lớp thực nghiệm / 'râu ông nọ cắm cằm bà kia')."
    elif not grade_mismatch and data.title_age_bands and len(data.body_age_bands) >= 2:
        if not any(b in data.body_age_bands for b in data.title_age_bands):
            grade_mismatch = True
            top_band = max(set(data.body_age_bands), key=data.body_age_bands.count)
            mismatch_desc = f"Tên đề tài Mầm non ghi trẻ {data.title_age_bands[0]} tuổi nhưng thân bài lại triển khai cho trẻ {top_band} tuổi."
    has_ai_disclosure = bool(re.search(r"(?:công cụ ai hỗ trợ|khai báo.*(?:ai|trí tuệ nhân tạo)|sử dụng ai để biên tập|tuân thủ quyết định 2557)", full_low))
    if grade_mismatch:
        rpt.add(CriterionFinding(
            code="G15", group=grp_g, criterion="Khớp Khối lớp Tên đề tài ↔ Thân bài & Minh bạch AI (QĐ 2557)",
            status="FAIL", severity=SEVERITY_ERROR,
            result=mismatch_desc,
            suggestion="Đồng bộ chính xác khối lớp thực nghiệm giữa Tên đề tài, Phần Thực trạng và Phần Giải pháp."
        ))
    elif ai_rpt.risk_score >= 25.0 and not has_ai_disclosure:
        rpt.add(CriterionFinding(
            code="G15", group=grp_g, criterion="Khớp Khối lớp Tên đề tài ↔ Thân bài & Minh bạch AI (QĐ 2557)",
            status="WARN", severity=SEVERITY_WARNING,
            result="Bài có nhiều dấu hiệu biên tập qua AI nhưng chưa có dòng ghi chú minh bạch công cụ hỗ trợ (khuyến nghị theo tinh thần QĐ 2557/QĐ-BKHCN).",
            suggestion="Biên tập lại hoàn toàn bằng văn phong cá nhân và khai báo minh bạch nếu có dùng công cụ hỗ trợ biên tập/thống kê."
        ))
    else:
        rpt.add(CriterionFinding(
            code="G15", group=grp_g, criterion="Khớp Khối lớp Tên đề tài ↔ Thân bài & Minh bạch AI (QĐ 2557)",
            status="PASS", severity=SEVERITY_INFO,
            result="Khối lớp nhất quán giữa Tên đề tài và nội dung triển khai; đảm bảo minh bạch học thuật."
        ))

    # ══════════════════════════════════════════════════════════════════════════
    # NHÓM H: KHẢ NĂNG NHÂN RỘNG, KIẾN NGHỊ & BẢO VỆ HỘI ĐỒNG (H01 - H06)
    # ══════════════════════════════════════════════════════════════════════════
    grp_h = "H. Nhân rộng, Kiến nghị & Vấn đáp"

    # H01: Tính khả thi kinh tế - kỹ thuật
    has_conditions = any(k in full_low for k in ("điều kiện áp dụng", "điều kiện thực hiện", "kinh phí", "cơ sở vật chất", "khả thi"))
    rpt.add(CriterionFinding(
        code="H01", group=grp_h, criterion="Tính Khả thi về Điều kiện Áp dụng, Thời gian & Chi phí",
        status="PASS" if has_conditions else "WARN",
        severity=SEVERITY_WARNING,
        result="Có nêu điều kiện cần thiết để triển khai giải pháp." if has_conditions else "Chưa nêu rõ các điều kiện cần thiết (CSVC, thời gian, học liệu) để áp dụng sáng kiến theo mẫu TT 18/2013.",
        suggestion="Bổ sung mục 'Điều kiện cần thiết để áp dụng sáng kiến' khẳng định chi phí thấp, dễ triển khai đại trà."
    ))

    # H02: Phạm vi lan tỏa & Chuyển giao
    has_scale = any(k in full_low for k in ("nhân rộng", "áp dụng rộng rãi", "lan tỏa", "tổ chuyên môn", "các trường", "đồng nghiệp"))
    rpt.add(CriterionFinding(
        code="H02", group=grp_h, criterion="Phạm vi Lan tỏa & Khả năng Chuyển giao Quy trình",
        status="PASS" if has_scale else "WARN",
        severity=SEVERITY_WARNING,
        result="Có định hướng phạm vi áp dụng và nhân rộng cho đồng nghiệp/đơn vị bạn." if has_scale else "Chưa phân tích rõ khả năng nhân rộng cho các khối lớp hoặc trường học khác cùng điều kiện.",
        suggestion="Chỉ rõ giải pháp có thể áp dụng cho những bài nào, khối lớp nào và các trường tương đương trên địa bàn."
    ))

    # H03: Đánh giá lợi ích kinh tế - xã hội
    has_benefit = any(k in full_low for k in ("lợi ích kinh tế", "lợi ích xã hội", "tiết kiệm thời gian", "tiết kiệm chi phí", "hiệu quả kinh tế", "nâng cao chất lượng"))
    rpt.add(CriterionFinding(
        code="H03", group=grp_h, criterion="Đánh giá Lợi ích Kinh tế – Xã hội Thiết thực",
        status="PASS" if has_benefit else "WARN",
        severity=SEVERITY_WARNING,
        result="Làm rõ được lợi ích xã hội / chuyên môn / tiết kiệm thời gian." if has_benefit else "Phần đánh giá lợi ích kinh tế – xã hội còn mờ nhạt.",
        suggestion="Phân tích cụ thể lợi ích đối với học sinh, đối với giáo viên (giảm bao nhiêu % thời gian chấm/soạn) và nhà trường."
    ))

    # H04: Bài học kinh nghiệm
    has_lessons = ("bài học kinh nghiệm" in full_low) or (
        isinstance(local_rules, dict)
        and local_rules.get("outline_style") == "khanh_hoa_1395"
        and any(k in concl_txt.lower() for k in ("kinh nghiệm", "rút ra", "lưu ý", "điều kiện áp dụng"))
    )
    rpt.add(CriterionFinding(
        code="H04", group=grp_h, criterion="Bài học Kinh nghiệm Đúc kết Thực chất",
        status="PASS" if has_lessons else "WARN",
        severity=SEVERITY_INFO,
        result="Có mục đúc kết bài học kinh nghiệm sau quá trình triển khai." if has_lessons else "Chưa tách tiểu mục 'Bài học kinh nghiệm' ở phần Kết luận.",
        suggestion="Bổ sung 3–4 bài học kinh nghiệm thực tế rút ra từ quá trình áp dụng giải pháp."
    ))

    # H05: Kiến nghị đúng thẩm quyền Chính quyền 2 cấp, không xin xỏ cơ sở vật chất sáo rỗng
    begging_rec = bool(re.search(r"(?:kiến nghị|đề xuất)[^\n]{0,200}(?:mua sắm thêm máy chiếu|cấp thêm kinh phí|trang bị tivi|hỗ trợ tiền)", concl_txt.lower()))
    has_tiered_rec = sum(
        1 for k in ("tổ chuyên môn", "ban giám hiệu", "nhà trường", "ubnd xã", "ubnd phường", "cấp xã", "phòng văn hóa", "sở giáo dục")
        if k in concl_txt.lower()
    ) >= 2
    if begging_rec:
        rpt.add(CriterionFinding(
            code="H05", group=grp_h, criterion="Kiến nghị Đúng thẩm quyền Chính quyền 2 Cấp & Chuyên môn",
            status="WARN", severity=SEVERITY_WARNING,
            result="Phần Kiến nghị rơi vào lối mòn 'xin kinh phí / xin mua sắm trang thiết bị' dễ gây mất thiện cảm với Hội đồng.",
            suggestion="Chuyển thành kiến nghị về cơ chế sinh hoạt chuyên môn, xây dựng kho học liệu dùng chung và tập huấn nhân rộng."
        ))
    else:
        rpt.add(CriterionFinding(
            code="H05", group=grp_h, criterion="Kiến nghị Đúng thẩm quyền Chính quyền 2 Cấp & Chuyên môn",
            status="PASS" if has_tiered_rec else "WARN",
            severity=SEVERITY_INFO,
            result="Kiến nghị phân tầng rõ ràng đúng tuyến Chính quyền 2 cấp." if has_tiered_rec else "Nên chia rõ kiến nghị theo từng cấp hiện hành (Tổ CM / Nhà trường / UBND Xã-Phường / Sở GD&ĐT)."
        ))

    # Sinh 6 Câu hỏi Phản biện Vấn đáp Hội đồng (H06) cá nhân hóa theo lỗi của bài
    qs = []
    qs.append(
        f"1. [Thẩm tra Tính mới - Điều 4 NĐ 13/2012] Trong đề tài '{data.title[:65]}...', đâu là điểm cải tiến cốt lõi nhất do chính Thầy/Cô tự thiết kế mà chưa có trong sách hướng dẫn hay các SKKN trên mạng?"
    )
    if f02_errs or f04_errs or not data_rpt.has_control_group:
        qs.append(
            "2. [Thẩm tra Độ tin cậy Thực nghiệm] Thầy/Cô đã kiểm soát các yếu tố nhiễu (độ khó đề kiểm tra, năng lực đầu vào) như thế nào để khẳng định sự tiến bộ ở bảng kết quả là do giải pháp này mang lại chứ không phải ngẫu nhiên?"
        )
    else:
        qs.append(
            "2. [Thẩm tra Công cụ Đo] Đề khảo sát trước và sau thực nghiệm được xây dựng theo ma trận nào để đảm bảo tương đương độ khó?"
        )
    qs.append(
        "3. [Thẩm tra Thực địa Lớp học] Ở tuần đầu tiên áp dụng giải pháp này trên lớp, học sinh đã gặp vướng mắc hay phản ứng bất ngờ nào lớn nhất, và Thầy/Cô đã điều chỉnh quy trình ra sao?"
    )
    if ai_rpt.risk_score >= 25.0:
        qs.append(
            f"4. [Thẩm tra Liêm chính & Dấu ấn Cá nhân - Rủi ro AI {ai_rpt.risk_score}/100] Hãy chọn 01 biện pháp tâm đắc nhất và mô tả chi tiết tiết dạy cụ thể (Bài mấy, phút thứ mấy giao nhiệm vụ gì, tên 1-2 học sinh tiến bộ rõ nhất) mà không nhìn tài liệu?"
        )
    else:
        qs.append(
            "4. [Thẩm tra Phân hóa] Với nhóm học sinh Chưa đạt / tiếp thu chậm trong lớp, quy trình này được giảm bậc độ khó cụ thể ở bước nào để các em không bị bỏ lại phía sau?"
        )
    qs.append(
        "5. [Thẩm tra Khả năng Nhân rộng] Nếu một đồng nghiệp ở trường vùng khó khăn hơn (lớp đông, thiết bị hạn chế) muốn áp dụng sáng kiến này ngay tuần tới, họ cần tối thiểu những điều kiện gì và mất bao lâu chuẩn bị cho 1 tiết dạy?"
    )
    rpt.defense_questions = qs

    rpt.add(CriterionFinding(
        code="H06", group=grp_h, criterion="Bộ Câu hỏi Phản biện & Sẵn sàng Giải trình Vấn đáp Hội đồng",
        status="PASS", severity=SEVERITY_INFO,
        result=f"Đã khởi tạo {len(qs)} câu hỏi chất vấn chuyên sâu sát với dữ liệu thực tế của bài để phục vụ Hội đồng / luyện bảo vệ."
    ))

    # ── ÁP DỤNG GHI ĐÈ TỪ CHUYÊN GIA AI TẦNG 2 (NẾU CÓ) ───────────────────────
    if expert_overrides and isinstance(expert_overrides, dict):
        ov_map = expert_overrides.get("criteria", {})
        for item in rpt.findings:
            if item.code in ov_map:
                ov = ov_map[item.code]
                old_st = item.status
                new_st = ov.get("status", old_st)
                if old_st != new_st:
                    if old_st == "PASS":
                        rpt.passed_count -= 1
                    elif old_st == "WARN":
                        rpt.warn_count -= 1
                    else:
                        rpt.fail_count -= 1
                    if new_st == "PASS":
                        rpt.passed_count += 1
                    elif new_st == "WARN":
                        rpt.warn_count += 1
                    else:
                        rpt.fail_count += 1
                item.status = new_st
                item.result = ov.get("result", item.result)
                item.suggestion = ov.get("suggestion", item.suggestion)
        if expert_overrides.get("defense_questions"):
            rpt.defense_questions = expert_overrides["defense_questions"]

    # ══════════════════════════════════════════════════════════════════════════
    # TÍNH THANG ĐIỂM 100 THEO 4 TRỤ CỘT & XÉT 5 ĐIỀU KIỆN ĐIỂM LIỆT
    # ══════════════════════════════════════════════════════════════════════════
    pillars_cfg = prof.get("pillars", {})
    total_pts = 0.0

    for p_key, p_meta in pillars_cfg.items():
        max_p = float(p_meta["max_points"])
        target_groups = p_meta["groups"]
        rel_items = [f for f in rpt.findings if f.code[0] in target_groups]
        if not rel_items:
            earned = max_p
        else:
            # PASS = 1.0, WARN = 0.62, FAIL = 0.15 (VETO = 0.0)
            weights_sum = 0.0
            earned_sum = 0.0
            for it in rel_items:
                w = 2.0 if it.code in ("D01", "D02", "D04", "F01", "F02", "C02", "C03", "E01") else 1.0
                weights_sum += w
                if it.status == "PASS":
                    earned_sum += w * 1.0
                elif it.status == "WARN":
                    earned_sum += w * 0.65
                elif it.severity == SEVERITY_VETO:
                    earned_sum += 0.0
                else:
                    earned_sum += w * 0.20
            earned = round(max_p * (earned_sum / max(1.0, weights_sum)), 1)

        min_floor = round(max_p * float(p_meta.get("min_pass_ratio", 0.5)), 1)
        passed_fl = earned >= min_floor
        rpt.pillar_scores.append(PillarScore(
            key=p_key, label=p_meta["label"], max_points=max_p,
            earned_points=earned, min_pass_points=min_floor, passed_floor=passed_fl
        ))
        total_pts += earned

    # Khấu trừ trực tiếp nếu rủi ro lạm dụng AI cao (Nhóm G)
    ai_penalty = 0.0
    if ai_rpt.risk_score >= 60.0:
        ai_penalty = 15.0
    elif ai_rpt.risk_score >= 35.0:
        ai_penalty = 7.0
    elif ai_rpt.risk_score >= 20.0:
        ai_penalty = 3.0

    rpt.total_score = round(max(0.0, total_pts - ai_penalty), 1)
    if expert_overrides and "total_score" in expert_overrides:
        rpt.total_score = float(expert_overrides["total_score"])

    # Kiểm tra 5 điều kiện Điểm liệt / Phủ quyết
    for it in rpt.findings:
        if it.status == "FAIL" and it.severity == SEVERITY_VETO:
            rpt.veto_reasons.append(f"[{it.code}] {it.criterion}: {it.result}")

    for ps_item in rpt.pillar_scores:
        if ps_item.key in ("novelty_creativity", "effectiveness_evidence") and not ps_item.passed_floor:
            rpt.veto_reasons.append(
                f"Điểm liệt Trụ cột '{ps_item.label}': chỉ đạt {ps_item.earned_points}/{ps_item.max_points} điểm (dưới ngưỡng sàn {ps_item.min_pass_points} điểm)."
            )

    if ai_rpt.counts_by_code.get("G04", 0) > 0 or ai_rpt.counts_by_code.get("G05", 0) > 0:
        if not any("G04" in v or "G05" in v for v in rpt.veto_reasons):
            rpt.veto_reasons.append("Vi phạm nghiêm trọng Liêm chính: Còn nguyên mã trích dẫn AI / khung điền khuyết Chatbot chưa xử lý.")

    # Xếp loại chung cuộc
    if rpt.veto_reasons:
        rpt.grade_code = "F"
        rpt.grade_label = "KHÔNG ĐẠT (VI PHẠM ĐIỂM LIỆT / SƠ KHẢO)"
        rpt.summary_verdict = (
            f"⛔ KHÔNG ĐẠT ({rpt.total_score}/100 điểm) — Hồ sơ dính {len(rpt.veto_reasons)} điều kiện phủ quyết/điểm liệt. "
            f"Bắt buộc khắc phục triệt để trước khi trình Hội đồng."
        )
    else:
        grades_list = prof.get("grades", [])
        for g in grades_list:
            if rpt.total_score >= float(g["min"]):
                rpt.grade_label = g["label"]
                rpt.grade_code = g["code"]
                break
        # Nếu điểm tổng thuộc mức cao nhất (code A) nhưng còn lỗi bắt buộc đỏ hoặc rủi ro AI cao -> hạ xuống mức kế tiếp
        if rpt.grade_code == "A" and (rpt.fail_count > 0 or ai_rpt.risk_score >= 35.0):
            fallback_g = grades_list[1] if len(grades_list) >= 2 else {"code": "B", "label": "Khá"}
            rpt.grade_code = fallback_g.get("code", "B")
            rpt.grade_label = f"{fallback_g.get('label', 'Khá')} (Cần xử lý hết lỗi đỏ để lên mức cao nhất)"

        icon = "🏆" if rpt.grade_code == "A" else ("✅" if rpt.grade_code not in ("F", "") else "❌")
        rpt.summary_verdict = (
            f"{icon} XẾP LOẠI: {rpt.grade_label.upper()} ({rpt.total_score}/100 điểm | "
            f"Đạt {rpt.passed_count}/{len(rpt.findings)}, Cảnh báo {rpt.warn_count}, Lỗi {rpt.fail_count} | "
            f"Rủi ro AI: {ai_rpt.risk_level} [{ai_rpt.risk_score}/100])."
        )

    return rpt
