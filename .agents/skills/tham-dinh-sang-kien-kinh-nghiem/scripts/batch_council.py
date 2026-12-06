# -*- coding: utf-8 -*-
"""
batch_council.py
────────────────
Chế độ Thẩm định Hàng loạt cho Hội đồng Sáng kiến (`--folder`):
  1. Quét toàn bộ file .docx / .pdf trong thư mục (bỏ qua file tạm Word ~$ và file báo cáo).
  2. Xây dựng Ma trận So trùng lặp Chéo (N x N) bằng 5-gram Shingles giữa các hồ sơ cùng đợt xét.
  3. Chấm điểm 65 Tiêu chí cho từng hồ sơ, xuất Biên bản & Dashboard cá nhân + bản Annotate (tùy chọn).
  4. Xuất Bảng Tổng Hợp Hội Đồng (`Bang_Tong_Hop_Hoi_Dong.xlsx` 3 Sheet) và Biên bản Tổng hợp Hội đồng (.docx).
"""
from __future__ import annotations

import os
import re
import sys
from collections import Counter
from datetime import date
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

from .skkn_extractor import extract_skkn_data, SKKNData
from .ai_forensics_scanner import build_text_shingles, compute_shingle_similarity
from .skkn_validator import run_skkn_validation, SKKNValidationReport
from .report_generator import export_all_reports
from .word_annotator import generate_annotated_docx
from .auto_fixer import run_skkn_auto_fix

try:
    import docx
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml import parse_xml
    from docx.oxml.ns import qn
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

IGNORED_PREFIXES = (
    "~$", "bien_ban_", "dashboard_", "bang_tong_hop_", "phoi_",
)
IGNORED_SUFFIXES = (
    "_cleaned_fixed.docx", "_chu_thich_comment.docx",
)


def _discover_submission_files(folder_path: str, output_dir: str) -> list[str]:
    out_abs = os.path.abspath(output_dir)
    found: list[str] = []
    for root, dirs, files in os.walk(folder_path):
        # Bỏ qua thư mục chứa báo cáo xuất ra
        dirs[:] = [
            d for d in sorted(dirs)
            if not d.startswith(("BAO_CAO_", "Ho_so_Tung_Bai", "__pycache__", "."))
            and os.path.abspath(os.path.join(root, d)) != out_abs
        ]
        for fname in sorted(files):
            low = fname.lower()
            if not low.endswith((".docx", ".pdf")):
                continue
            if low.startswith(IGNORED_PREFIXES) or low.endswith(IGNORED_SUFFIXES):
                continue
            found.append(os.path.join(root, fname))
    return found


def _export_master_excel(
    records: list[dict],
    files_names: list[str],
    sim_matrix: list[list[float]],
    similarity_threshold: float,
    out_xlsx: str,
) -> str:
    if not HAS_XLSX:
        return ""

    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", fgColor="1B365D")
    hdr_font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Times New Roman", size=11)
    bold_font = Font(name="Times New Roman", size=11, bold=True)
    fill_a = PatternFill("solid", fgColor="E8F5E9")
    fill_b = PatternFill("solid", fgColor="E3F2FD")
    fill_c = PatternFill("solid", fgColor="FFF8E1")
    fill_f = PatternFill("solid", fgColor="FFEBEE")
    thin = Border(
        left=Side(style="thin", color="CCCCCC"), right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"), bottom=Side(style="thin", color="CCCCCC"),
    )

    def _style_hdr(ws, widths: list[int]):
        ws.freeze_panes = "A2"
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        for cell in ws[1]:
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Sắp xếp bảng xếp hạng: Không Veto trước (theo điểm giảm dần), Veto (F) xếp cuối
    ranked = sorted(
        records,
        key=lambda x: (1 if x["report"].grade_code == "F" else 0, -x["report"].total_score, x["ai_risk"]),
    )

    # ── Sheet 1: Bảng Xếp Hạng Hội Đồng ─────────────────────────────────────
    ws1 = wb.active
    ws1.title = "1_Bang_Xep_Hang"
    ws1.append([
        "Hạng", "Tên tệp hồ sơ", "Tên đề tài nhận diện", "Cấp / Môn",
        "Tổng điểm (/100)", "Xếp loại", "Điểm liệt (Veto)",
        "C1: Đổi mới (/30)", "C2: Hiệu quả (/35-40)", "C3: Khoa học (/20-25)", "C4: Thể thức (/10)",
        "Rủi ro AI (/100)", "Trùng chéo cao nhất (%)", "Hồ sơ trùng giống nhất",
        "Lỗi Đỏ / Cảnh báo", "Điểm nghẽn chính cần lưu ý",
    ])
    grade_fills = {"A": fill_a, "B": fill_b, "C": fill_c, "F": fill_f}

    for rank_i, rec in enumerate(ranked, start=1):
        r: SKKNValidationReport = rec["report"]
        d: SKKNData = rec["data"]
        p_map = {ps.key: ps.earned_points for ps in r.pillar_scores}
        top_issues = "; ".join(f"[{it.code}] {it.criterion}" for it in r.findings if it.status == "FAIL")[:160]
        if not top_issues:
            top_issues = "; ".join(f"[{it.code}]" for it in r.findings if it.status == "WARN")[:120] or "Đạt chuẩn toàn diện"
        ws1.append([
            rank_i,
            os.path.basename(d.file_path),
            (d.title or os.path.basename(d.file_path))[:120],
            f"{d.detected_level.upper()} / {d.detected_subject}",
            r.total_score,
            r.grade_label,
            "CÓ (" + str(len(r.veto_reasons)) + ")" if r.veto_reasons else "Không",
            p_map.get("novelty_creativity", 0.0),
            p_map.get("effectiveness_evidence", 0.0),
            p_map.get("scientific_scalability", 0.0),
            p_map.get("format_compliance", 0.0),
            r.ai_report.risk_score,
            rec["peer_sim_pct"],
            rec["peer_sim_name"] or "-",
            f"{r.fail_count} Đỏ / {r.warn_count} Vàng",
            top_issues,
        ])
        row_obj = ws1[ws1.max_row]
        gfill = grade_fills.get(r.grade_code, fill_c)
        for c in row_obj:
            c.font = body_font
            c.border = thin
            c.alignment = Alignment(vertical="center", wrap_text=True)
        row_obj[0].alignment = Alignment(horizontal="center", vertical="center")
        row_obj[4].font = bold_font
        row_obj[4].alignment = Alignment(horizontal="center", vertical="center")
        row_obj[5].fill = gfill
        row_obj[5].font = bold_font

    _style_hdr(ws1, [7, 28, 40, 20, 14, 24, 14, 13, 14, 14, 12, 14, 16, 28, 16, 44])

    # ── Sheet 2: Ma trận So trùng lặp Chéo (N x N) ───────────────────────────
    ws2 = wb.create_sheet("2_Ma_Tran_Trung_Lap")
    ws2.append(["Hồ sơ \\ Đối chiếu (%)"] + [f"#{i+1}: {fn[:22]}" for i, fn in enumerate(files_names)])
    n_files = len(files_names)
    red_s = PatternFill("solid", fgColor="FFCDD2")
    org_s = PatternFill("solid", fgColor="FFE0B2")
    yel_s = PatternFill("solid", fgColor="FFF9C4")
    diag_s = PatternFill("solid", fgColor="ECEFF1")

    for i in range(n_files):
        row_vals = [f"#{i+1}: {files_names[i][:28]}"] + [sim_matrix[i][j] for j in range(n_files)]
        ws2.append(row_vals)
        r_obj = ws2[ws2.max_row]
        r_obj[0].font = bold_font
        r_obj[0].border = thin
        for j in range(n_files):
            cell = r_obj[j + 1]
            val = sim_matrix[i][j]
            cell.font = body_font
            cell.border = thin
            cell.alignment = Alignment(horizontal="center", vertical="center")
            if i == j:
                cell.fill = diag_s
            elif val >= 40.0:
                cell.fill = red_s
                cell.font = bold_font
            elif val >= similarity_threshold:
                cell.fill = org_s
                cell.font = bold_font
            elif val >= 15.0:
                cell.fill = yel_s

    _style_hdr(ws2, [30] + [16] * n_files)

    # ── Sheet 3: Thống kê Tổng hợp Hội đồng ─────────────────────────────────
    ws3 = wb.create_sheet("3_Thong_Ke_Hoi_Dong")
    ws3.append(["CHỈ TIÊU THỐNG KÊ ĐỢT XÉT", "GIÁ TRỊ", "GHI CHÚ"])
    cnt_a = sum(1 for r in records if r["report"].grade_code == "A")
    cnt_b = sum(1 for r in records if r["report"].grade_code == "B")
    cnt_c = sum(1 for r in records if r["report"].grade_code == "C")
    cnt_f = sum(1 for r in records if r["report"].grade_code == "F")
    cnt_ai_high = sum(1 for r in records if r["ai_risk"] >= 35.0)
    high_pairs = []
    for i in range(n_files):
        for j in range(i + 1, n_files):
            mx = max(sim_matrix[i][j], sim_matrix[j][i])
            if mx >= similarity_threshold:
                high_pairs.append((files_names[i], files_names[j], mx))

    issue_counter: Counter = Counter()
    for rec in records:
        for f_it in rec["report"].findings:
            if f_it.status == "FAIL":
                issue_counter[f"[{f_it.code}] {f_it.criterion}"] += 1

    stat_rows = [
        ("Tổng số hồ sơ thẩm định", len(records), "Bao gồm tất cả file .docx / .pdf hợp lệ trong thư mục"),
        ("Đạt Loại A (Xuất sắc)", cnt_a, f"{(cnt_a * 100 / max(1, len(records))):.1f}%"),
        ("Đạt Loại B (Khá)", cnt_b, f"{(cnt_b * 100 / max(1, len(records))):.1f}%"),
        ("Đạt Loại C (Đạt)", cnt_c, f"{(cnt_c * 100 / max(1, len(records))):.1f}%"),
        ("Không đạt / Dính Điểm liệt (F)", cnt_f, "Cần rà soát kỹ trước khi loại hoặc trả sửa"),
        ("Hồ sơ Rủi ro AI Cao / Rất cao (≥ 35)", cnt_ai_high, "Cần ưu tiên gọi vấn đáp thẩm tra tính xác thực"),
        (f"Số cặp nghi trùng lặp chéo (≥ {similarity_threshold}%)", len(high_pairs), "Xem chi tiết ở Sheet 2_Ma_Tran_Trung_Lap"),
    ]
    for lbl, cnt_err in issue_counter.most_common(5):
        stat_rows.append((f"Lỗi phổ biến: {lbl}", cnt_err, "Số hồ sơ mắc lỗi Đỏ ở tiêu chí này"))
    for a_n, b_n, sim_v in sorted(high_pairs, key=lambda x: -x[2])[:10]:
        stat_rows.append((f"Cặp trùng chéo: {a_n} ↔ {b_n}", f"{sim_v}%", "Vượt ngưỡng trùng lặp nội bộ G13"))

    for sr in stat_rows:
        ws3.append(list(sr))
    for row_obj in ws3.iter_rows(min_row=2):
        for c in row_obj:
            c.font = body_font
            c.border = thin
            c.alignment = Alignment(vertical="center", wrap_text=True)
        row_obj[0].font = bold_font
    _style_hdr(ws3, [48, 22, 52])

    os.makedirs(os.path.dirname(os.path.abspath(out_xlsx)), exist_ok=True)
    wb.save(out_xlsx)
    return out_xlsx


def _export_master_word(
    records: list[dict],
    unit_name: str,
    profile_name: str,
    out_docx: str,
) -> str:
    if not HAS_DOCX:
        return ""
    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.left_margin = Cm(2.5)
        sec.right_margin = Cm(2.0)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)

    hdr_t = doc.add_table(rows=1, cols=2)
    hdr_t.cell(0, 0).text = f"{unit_name.upper()}\nHỘI ĐỒNG SÁNG KIẾN\n───────────"
    hdr_t.cell(0, 1).text = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập – Tự do – Hạnh phúc\n───────────────────"
    for r in hdr_t.rows:
        for c in r.cells:
            c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            for run in c.paragraphs[0].runs:
                run.bold = True
                run.font.name = "Times New Roman"
                run.font.size = Pt(11)

    pt = doc.add_paragraph()
    pt.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pt.paragraph_format.space_before = Pt(12)
    rt = pt.add_run("BIÊN BẢN TỔNG HỢP THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM (ĐỢT XÉT HÀNG LOẠT)")
    rt.bold = True
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(14)
    rt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    ps = doc.add_paragraph()
    ps.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rs = ps.add_run(f"({profile_name} | Ngày lập: {date.today().strftime('%d/%m/%Y')} | Tổng số: {len(records)} hồ sơ)")
    rs.italic = True
    rs.font.name = "Times New Roman"
    rs.font.size = Pt(11)

    ranked = sorted(records, key=lambda x: (1 if x["report"].grade_code == "F" else 0, -x["report"].total_score))
    tbl = doc.add_table(rows=len(ranked) + 1, cols=6)
    tbl.style = "Table Grid"
    headers = ["STT", "Tên tệp / Đề tài", "Điểm (/100)", "Xếp loại", "Rủi ro AI", "Trùng chéo Max"]
    for ci, h in enumerate(headers):
        p0 = tbl.cell(0, ci).paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r0 = p0.add_run(h)
        r0.bold = True
        r0.font.name = "Times New Roman"
        r0.font.size = Pt(10)

    for idx_r, rec in enumerate(ranked, start=1):
        r: SKKNValidationReport = rec["report"]
        d: SKKNData = rec["data"]
        vals = [
            str(idx_r),
            f"{os.path.basename(d.file_path)}\n({(d.title or '')[:70]})",
            f"{r.total_score:.1f}",
            r.grade_label,
            f"{r.ai_report.risk_score}/100",
            f"{rec['peer_sim_pct']}%" + (f" ({rec['peer_sim_name'][:20]})" if rec["peer_sim_name"] else ""),
        ]
        for ci, v in enumerate(vals):
            pc = tbl.cell(idx_r, ci).paragraphs[0]
            if ci in (0, 2, 4):
                pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
            rc = pc.add_run(v.replace("$", "[ký hiệu $]"))
            rc.font.name = "Times New Roman"
            rc.font.size = Pt(10)
            if ci == 3 and r.grade_code == "F":
                rc.bold = True
                rc.font.color.rgb = RGBColor(0xB0, 0x00, 0x20)

    doc.add_paragraph()
    sig = doc.add_table(rows=1, cols=2)
    sig.cell(0, 0).text = "THƯ KÝ HỘI ĐỒNG\n(Ký và ghi rõ họ tên)\n\n\n"
    sig.cell(0, 1).text = "CHỦ TỊCH HỘI ĐỒNG\n(Ký, đóng dấu xác nhận)\n\n\n"
    for c in sig.rows[0].cells:
        c.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        for run in c.paragraphs[0].runs:
            run.bold = True
            run.font.name = "Times New Roman"
            run.font.size = Pt(11)

    os.makedirs(os.path.dirname(os.path.abspath(out_docx)), exist_ok=True)
    doc.save(out_docx)
    return out_docx


def run_batch_council_appraisal(
    folder_path: str,
    output_dir: str,
    profile_key: str = "skkn_gdpt",
    blind_review: Optional[bool] = None,
    target_school_year: str = "2026-2027",
    corpus_dir: str = "",
    check_links_online: bool = False,
    custom_rubric_path: str = "",
    unit_name: str = "HỘI ĐỒNG SÁNG KIẾN",
    similarity_threshold: float = 25.0,
    annotate_word: bool = True,
    auto_fix_all: bool = False,
    enable_visual_ocr: bool = True,
    verify_refs_online: bool = False,
) -> dict:
    """Thực thi chấm hàng loạt toàn bộ hồ sơ trong folder_path + Ma trận so trùng lặp chéo Hội đồng."""
    files = _discover_submission_files(folder_path, output_dir)
    if not files:
        raise FileNotFoundError(f"Không tìm thấy tệp SKKN (.docx hoặc .pdf) hợp lệ nào trong thư mục: {folder_path}")

    print(f"      → Tìm thấy {len(files)} hồ sơ hợp lệ. Đang bóc tách & lập Ma trận so trùng lặp chéo...")
    extracted: list[tuple[str, SKKNData, set[str]]] = []
    failed_files: list[tuple[str, str]] = []
    for fp in files:
        try:
            d = extract_skkn_data(fp, enable_ocr_pdf=enable_visual_ocr)
            body_txt = "\n".join(p.text for p in d.paragraphs if p.section_role not in ("cover", "toc", "references"))
            sh = build_text_shingles(body_txt, k=5)
            extracted.append((os.path.basename(fp), d, sh))
        except Exception as exc:
            failed_files.append((os.path.basename(fp), str(exc)))

    n = len(extracted)
    sim_matrix: list[list[float]] = [[0.0] * n for _ in range(n)]
    for i in range(n):
        sim_matrix[i][i] = 100.0
        for j in range(i + 1, n):
            s_ij = compute_shingle_similarity(extracted[i][2], extracted[j][2])
            s_ji = compute_shingle_similarity(extracted[j][2], extracted[i][2])
            sim_matrix[i][j] = s_ij
            sim_matrix[j][i] = s_ji

    per_file_dir = os.path.join(output_dir, "Ho_so_Tung_Bai")
    os.makedirs(per_file_dir, exist_ok=True)
    records: list[dict] = []

    for i, (fname, d, _) in enumerate(extracted):
        best_sim = 0.0
        best_peer = ""
        for j in range(n):
            if i == j:
                continue
            val = max(sim_matrix[i][j], sim_matrix[j][i])
            if val > best_sim:
                best_sim = val
                best_peer = extracted[j][0]

        rpt = run_skkn_validation(
            data=d,
            profile_key=profile_key,
            blind_review=blind_review,
            target_school_year=target_school_year,
            corpus_dir=corpus_dir,
            check_links_online=check_links_online,
            custom_rubric_path=custom_rubric_path,
            peer_similarity=(best_sim, best_peer),
            similarity_threshold=similarity_threshold,
            enable_visual_ocr=enable_visual_ocr,
            verify_refs_online=verify_refs_online,
        )

        stem = re.sub(r"[^\w\-À-ỹ]+", "_", os.path.splitext(fname)[0]).strip("_")[:40]
        sub_out = os.path.join(per_file_dir, f"{i+1:02d}_{stem}")
        rep_out = export_all_reports(rpt, d, sub_out, unit_name=unit_name)

        annotated_path = ""
        if annotate_word and d.file_ext == ".docx":
            ann_out = os.path.join(sub_out, f"{stem}_CHU_THICH_COMMENT.docx")
            ann_res = generate_annotated_docx(d.file_path, ann_out, rpt, d)
            annotated_path = ann_res.get("output_docx", "")

        fixed_path = ""
        if auto_fix_all and d.file_ext == ".docx":
            fixable = rpt.get_fixable()
            if fixable:
                approved = {it.fix_key for it in fixable if it.fix_key}
                fx_out = os.path.join(sub_out, f"{stem}_CLEANED_FIXED.docx")
                fx_res = run_skkn_auto_fix(d.file_path, fx_out, approved)
                fixed_path = fx_res.get("output_docx", "")

        records.append({
            "index": i + 1,
            "file_name": fname,
            "data": d,
            "report": rpt,
            "ai_risk": rpt.ai_report.risk_score,
            "peer_sim_pct": best_sim,
            "peer_sim_name": best_peer if best_sim >= 10.0 else "",
            "word_report": rep_out.get("word_path", ""),
            "excel_report": rep_out.get("excel_path", ""),
            "annotated_docx": annotated_path,
            "fixed_docx": fixed_path,
        })
        print(f"      [{i+1:02d}/{n:02d}] {fname[:38]:<38} | {rpt.total_score:>5.1f}đ ({rpt.grade_code}) | AI={rpt.ai_report.risk_score:>4.1f} | Trùng={best_sim:>4.1f}%")

    master_xlsx = os.path.join(output_dir, "Bang_Tong_Hop_Hoi_Dong.xlsx")
    master_docx = os.path.join(output_dir, "Bien_ban_Tong_Hop_Hoi_Dong.docx")
    names_list = [x[0] for x in extracted]
    _export_master_excel(records, names_list, sim_matrix, similarity_threshold, master_xlsx)
    prof_name = records[0]["report"].profile_name if records else profile_key
    _export_master_word(records, unit_name, prof_name, master_docx)

    return {
        "total_processed": len(records),
        "failed_files": failed_files,
        "master_excel": master_xlsx,
        "master_word": master_docx,
        "per_file_dir": per_file_dir,
        "records": records,
        "similarity_matrix": sim_matrix,
        "file_names": names_list,
    }
