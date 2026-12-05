# -*- coding: utf-8 -*-
"""
skkn_reviewer_cli.py — BỘ CÔNG CỤ THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM (65 TIÊU CHÍ v3.0)
─────────────────────────────────────────────────────────────────────────────────────
Điểm vào chính dành cho cả Giáo viên / Hội đồng (chạy qua THAM_DINH_SKKN.bat)
lẫn Chuyên gia AI trên Antigravity:
  - Chấm đơn lẻ 01 SKKN (--file) + Chú thích Comment trực tiếp vào Word (*_CHU_THICH_COMMENT.docx)
  - Chấm hàng loạt cả thư mục cho Hội đồng (--folder) + Ma trận trùng lặp chéo + Bảng xếp hạng Excel
  - Tính nhanh Thống kê Suy luận Thực nghiệm X̄, S, t-test, SMD (--calc-stats)
"""
from __future__ import annotations

import os
import re
import sys
import json
import argparse
from dataclasses import asdict


def _require_license():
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

if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if sys.stderr and hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
PARENT_DIR = os.path.dirname(SCRIPT_DIR)
if PARENT_DIR not in sys.path:
    sys.path.insert(0, PARENT_DIR)

from scripts.skkn_extractor import extract_skkn_data
from scripts.skkn_validator import run_skkn_validation
from scripts.report_generator import export_all_reports
from scripts.auto_fixer import run_skkn_auto_fix
from scripts.word_annotator import generate_annotated_docx
from scripts.batch_council import run_batch_council_appraisal
from scripts.stats_calculator import format_stats_report_text
from scripts.rubric_converter import convert_rubric_doc_to_json

BANNER = """
╔══════════════════════════════════════════════════════════════════════════╗
║   BỘ CÔNG CỤ THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM & BIỆN PHÁP GVDG (v4.0)  ║
║   65 Tiêu chí | OCR & Pháp y Ảnh 91/2025 | GRIM, t-test & Crossref     ║
╚══════════════════════════════════════════════════════════════════════════╝
"""


def _parse_selective_choice(raw_ans: str, fixable_items: list) -> set[str]:
    """
    Hỗ trợ nhập chọn lọc từ người dùng:
      - 'OK' / 'all' / 'tat ca' / 'y' -> chọn tất cả
      - '1,3,5' hoặc '1 3 5' -> chỉ chọn các số thứ tự đó
      - 'bo qua 2,4' / 'tru 2' -> chọn tất cả trừ các số đó
    """
    ans = (raw_ans or "").strip().lower()
    if not ans or ans in ("0", "skip", "no", "khong", "không"):
        return set()
    if ans in ("ok", "all", "y", "yes", "dong y", "đồng ý", "tat ca", "tất cả"):
        return {it.fix_key for it in fixable_items if it.fix_key}

    nums = [int(n) for n in re.findall(r"\d+", ans)]
    if not nums:
        return set()

    if any(k in ans for k in ("bo qua", "bỏ qua", "tru", "trừ", "exclude")):
        excluded = set(nums)
        return {
            it.fix_key for idx_f, it in enumerate(fixable_items, start=1)
            if idx_f not in excluded and it.fix_key
        }

    chosen = set(nums)
    return {
        it.fix_key for idx_f, it in enumerate(fixable_items, start=1)
        if idx_f in chosen and it.fix_key
    }


def _handle_calc_stats(arg_val: str):
    """Thực thi chế độ máy tính thống kê X̄, S, t-test, SMD cho cấp Tỉnh/Sở."""
    val = (arg_val or "").strip()
    if val.lower() in ("interactive", "nhap", "prompt"):
        print("Nhập nhanh số liệu 2 nhóm để tính Điểm TB (X̄), Độ lệch chuẩn (S), t-test và SMD:")
        print("  Cách 1: Nhập dãy điểm thô cách nhau bởi dấu phẩy (vd: 7, 8, 8.5, 9)")
        print("  Cách 2: Nhập tóm tắt 'N, X̄, S' (vd: 40, 7.9, 1.12)")
        tn_in = input("  → Nhóm Thực nghiệm (TN): ").strip()
        dc_in = input("  → Nhóm Đối chứng   (ĐC): ").strip()
        tn_nums = [float(x.replace(",", ".")) for x in re.findall(r"\-?\d+(?:[\.,]\d+)?", tn_in)]
        dc_nums = [float(x.replace(",", ".")) for x in re.findall(r"\-?\d+(?:[\.,]\d+)?", dc_in)]
        if len(tn_nums) == 3 and len(dc_nums) == 3 and tn_nums[0] >= 5 and dc_nums[0] >= 5 and tn_nums[1] <= 10:
            print(format_stats_report_text(summary_args=(
                int(tn_nums[0]), tn_nums[1], tn_nums[2],
                int(dc_nums[0]), dc_nums[1], dc_nums[2],
            )))
        else:
            print(format_stats_report_text(exp_raw=tn_nums, ctrl_raw=dc_nums))
        return

    # Hỗ trợ dạng chuỗi "N1,X1,S1;N2,X2,S2"
    if ";" in val:
        parts = [p.strip() for p in val.split(";") if p.strip()]
        if len(parts) == 2:
            a1 = [float(x.strip()) for x in parts[0].split(",")]
            a2 = [float(x.strip()) for x in parts[1].split(",")]
            if len(a1) == 3 and len(a2) == 3:
                print(format_stats_report_text(summary_args=(int(a1[0]), a1[1], a1[2], int(a2[0]), a2[1], a2[2])))
                return
            print(format_stats_report_text(exp_raw=a1, ctrl_raw=a2))
            return

    print("[LỖI] Định dạng --calc-stats chưa đúng. Dùng 'N1,X1,S1;N2,X2,S2' hoặc 'điểm1,điểm2;điểm3,điểm4' hoặc 'interactive'.")
    sys.exit(1)


def main():
    parser = argparse.ArgumentParser(description="Thẩm định Sáng kiến kinh nghiệm & Báo cáo Biện pháp GVDG (v3.0)")
    parser.add_argument("--file", default="", help="Đường dẫn file SKKN (.docx hoặc .pdf)")
    parser.add_argument("--folder", default="", help="Thư mục chứa nhiều SKKN để chấm hàng loạt cho Hội đồng")
    parser.add_argument("--profile", default="skkn_gdpt", choices=["skkn_gdpt", "skkn_cap_tinh", "bien_phap_gvdg", "skkn_da_nganh", "khanh_hoa_2026"],
                        help="Chế độ thẩm định (mặc định: skkn_gdpt)")
    parser.add_argument("--blind", dest="blind", action="store_true", default=None,
                        help="Bật chế độ kiểm tra Chấm mù / Rọc phách (cấp Xã/Phường – Sở GD&ĐT)")
    parser.add_argument("--no-blind", dest="blind", action="store_false",
                        help="Tắt chế độ Chấm mù (dùng khi xét Đơn cấp cơ sở / Thi GVDG)")
    parser.add_argument("--year", default="2026-2027", help="Năm học xét duyệt (mặc định: 2026-2027)")
    parser.add_argument("--author", default="", help="Tên tác giả (để dò lộ danh tính hoặc điền biên bản)")
    parser.add_argument("--school", default="", help="Tên trường/đơn vị (để dò lộ đơn vị khi chấm mù)")
    parser.add_argument("--unit", default="HỘI ĐỒNG SÁNG KIẾN", help="Tên Hội đồng in trên đầu Biên bản Word")
    parser.add_argument("--corpus-dir", default="", help="Thư mục chứa kho SKKN cũ để quét trùng lặp nội bộ")
    parser.add_argument("--similarity-threshold", type=float, default=25.0, help="Ngưỡng cảnh báo trùng lặp (phần trăm) khi chấm hàng loạt")
    parser.add_argument("--rubric-json", default="", help="File JSON cấu hình thang điểm riêng của Sở/Tỉnh")
    parser.add_argument("--rubric-doc", "--guide-doc", dest="rubric_doc", default="",
                        help="File Công văn / Phiếu chấm Word hoặc PDF của Sở/UBND xã (ngăn cách bởi ';' nếu truyền nhiều file)")
    parser.add_argument("--convert-rubric", default="",
                        help="Chỉ chuyển file Công văn / Phiếu chấm Word/PDF thành local_profile JSON (ngăn cách bởi ';' nếu truyền nhiều file) rồi lưu ra --output")
    parser.add_argument("--expert-json", default="", help="File JSON ghi đè nhận xét chuyên sâu từ AI tầng 2")
    parser.add_argument("--export-json", default="", help="Xuất kết quả định lượng ra file JSON cho AI Agent")
    parser.add_argument("--check-links", action="store_true", help="Kiểm tra online các link Google Drive/YouTube/Padlet")
    parser.add_argument("--verify-refs-online", action="store_true", help="Tra cứu online DOI & tài liệu học thuật TLTK qua Crossref/OpenAlex (G12)")
    parser.add_argument("--no-ocr", dest="ocr", action="store_false", default=True,
                        help="Tắt động cơ OCR & Pháp y ảnh (RapidOCR/OpenCV) để chạy nhanh chỉ đọc chữ")
    parser.add_argument("--annotate", dest="annotate", action="store_true", default=True,
                        help="Xuất bản Word chèn Comment nhận xét trực tiếp tại chỗ (mặc định: bật)")
    parser.add_argument("--no-annotate", dest="annotate", action="store_false",
                        help="Không tạo bản Word chèn Comment *_CHU_THICH_COMMENT.docx")
    parser.add_argument("--output", default="", help="Thư mục lưu báo cáo đầu ra")
    parser.add_argument("--auto-fix-all", action="store_true", help="Tự động sửa toàn bộ lỗi kỹ thuật mà không hỏi lại")
    parser.add_argument("--fix-keys", default="", help="Danh sách mã tác vụ Auto-Fix muốn chạy (cách nhau bằng dấu phẩy)")
    parser.add_argument("--no-fix", action="store_true", help="Chỉ thẩm định xuất báo cáo, không hỏi Auto-Fix")
    parser.add_argument("--calc-stats", default="", help="Tính Điểm TB, Độ lệch chuẩn, t-test & SMD ('N1,X1,S1;N2,X2,S2' hoặc 'interactive')")

    args = parser.parse_args()
    print(BANNER)

    if args.convert_rubric:
        r_paths = [p.strip('"').strip("'") for p in re.split(r"\s*;\s*", args.convert_rubric) if p.strip()]
        for rp in r_paths:
            if not os.path.isfile(rp):
                print(f"[LỖI] Không tìm thấy file Phiếu chấm/Công văn: {rp}")
                sys.exit(1)
        first_doc = r_paths[0]
        out_p = args.output.strip('"') if args.output else os.path.splitext(first_doc)[0] + "_rubric.json"
        if os.path.isdir(out_p) or not out_p.lower().endswith(".json"):
            os.makedirs(out_p, exist_ok=True)
            out_p = os.path.join(out_p, os.path.splitext(os.path.basename(first_doc))[0] + "_rubric.json")
        res_r = convert_rubric_doc_to_json(r_paths, out_p)
        print(f"  ✅ Đã trích xuất Quy chuẩn & Biểu điểm Địa phương sang JSON: {out_p}")
        print(f"     • Tên biểu điểm : {res_r['name']}")
        print(f"     • Chấm mù       : {'BẬT' if res_r['blind_review_default'] else 'TẮT (Công khai)'} | Trang: {res_r['min_pages']}–{res_r['max_pages']}")
        lr = res_r.get("local_rules", {})
        print(f"     • Dàn ý         : {lr.get('outline_style')} | Đồng tác giả: {'Cho phép' if lr.get('allow_coauthors', True) else 'CHỈ CÁ NHÂN'}")
        for pk, pv in res_r["pillars"].items():
            print(f"     • {pv['label']}: {pv['max_points']} điểm")
        return

    if args.calc_stats:
        _handle_calc_stats(args.calc_stats)
        return

    if not args.file and not args.folder:
        parser.error("Cần cung cấp ít nhất --file <tệp>, --folder <thư_mục>, --calc-stats hoặc --convert-rubric.")

    effective_rubric_json = args.rubric_json
    if args.rubric_doc:
        rd_paths = [p.strip('"').strip("'") for p in re.split(r"\s*;\s*", args.rubric_doc) if p.strip()]
        for rdp in rd_paths:
            if not os.path.isfile(rdp):
                print(f"[LỖI] Không tìm thấy file --rubric-doc/--guide-doc: {rdp}")
                sys.exit(1)
        target_out_base = args.output.strip('"') if args.output else os.path.dirname(os.path.abspath(args.file or args.folder))
        os.makedirs(target_out_base, exist_ok=True)
        effective_rubric_json = os.path.join(target_out_base, "custom_rubric_extracted.json")
        conv_res = convert_rubric_doc_to_json(rd_paths, effective_rubric_json)
        print(f"[RUBRIC SỞ/ĐƠN VỊ] Đã trích xuất tự động từ {', '.join(conv_res.get('source_files', []))} -> {effective_rubric_json} ({conv_res['name']})")

    # ── LUỒNG A: CHẾ ĐỘ HỘI ĐỒNG CHẤM HÀNG LOẠT CẢ THƯ MỤC (--folder) ──────
    if args.folder:
        in_dir = args.folder.strip('"').strip("'")
        if not os.path.isdir(in_dir):
            print(f"[LỖI] Không tìm thấy thư mục hồ sơ: {in_dir}")
            sys.exit(1)
        out_dir = args.output.strip('"') if args.output else os.path.join(in_dir, "BAO_CAO_HOI_DONG_SKKN")
        os.makedirs(out_dir, exist_ok=True)
        print(f"[CHẾ ĐỘ HỘI ĐỒNG HÀNG LOẠT] Thư mục nguồn: {in_dir}")
        res_batch = run_batch_council_appraisal(
            folder_path=in_dir,
            output_dir=out_dir,
            profile_key=args.profile,
            blind_review=args.blind,
            target_school_year=args.year,
            corpus_dir=args.corpus_dir,
            check_links_online=args.check_links,
            custom_rubric_path=effective_rubric_json,
            unit_name=args.unit,
            similarity_threshold=args.similarity_threshold,
            annotate_word=args.annotate,
            auto_fix_all=args.auto_fix_all,
            enable_visual_ocr=args.ocr,
            verify_refs_online=args.verify_refs_online,
        )
        if args.export_json:
            os.makedirs(os.path.dirname(os.path.abspath(args.export_json)), exist_ok=True)
            batch_json = {
                "total_processed": res_batch["total_processed"],
                "failed_files": res_batch["failed_files"],
                "master_excel": res_batch["master_excel"],
                "master_word": res_batch["master_word"],
                "file_names": res_batch["file_names"],
                "similarity_matrix": res_batch["similarity_matrix"],
                "submissions": [
                    {
                        "file_name": rec["file_name"],
                        "title": rec["data"].title,
                        "total_score": rec["report"].total_score,
                        "grade_code": rec["report"].grade_code,
                        "grade_label": rec["report"].grade_label,
                        "veto_reasons": rec["report"].veto_reasons,
                        "ai_risk_score": rec["ai_risk"],
                        "peer_sim_pct": rec["peer_sim_pct"],
                        "peer_sim_name": rec["peer_sim_name"],
                        "annotated_docx": rec["annotated_docx"],
                    }
                    for rec in res_batch["records"]
                ],
            }
            with open(args.export_json, "w", encoding="utf-8") as jf:
                json.dump(batch_json, jf, ensure_ascii=False, indent=2)
        print("\n══════════════════════════════════════════════════════════════════════════")
        print(f"  📊 Bảng Tổng Hợp & Ma trận Trùng lặp : {res_batch['master_excel']}")
        print(f"  📄 Biên bản Tổng Hợp Hội đồng        : {res_batch['master_word']}")
        print(f"  📁 Hồ sơ chi tiết từng bài           : {res_batch['per_file_dir']}")
        return

    # ── LUỒNG B: THẨM ĐỊNH CHI TIẾT 01 TỆP (--file) ────────────────────────
    in_file = args.file.strip('"').strip("'")
    if not os.path.isfile(in_file):
        print(f"[LỖI] Không tìm thấy tệp hồ sơ: {in_file}")
        sys.exit(1)

    output_dir = args.output.strip('"') if args.output else os.path.join(os.path.dirname(os.path.abspath(in_file)), "BAO_CAO_THAM_DINH_SKKN")
    os.makedirs(output_dir, exist_ok=True)

    expert_ov = None
    if args.expert_json and os.path.isfile(args.expert_json):
        with open(args.expert_json, "r", encoding="utf-8") as ef:
            expert_ov = json.load(ef)

    print("[1/4] Đang bóc tách cấu trúc, bảng biểu (.docx/.pdf/OCR), mã nền XML và đối tượng MathType OLE...")
    data = extract_skkn_data(in_file, enable_ocr_pdf=args.ocr)
    print(f"      → Đề tài: {data.title[:85] if data.title else os.path.basename(in_file)}")
    print(f"      → Môn/Lĩnh vực: {data.detected_subject} ({data.detected_level.upper()}) | ~{data.estimated_body_pages} trang ({data.body_words} từ)")
    print(f"      → Bảng biểu: {len(data.tables)} | Hình ảnh: {data.image_count} | Công thức MathType OLE: {data.ole_total} | OMML: {data.omml_total}")
    if data.used_ocr_for_pdf:
        print("      🔍 Đã tự động chạy OCR ngoại tuyến (RapidOCR) khôi phục nội dung từ bản PDF scan ảnh.")
    elif data.is_scanned_pdf:
        print("      ⚠️ Cảnh báo: Phát hiện PDF dạng ảnh scan (không có lớp văn bản đầy đủ).")

    print("\n[2/4] Đang chạy động cơ kiểm định 65 Tiêu chí Vàng + Pháp y AI/Ảnh + Kiểm toán GRIM & t-test...")
    rpt = run_skkn_validation(
        data=data,
        profile_key=args.profile,
        blind_review=args.blind,
        target_school_year=args.year,
        author_name_hint=args.author,
        school_name_hint=args.school,
        corpus_dir=args.corpus_dir,
        check_links_online=args.check_links,
        custom_rubric_path=effective_rubric_json,
        expert_overrides=expert_ov,
        enable_visual_ocr=args.ocr,
        verify_refs_online=args.verify_refs_online,
    )
    print(f"      → {rpt.summary_verdict}")

    if args.export_json:
        os.makedirs(os.path.dirname(os.path.abspath(args.export_json)), exist_ok=True)
        payload = {
            "title": data.title,
            "detected_subject": data.detected_subject,
            "detected_level": data.detected_level,
            "domain_category": data.domain_category,
            "is_scanned_pdf": data.is_scanned_pdf,
            "estimated_body_pages": data.estimated_body_pages,
            "body_words": data.body_words,
            "word_counts_by_section": data.word_counts_by_section,
            "ole_total": data.ole_total,
            "omml_total": data.omml_total,
            "tables_count": len(data.tables),
            "total_score": rpt.total_score,
            "grade_code": rpt.grade_code,
            "grade_label": rpt.grade_label,
            "veto_reasons": rpt.veto_reasons,
            "pillar_scores": [asdict(ps) for ps in rpt.pillar_scores],
            "ai_risk_score": rpt.ai_report.risk_score,
            "ai_risk_level": rpt.ai_report.risk_level,
            "ai_counts_by_code": rpt.ai_report.counts_by_code,
            "ai_hits_sample": [asdict(h) for h in rpt.ai_report.hits[:25]],
            "table_issues": [asdict(ti) for ti in rpt.data_report.table_issues],
            "stats_audit_issues": rpt.data_report.stats_audit_issues,
            "stats_verified_summaries": rpt.data_report.stats_verified_summaries,
            "expired_legal_docs": rpt.data_report.expired_legal_docs,
            "findings": [asdict(f) for f in rpt.findings],
            "defense_questions": rpt.defense_questions,
        }
        with open(args.export_json, "w", encoding="utf-8") as jf:
            json.dump(payload, jf, ensure_ascii=False, indent=2)
        print(f"      → Đã xuất JSON dữ liệu thẩm định: {args.export_json}")

    print("\n[3/4] Đang xuất Biên bản Hội đồng (.docx) và Dashboard 5-Sheet (.xlsx)...")
    rep_out = export_all_reports(rpt, data, output_dir, unit_name=args.unit)
    print(f"      📄 Biên bản Word   : {rep_out['word_path']}")
    print(f"      📊 Dashboard Excel : {rep_out['excel_path']}")

    stem = re.sub(r"[^\w\-À-ỹ]+", "_", os.path.splitext(os.path.basename(in_file))[0]).strip("_")[:45]
    working_docx = data.converted_docx_path if (data.converted_docx_path and os.path.isfile(data.converted_docx_path)) else in_file
    if args.annotate and data.file_ext == ".docx":
        ann_out = os.path.join(output_dir, f"{stem}_CHU_THICH_COMMENT.docx")
        ann_res = generate_annotated_docx(working_docx, ann_out, rpt, data)
        if ann_res.get("output_docx"):
            print(f"      💬 Bản Comment Word: {ann_res['output_docx']} ({ann_res['comments_added']} ghi chú; OLE: {ann_res['ole_before']}->{ann_res['ole_after']})")

    fixable_items = rpt.get_fixable()
    if fixable_items and data.file_ext == ".docx":
        approved: set[str] = set()
        if args.fix_keys:
            approved = {k.strip() for k in args.fix_keys.split(",") if k.strip()}
        elif args.auto_fix_all:
            approved = {it.fix_key for it in fixable_items if it.fix_key}
        elif not args.no_fix:
            print("\n" + "=" * 72)
            print(f"[4/4] PHÁT HIỆN {len(fixable_items)} NHÓM LỖI KỸ THUẬT CÓ THỂ TỰ ĐỘNG SỬA (AUTO-FIX):")
            for idx_f, fit in enumerate(fixable_items, start=1):
                print(f"   {idx_f}. [{fit.code}] {fit.fix_action}")
            print("\n   👉 Nhập 'OK' để sửa TẤT CẢ | nhập số '1,3' để chọn lọc | 'bo qua 2' để trừ mục | Enter để bỏ qua: ", end="")
            try:
                ans = input()
            except EOFError:
                ans = ""
            approved = _parse_selective_choice(ans, fixable_items)

        if approved:
            fixed_out = os.path.join(output_dir, f"{stem}_CLEANED_FIXED.docx")
            print(f"\n[4/4] Đang thực thi Auto-Fix ({len(approved)} nhóm tác vụ, bảo toàn 100% MathType OLE)...")
            fix_res = run_skkn_auto_fix(working_docx, fixed_out, approved, args.author, args.school)
            for msg in fix_res["actions_log"]:
                print(f"      ✅ {msg}")
            print(f"      📐 Bảo toàn MathType OLE: trước={fix_res['ole_before']} -> sau={fix_res['ole_after']}")
            print(f"      ✨ File đã làm sạch     : {fix_res['output_docx']}")
    else:
        print("\n[4/4] Hoàn tất quy trình kiểm định.")


if __name__ == "__main__":
    main()
