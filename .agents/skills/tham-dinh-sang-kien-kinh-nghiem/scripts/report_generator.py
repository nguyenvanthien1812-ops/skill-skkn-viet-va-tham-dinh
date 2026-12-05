# -*- coding: utf-8 -*-
"""
report_generator.py
───────────────────
Xuất kết quả thẩm định SKKN ra:
  1. Biên bản & Phiếu chấm Hội đồng Sáng kiến (.docx) chuẩn thể thức hành chính
  2. Dashboard Thẩm định 5-Sheet (.xlsx) trực quan
  3. Lộ trình Nâng cấp lên Loại A dạng Markdown/Text hiển thị trực tiếp
"""
from __future__ import annotations

import os
import re
import sys
from datetime import date

from .skkn_extractor import SKKNData
from .skkn_validator import SKKNValidationReport, SEVERITY_VETO, SEVERITY_ERROR, SEVERITY_WARNING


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


def _sanitize_report_text(s: str) -> str:
    """Đảm bảo không in ký tự LaTeX thô $...$ ra file Word biên bản hành chính."""
    if not s:
        return ""
    return s.replace("$", "[ký hiệu $]")


def _set_cell_bg(cell, hex_color: str):
    shd = parse_xml(
        f'<w:shd xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
        f'w:val="clear" w:color="auto" w:fill="{hex_color}"/>'
    )
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    tcPr.append(shd)


def _format_cell(cell, text: str, bold: bool = False, size: int = 11, color_hex: str = "000000", align: str = "left"):
    p = cell.paragraphs[0]
    p.clear()
    if align == "center":
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == "right":
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run(_sanitize_report_text(text))
    run.bold = bold
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    r, g, b = int(color_hex[:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16)
    run.font.color.rgb = RGBColor(r, g, b)


def _add_heading_line(doc, text: str, size: int = 13):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)
    return p


def generate_word_report(
    rpt: SKKNValidationReport,
    data: SKKNData,
    out_path: str,
    unit_name: str = "HỘI ĐỒNG SÁNG KIẾN",
) -> str:
    """Xuất Biên bản & Phiếu chấm Thẩm định SKKN ra file .docx."""
    if not HAS_DOCX:
        return ""

    doc = Document()
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.5)
        sec.right_margin = Cm(2.0)

    # Quốc hiệu & Tiêu ngữ
    hdr_tbl = doc.add_table(rows=1, cols=2)
    _format_cell(hdr_tbl.cell(0, 0), f"{unit_name.upper()}\nTIỂU BAN THẨM ĐỊNH CHUYÊN MÔN\n───────────", bold=True, size=11, align="center")
    _format_cell(hdr_tbl.cell(0, 1), "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\nĐộc lập – Tự do – Hạnh phúc\n───────────────────", bold=True, size=11, align="center")

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(12)
    p_title.paragraph_format.space_after = Pt(4)
    rt = p_title.add_run("BIÊN BẢN & PHIẾU THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM")
    rt.bold = True
    rt.font.name = "Times New Roman"
    rt.font.size = Pt(15)
    rt.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(8)
    rs = p_sub.add_run(f"({rpt.profile_name} | Ngày thẩm định: {date.today().strftime('%d/%m/%Y')})")
    rs.italic = True
    rs.font.name = "Times New Roman"
    rs.font.size = Pt(11)

    # Bảng thông tin chung hồ sơ
    info_rows = [
        ("Tên đề tài / Sáng kiến:", data.title or os.path.basename(data.file_path)),
        ("Tệp hồ sơ kiểm định:", os.path.basename(data.file_path)),
        ("Lĩnh vực / Cấp học nhận diện:", f"{data.detected_subject} ({data.detected_level.upper()}) | Chế độ chấm mù: {'BẬT' if rpt.blind_review_mode else 'TẮT'}"),
        ("Quy mô tài liệu:", f"~{data.estimated_body_pages} trang nội dung ({data.body_words} từ) | {len(data.tables)} bảng | {data.image_count} ảnh | {data.ole_total} công thức MathType OLE"),
        ("Chỉ số Rủi ro AI / Hình thức:", f"{rpt.ai_report.risk_level} ({rpt.ai_report.risk_score}/100 điểm rủi ro | Nhịp câu CV={rpt.ai_report.burstiness_cv})"),
        ("KẾT LUẬN CHUNG CUỘC:", f"{rpt.grade_label.upper()} — Tổng điểm: {rpt.total_score} / 100 điểm"),
    ]
    t_info = doc.add_table(rows=len(info_rows), cols=2)
    t_info.style = "Table Grid"
    for idx, (k, v) in enumerate(info_rows):
        _set_cell_bg(t_info.cell(idx, 0), "EEF3F8")
        _format_cell(t_info.cell(idx, 0), k, bold=True, size=11)
        is_last = (idx == len(info_rows) - 1)
        color_v = "B00020" if (is_last and rpt.grade_code == "F") else ("0B6623" if is_last else "000000")
        _format_cell(t_info.cell(idx, 1), v, bold=is_last, size=11, color_hex=color_v)

    # Cảnh báo Điểm liệt (nếu có)
    if rpt.veto_reasons:
        _add_heading_line(doc, "⚠️ CẢNH BÁO ĐIỀU KIỆN PHỦ QUYẾT / ĐIỂM LIỆT")
        for vr in rpt.veto_reasons:
            pv = doc.add_paragraph()
            pv.paragraph_format.left_indent = Cm(0.5)
            rv = pv.add_run("• " + _sanitize_report_text(vr))
            rv.bold = True
            rv.font.name = "Times New Roman"
            rv.font.size = Pt(11)
            rv.font.color.rgb = RGBColor(0xB0, 0x00, 0x20)

    # MỤC I: BẢNG ĐIỂM 4 TRỤ CỘT
    _add_heading_line(doc, "I. KẾT QUẢ CHẤM ĐIỂM THEO KHUNG THANG ĐIỂM 100")
    t_pil = doc.add_table(rows=len(rpt.pillar_scores) + 2, cols=4)
    t_pil.style = "Table Grid"
    pil_headers = ["Trụ cột đánh giá", "Điểm tối đa", "Điểm đạt", "Đánh giá ngưỡng sàn"]
    for c_i, h_txt in enumerate(pil_headers):
        _set_cell_bg(t_pil.cell(0, c_i), "1B365D")
        _format_cell(t_pil.cell(0, c_i), h_txt, bold=True, size=11, color_hex="FFFFFF", align="center")

    for r_i, ps in enumerate(rpt.pillar_scores, start=1):
        _format_cell(t_pil.cell(r_i, 0), ps.label, bold=False, size=11)
        _format_cell(t_pil.cell(r_i, 1), f"{ps.max_points:.1f}", align="center")
        _format_cell(t_pil.cell(r_i, 2), f"{ps.earned_points:.1f}", bold=True, align="center")
        fl_txt = f"Đạt sàn (≥ {ps.min_pass_points})" if ps.passed_floor else f"Dưới sàn (< {ps.min_pass_points})"
        _format_cell(t_pil.cell(r_i, 3), fl_txt, color_hex="0B6623" if ps.passed_floor else "B00020", align="center")

    last_r = len(rpt.pillar_scores) + 1
    _set_cell_bg(t_pil.cell(last_r, 0), "EEF3F8")
    _format_cell(t_pil.cell(last_r, 0), "TỔNG CỘNG TOÀN BÀI (Đã tính hệ số Liêm chính / AI)", bold=True, size=11)
    _format_cell(t_pil.cell(last_r, 1), "100.0", bold=True, align="center")
    _format_cell(t_pil.cell(last_r, 2), f"{rpt.total_score:.1f}", bold=True, color_hex="1B365D", align="center")
    _format_cell(t_pil.cell(last_r, 3), rpt.grade_label, bold=True, align="center")

    # MỤC II: BẢNG KIỂM CHI TIẾT TIÊU CHÍ
    _add_heading_line(doc, f"II. KẾT QUẢ RÀ SOÁT CHI TIẾT {len(rpt.findings)} TIÊU CHÍ THẨM ĐỊNH (A01 – H06)")
    t_crit = doc.add_table(rows=len(rpt.findings) + 1, cols=4)
    t_crit.style = "Table Grid"
    for c_i, h_txt in enumerate(["Mã", "Tiêu chí kiểm định", "Trạng thái", "Nhận xét chi tiết & Gợi ý chỉnh sửa"]):
        _set_cell_bg(t_crit.cell(0, c_i), "1B365D")
        _format_cell(t_crit.cell(0, c_i), h_txt, bold=True, size=10, color_hex="FFFFFF", align="center")

    for r_i, f_item in enumerate(rpt.findings, start=1):
        bg = "E8F5E9" if f_item.status == "PASS" else ("FFF8E1" if f_item.status == "WARN" else "FFEBEE")
        st_col = "0B6623" if f_item.status == "PASS" else ("B26A00" if f_item.status == "WARN" else "B00020")
        _set_cell_bg(t_crit.cell(r_i, 0), bg)
        _set_cell_bg(t_crit.cell(r_i, 2), bg)
        _format_cell(t_crit.cell(r_i, 0), f_item.code, bold=True, size=10, align="center")
        _format_cell(t_crit.cell(r_i, 1), f_item.criterion, bold=(f_item.status != "PASS"), size=10)
        _format_cell(t_crit.cell(r_i, 2), f_item.status, bold=True, size=10, color_hex=st_col, align="center")
        detail_txt = f_item.result
        if f_item.suggestion and f_item.status != "PASS":
            detail_txt += f"\n→ Khắc phục: {f_item.suggestion}"
        _format_cell(t_crit.cell(r_i, 3), detail_txt, size=10)

    # MỤC III: CHI TIẾT TỌA ĐỘ PHÁP Y AI (NẾU CÓ)
    _add_heading_line(doc, "III. BẢNG CHỈ ĐIỂM PHÁP Y KÝ HIỆU AI & MÃ NỀN XML")
    if not rpt.ai_report.hits:
        p_ok = doc.add_paragraph("Không phát hiện ký hiệu Markdown, Emoji, mã trích dẫn AI hay định dạng XML lạ từ trình duyệt chatbot.")
        p_ok.runs[0].font.name = "Times New Roman"
        p_ok.runs[0].font.size = Pt(11)
    else:
        shown_hits = rpt.ai_report.hits[:30]
        t_ai = doc.add_table(rows=len(shown_hits) + 1, cols=4)
        t_ai.style = "Table Grid"
        for c_i, h_txt in enumerate(["Mã", "Đoạn số", "Loại dấu vết", "Trích đoạn & Giải thích"]):
            _set_cell_bg(t_ai.cell(0, c_i), "5D1B36")
            _format_cell(t_ai.cell(0, c_i), h_txt, bold=True, size=10, color_hex="FFFFFF", align="center")
        for r_i, hit in enumerate(shown_hits, start=1):
            _format_cell(t_ai.cell(r_i, 0), hit.code, bold=True, size=10, align="center")
            _format_cell(t_ai.cell(r_i, 1), f"Đoạn {hit.paragraph_idx}", size=10, align="center")
            _format_cell(t_ai.cell(r_i, 2), hit.category, bold=True, size=10)
            _format_cell(t_ai.cell(r_i, 3), f"{hit.detail}\nTrích: \"{hit.snippet}\"", size=10)

    # MỤC IV: BỘ CÂU HỎI PHẢN BIỆN VẤN ĐÁP HỘI ĐỒNG
    _add_heading_line(doc, "IV. CÂU HỎI CHẤT VẤN / PHẢN BIỆN VẤN ĐÁP ĐỀ XUẤT CHO HỘI ĐỒNG")
    for q_txt in rpt.defense_questions:
        pq = doc.add_paragraph()
        pq.paragraph_format.left_indent = Cm(0.4)
        pq.paragraph_format.space_after = Pt(3)
        rq = pq.add_run(_sanitize_report_text(q_txt))
        rq.font.name = "Times New Roman"
        rq.font.size = Pt(11)

    # MỤC V: LỘ TRÌNH & HƯỚNG DẪN NÂNG CẤP LÊN LOẠI A
    _add_heading_line(doc, "V. LỘ TRÌNH & HƯỚNG DẪN CHỈNH SỬA NÂNG CẤP LÊN LOẠI A")
    need_upgrade = [f for f in rpt.findings if f.status in ("FAIL", "WARN")]
    if not need_upgrade:
        p_up_ok = doc.add_paragraph("Hồ sơ đạt toàn bộ tiêu chí chuẩn hóa, sẵn sàng nộp trình Hội đồng.")
        p_up_ok.runs[0].font.name = "Times New Roman"
        p_up_ok.runs[0].font.size = Pt(11)
    else:
        for idx_u, fit in enumerate(need_upgrade[:15], start=1):
            pu = doc.add_paragraph()
            pu.paragraph_format.left_indent = Cm(0.4)
            pu.paragraph_format.space_after = Pt(2)
            ru = pu.add_run(_sanitize_report_text(f"{idx_u}. [{fit.code} - {fit.status}] {fit.criterion}: {fit.suggestion or fit.fix_action or fit.result}"))
            ru.font.name = "Times New Roman"
            ru.font.size = Pt(11)
    if rpt.ai_report and rpt.ai_report.risk_score >= 20.0:
        p_4t = doc.add_paragraph()
        p_4t.paragraph_format.left_indent = Cm(0.4)
        r4t = p_4t.add_run(
            "💡 Khuyến nghị '4 Thay Thế Vàng' để khử văn phong AI: (1) Thay khẩu hiệu bằng quy trình thao tác 4 bước; "
            "(2) Cắm mỏ neo bài học/hoạt động cụ thể tại lớp; (3) Bổ sung vướng mắc thử nghiệm thực tế tuần đầu & cách điều chỉnh; "
            "(4) Kiểm khớp 100% số lượng học sinh và tỷ lệ % lẻ thực tế từ bài kiểm tra."
        )
        r4t.italic = True
        r4t.font.name = "Times New Roman"
        r4t.font.size = Pt(11)

    # CHỮ KÝ HỘI ĐỒNG
    doc.add_paragraph()
    sig_tbl = doc.add_table(rows=1, cols=3)
    _format_cell(sig_tbl.cell(0, 0), "GIÁM KHẢO 1\n(Ký và ghi rõ họ tên)\n\n\n\n", bold=True, size=11, align="center")
    _format_cell(sig_tbl.cell(0, 1), "GIÁM KHẢO 2\n(Ký và ghi rõ họ tên)\n\n\n\n", bold=True, size=11, align="center")
    _format_cell(sig_tbl.cell(0, 2), "CHỦ TỊCH HỘI ĐỒNG\n(Ký, đóng dấu xác nhận)\n\n\n\n", bold=True, size=11, align="center")

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


def generate_excel_report(rpt: SKKNValidationReport, data: SKKNData, out_path: str) -> str:
    """Xuất Dashboard Thẩm định 5-Sheet ra file .xlsx."""
    if not HAS_XLSX:
        return ""

    wb = openpyxl.Workbook()
    hdr_fill = PatternFill("solid", fgColor="1B365D")
    hdr_font = Font(name="Times New Roman", size=11, bold=True, color="FFFFFF")
    body_font = Font(name="Times New Roman", size=11)
    bold_font = Font(name="Times New Roman", size=11, bold=True)
    pass_fill = PatternFill("solid", fgColor="E8F5E9")
    warn_fill = PatternFill("solid", fgColor="FFF8E1")
    fail_fill = PatternFill("solid", fgColor="FFEBEE")
    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"), right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"), bottom=Side(style="thin", color="CCCCCC")
    )

    def _style_sheet(ws, col_widths: list[int]):
        ws.freeze_panes = "A2"
        for idx_c, w in enumerate(col_widths, start=1):
            ws.column_dimensions[get_column_letter(idx_c)].width = w
        for cell in ws[1]:
            cell.fill = hdr_fill
            cell.font = hdr_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Sheet 1: Tổng quan
    ws1 = wb.active
    ws1.title = "1_Tong_Quan"
    ws1.append(["HẠNG MỤC ĐÁNH GIÁ", "GIÁ TRỊ / KẾT QUẢ", "GHI CHÚ THẨM ĐỊNH"])
    overview_rows = [
        ("Tên đề tài", data.title or os.path.basename(data.file_path), rpt.profile_name),
        ("Tổng điểm Hội đồng (/100)", rpt.total_score, rpt.grade_label),
        ("Số tiêu chí ĐẠT (PASS)", rpt.passed_count, f"Trên tổng số {len(rpt.findings)} tiêu chí chuẩn hóa"),
        ("Số tiêu chí CẢNH BÁO (WARN)", rpt.warn_count, "Nên cải thiện để đạt giải cao"),
        ("Số tiêu chí LỖI (FAIL)", rpt.fail_count, f"Trong đó có {rpt.veto_count} lỗi Điểm liệt"),
        ("Chỉ số Rủi ro AI (/100)", rpt.ai_report.risk_score, rpt.ai_report.risk_level),
        ("Độ biến thiên nhịp câu (CV)", rpt.ai_report.burstiness_cv, "Chuẩn tự nhiên ≥ 0.27"),
        ("Mật độ từ sáo rỗng (/1.000 từ)", rpt.ai_report.cliche_per_1k_words, "Chuẩn an toàn < 4.0"),
        ("Số công thức MathType OLE", data.ole_total, f"Số OMML còn lại: {data.omml_total}"),
    ]
    for ps in rpt.pillar_scores:
        overview_rows.append((ps.label, f"{ps.earned_points} / {ps.max_points}", "Đạt sàn" if ps.passed_floor else "Dưới sàn"))
    for row in overview_rows:
        ws1.append(list(row))
    for r in ws1.iter_rows(min_row=2):
        for c in r:
            c.font = body_font
            c.border = thin_border
            c.alignment = Alignment(vertical="center", wrap_text=True)
        r[0].font = bold_font
    _style_sheet(ws1, [42, 26, 48])

    # Sheet 2: Chi tiết tiêu chí
    ws2 = wb.create_sheet(f"2_Chi_Tiet_{len(rpt.findings)}_Tieu_Chi")
    ws2.append(["Mã", "Nhóm", "Tiêu chí thẩm định", "Trạng thái", "Mức độ", "Kết quả rà soát", "Hướng dẫn khắc phục", "Hỗ trợ Auto-Fix"])
    for f_it in rpt.findings:
        ws2.append([
            f_it.code, f_it.group, f_it.criterion, f_it.status, f_it.severity,
            f_it.result, f_it.suggestion, "Có" if f_it.fixable else "Thủ công"
        ])
    for r in ws2.iter_rows(min_row=2):
        st = r[3].value
        fill = pass_fill if st == "PASS" else (warn_fill if st == "WARN" else fail_fill)
        for c in r:
            c.font = body_font
            c.border = thin_border
            c.alignment = Alignment(vertical="top", wrap_text=True)
        r[0].fill = fill
        r[3].fill = fill
        r[0].font = bold_font
        r[3].font = bold_font
    _style_sheet(ws2, [8, 26, 36, 12, 18, 48, 45, 14])

    # Sheet 3: Pháp y dấu hiệu AI
    ws3 = wb.create_sheet("3_Phap_Y_Dau_Hieu_AI")
    ws3.append(["Mã", "Đoạn số", "Phân loại dấu vết", "Mô tả chi tiết", "Đoạn trích bằng chứng", "Auto-Fix"])
    for hit in rpt.ai_report.hits:
        ws3.append([hit.code, hit.paragraph_idx, hit.category, hit.detail, hit.snippet, "Có" if hit.fixable else "Viết lại"])
    for r in ws3.iter_rows(min_row=2):
        for c in r:
            c.font = body_font
            c.border = thin_border
            c.alignment = Alignment(vertical="top", wrap_text=True)
    _style_sheet(ws3, [8, 10, 28, 45, 50, 12])

    # Sheet 4: Kiểm toán số liệu & Link
    ws4 = wb.create_sheet("4_Kiem_Toan_So_Lieu")
    ws4.append(["Loại kiểm toán", "Vị trí", "Trạng thái / Mã", "Chi tiết phát hiện"])
    for iss in rpt.data_report.table_issues:
        ws4.append(["Bảng thống kê", f"Bảng {iss.table_index}", iss.issue_code, iss.description])
    for st_sum in rpt.data_report.stats_verified_summaries:
        ws4.append(["Kiểm toán t-test / SMD", "Bảng điểm", "F09", st_sum])
    for st_err in rpt.data_report.stats_audit_issues:
        ws4.append(["Lỗi thống kê suy luận", "Số liệu", "F09", st_err])
    for p_i, old_d, new_d in rpt.data_report.expired_legal_docs:
        ws4.append(["Văn bản hết hiệu lực", f"Đoạn {p_i}", "E03", f"Dẫn {old_d} -> Cần thay bằng {new_d}"])
    for vl in rpt.data_report.visual_blind_leaks:
        ws4.append(["Pháp y Ảnh / Scan (Chấm mù)", "Hình ảnh", "A01", vl])
    for vp in rpt.data_report.visual_pii_leaks:
        ws4.append(["Pháp y Ảnh (Luật 91/2025)", "Hình ảnh", "A08", vp])
    for rr in rpt.data_report.online_ref_results:
        ws4.append(["Đối chiếu TLTK Online", rr.entry[:45], rr.status, rr.detail])
    for lr in rpt.data_report.link_results:
        ws4.append(["Đường link minh chứng", lr.url, lr.status, lr.detail])
    for r in ws4.iter_rows(min_row=2):
        for c in r:
            c.font = body_font
            c.border = thin_border
            c.alignment = Alignment(vertical="top", wrap_text=True)
    _style_sheet(ws4, [24, 35, 16, 60])

    # Sheet 5: Lộ trình nâng cấp
    ws5 = wb.create_sheet("5_Lo_Trinh_Nang_Cap")
    ws5.append(["Thứ tự ưu tiên", "Mã tiêu chí", "Vấn đề cần xử lý", "Hành động nâng cấp lên Loại A"])
    prio = 1
    for f_it in rpt.findings:
        if f_it.status in ("FAIL", "WARN"):
            prio_lbl = "1 - Khẩn cấp (Điểm liệt)" if f_it.severity == SEVERITY_VETO else ("2 - Bắt buộc sửa" if f_it.status == "FAIL" else "3 - Tối ưu lên Loại A")
            ws5.append([f"#{prio} ({prio_lbl})", f_it.code, f_it.result, f_it.suggestion or f_it.fix_action])
            prio += 1
    for r in ws5.iter_rows(min_row=2):
        for c in r:
            c.font = body_font
            c.border = thin_border
            c.alignment = Alignment(vertical="top", wrap_text=True)
    _style_sheet(ws5, [22, 12, 48, 52])

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    return out_path


def generate_upgrade_plan_markdown(rpt: SKKNValidationReport) -> str:
    """Sinh kế hoạch chỉnh sửa nâng cấp ngắn gọn hiển thị trên Terminal / Chat."""
    lines = [
        f"## KẾT QUẢ THẨM ĐỊNH: {rpt.summary_verdict}",
        "",
    ]
    if rpt.veto_reasons:
        lines.append("### ⛔ CÁC LỖI ĐIỂM LIỆT / SƠ KHẢO CẦN XỬ LÝ NGAY:")
        for v in rpt.veto_reasons:
            lines.append(f"- {v}")
        lines.append("")

    fails = [f for f in rpt.findings if f.status == "FAIL"]
    warns = [f for f in rpt.findings if f.status == "WARN"]

    if fails:
        lines.append(f"### ❌ CÁC HẠNG MỤC CHƯA ĐẠT ({len(fails)} mục):")
        for f_it in fails:
            lines.append(f"- **[{f_it.code}] {f_it.criterion}:** {f_it.result}")
            if f_it.suggestion:
                lines.append(f"  *Cách khắc phục:* {f_it.suggestion}")
        lines.append("")

    if warns:
        lines.append(f"### ⚠️ CÁC GỢI Ý NÂNG CẤP LÊN LOẠI A ({len(warns)} mục):")
        for w_it in warns[:10]:
            lines.append(f"- **[{w_it.code}] {w_it.criterion}:** {w_it.suggestion or w_it.result}")
        lines.append("")

    lines.append("### 🎤 CÂU HỎI PHẢN BIỆN VẤN ĐÁP HỘI ĐỒNG:")
    for q in rpt.defense_questions:
        lines.append(f"- {q}")

    return "\n".join(lines)


def export_all_reports(
    rpt: SKKNValidationReport,
    data: SKKNData,
    output_dir: str,
    unit_name: str = "HỘI ĐỒNG SÁNG KIẾN",
) -> dict:
    os.makedirs(output_dir, exist_ok=True)
    stem = re.sub(r"[^\w\-À-ỹ]+", "_", os.path.splitext(os.path.basename(data.file_path))[0]).strip("_")[:45]
    word_path = os.path.join(output_dir, f"Bien_ban_Tham_dinh_SKKN_{stem}.docx")
    excel_path = os.path.join(output_dir, f"Dashboard_Tham_dinh_SKKN_{stem}.xlsx")
    generate_word_report(rpt, data, word_path, unit_name=unit_name)
    generate_excel_report(rpt, data, excel_path)
    plan_md = generate_upgrade_plan_markdown(rpt)
    return {
        "word_path": word_path,
        "excel_path": excel_path,
        "upgrade_plan_md": plan_md,
    }
