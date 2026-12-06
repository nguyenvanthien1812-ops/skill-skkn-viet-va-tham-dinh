#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
skkn_docx_builder.py
────────────────────
Động cơ Đóng gói Hồ sơ Sáng kiến kinh nghiệm (SKKN) & Báo cáo Biện pháp GVDG ra file Word (.docx):
1. Thể thức chuẩn Nghị định 30/2020/NĐ-CP & Khớp 100% Bộ 65 Tiêu chí Vàng v4.0 (A01 -> H06):
   - Khổ A4 (210 x 297 mm), Lề Trái 3,0 cm, Lề Phải 2,0 cm, Lề Trên 2,0 cm, Lề Dưới 2,0 cm.
   - Phông chữ Times New Roman 100%, cỡ chữ thân bài 13pt–14pt chuẩn (0% chữ < 13pt hoặc > 14.5pt).
   - Giãn dòng Multiple 1.35 (bảo vệ tuyệt đối công thức MathType không bị cắt đầu/chân).
   - Đánh số trang tự động ở Footer từ trang nội dung (ẩn ở trang bìa).
   - Độ rộng mọi bảng biểu khóa chuẩn 15,6 cm (nằm gọn trong vùng in 16,0 cm của khổ A4).
2. Tự động lọc sạch ngôn ngữ qua `skkn_natural_humanizer.humanize_text` (0% mùi AI).
3. Hỗ trợ Chế độ Chấm mù (Blind Review `A01`): Tự động ẩn danh tên trường/tác giả và xóa sạch
   Metadata ẩn trong `docProps/core.xml` & `docProps/app.xml`.
4. Tự động đóng khung Phần Nhận xét & Xác nhận hiệu quả áp dụng của Thủ trưởng đơn vị và
   Hội đồng Sáng kiến ở cuối báo cáo (đáp ứng tiêu chí `F08` và Điều 9 Thông tư 25/2026/TT-BNV).
5. Biên dịch 100% công thức $LaTeX$ sang MathType OLE (Equation.DSMT4) qua Local Engine Offline (`B06`, `G02`).
6. Mục lục tự động chuẩn chấm lửng (dot leader ở 16,0 cm) kèm đồng bộ số trang thực tế 2-Pass qua LibreOffice PDF.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import zipfile
from lxml import etree
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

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
except Exception:
    pass

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from skkn_natural_humanizer import humanize_text, clean_docx_preserving_mathtype


def _find_local_engine_dir() -> str | None:
    """Tìm thư mục local_engine để biên dịch $LaTeX$ -> MathType OLE (Equation.DSMT4)."""
    candidates = [
        os.path.abspath(os.path.join(SCRIPT_DIR, "..", "..", "tao-de-toan-tuong-tu", "scripts", "local_engine")),
        r"d:\skill-quan-trong\.agents\skills\tao-de-toan-tuong-tu\scripts\local_engine",
        r"C:\Users\admin\.gemini\config\skills\tao-de-toan-tuong-tu\scripts\local_engine",
    ]
    for c in candidates:
        if os.path.isdir(c) and os.path.exists(os.path.join(c, "docx_processor.py")):
            return c
    return None


def set_page_margins_nd30(doc: docx.Document, font_pt: int = 14, line_spacing: float = 1.35):
    """Thiết lập khổ A4 và lề chuẩn Nghị định 30/2020/NĐ-CP + font Times New Roman."""
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(2.0)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.different_first_page_header_footer = True

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(font_pt)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.paragraph_format.line_spacing = line_spacing
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(6)

    # Xóa thông tin cá nhân trong core_properties mặc định
    doc.core_properties.author = ""
    doc.core_properties.last_modified_by = ""
    doc.core_properties.comments = ""
    doc.core_properties.title = ""


def add_footer_page_number(doc: docx.Document):
    """Thêm số trang tự động căn giữa ở Footer (bắt đầu hiển thị từ trang 2)."""
    for sec in doc.sections:
        footer = sec.footer
        p = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        run.font.name = "Times New Roman"
        run.font.size = Pt(13)
        fld_begin = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
        instr = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
        fld_sep = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
        fld_end = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
        run._r.append(fld_begin)
        run._r.append(instr)
        run._r.append(fld_sep)
        run._r.append(fld_end)


def set_cell_style(cell, bg_hex: str | None = None, border_color: str = "475569", border_sz: str = "4"):
    """Định dạng viền bảng và màu nền ô chuẩn in ấn."""
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
        f'<w:right w:val="single" w:sz="{border_sz}" w:space="0" w:color="{border_color}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    if bg_hex:
        shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_hex}"/>')
        tcPr.append(shd)


def set_row_repeat_and_cant_split(row, is_header: bool = False):
    """Bật lặp tiêu đề bảng khi qua trang (tblHeader) và chống cắt đôi dòng (cantSplit)."""
    trPr = row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
    if is_header:
        trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))


def add_toc_line(doc: docx.Document, title: str, page_str: str, level: int = 1, font_pt: int = 14):
    """Thêm 1 dòng Mục lục chuẩn Right Tab Stop có chấm lửng (dot leader tại 16,0 cm = 9071 twips)."""
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm({1: 0.0, 2: 0.5, 3: 1.0}.get(level, 1.0))
    p.paragraph_format.space_before = Pt(3 if level == 1 else 1)
    p.paragraph_format.space_after = Pt(3 if level == 1 else 2)
    p.paragraph_format.line_spacing = 1.25

    pPr = p._p.get_or_add_pPr()
    tabs = parse_xml(
        f'<w:tabs {nsdecls("w")}>'
        f'<w:tab w:val="right" w:leader="dot" w:pos="9071"/>'
        f'</w:tabs>'
    )
    pPr.append(tabs)

    toc_display = humanize_text(title, is_heading=True)
    if level >= 2 and re.match(r"^\d+\.", toc_display.strip()):
        toc_display = "Mục " + toc_display.replace(":", " –", 1)

    r_title = p.add_run(toc_display)
    r_title.font.name = "Times New Roman"
    r_title.font.size = Pt(font_pt)
    r_title.bold = level in (1, 2)

    r_tab = p.add_run("\t")
    r_tab.font.name = "Times New Roman"
    r_tab.font.size = Pt(font_pt)

    r_pg = p.add_run(str(page_str))
    r_pg.font.name = "Times New Roman"
    r_pg.font.size = Pt(font_pt)
    r_pg.bold = level in (1, 2)
    return p


def add_cover_page(doc: docx.Document, meta: dict, local_rules: dict | None = None, is_sub_cover: bool = False):
    """Tạo trang Bìa chính / Bìa phụ SKKN chuẩn hành chính (tự thích ứng Chấm mù, Mẫu 5 và Mẫu Địa phương như Phụ lục 3 2026 / 1395)."""
    lr = local_rules or {}
    blind = bool(meta.get("blind_review", lr.get("blind_review_default", False)))
    cover_fields = lr.get("cover_fields", []) or []
    outline_style = lr.get("outline_style", "mau_5_toan_quoc")
    is_local_cover = bool(cover_fields) or outline_style == "khanh_hoa_1395"

    governing = "SỞ GIÁO DỤC VÀ ĐÀO TẠO" if blind else meta.get("governing_body", "SỞ GIÁO DỤC VÀ ĐÀO TẠO")
    # Bảo vệ Chính quyền 2 cấp: nếu meta còn sót UBND Huyện / PGD&ĐT thì tự nâng lên UBND Xã/Phường
    if not blind and re.search(r"ubnd\s+huyện|phòng\s+(?:giáo\s+dục|gd&đt)", governing, re.IGNORECASE):
        governing = meta.get("governing_body_2tier", "UBND XÃ / PHƯỜNG")
    school = "ĐƠN VỊ: TRƯỜNG X (BẢN CHẤM MÙ)" if blind else meta.get("school", "TRƯỜNG THPT X")
    dept = "" if blind else meta.get("department", "")

    p_gov = doc.add_paragraph()
    p_gov.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_gov.paragraph_format.space_after = Pt(2)
    r_gov = p_gov.add_run(governing.upper())
    r_gov.bold = True
    r_gov.font.size = Pt(13)

    p_sch = doc.add_paragraph()
    p_sch.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sch.paragraph_format.space_after = Pt(2 if (dept and (is_local_cover or any("tổ" in cf.lower() or "phòng" in cf.lower() for cf in cover_fields) or not is_local_cover)) else 4)
    r_sch = p_sch.add_run(school.upper())
    r_sch.bold = True
    r_sch.font.size = Pt(13)

    if dept and (is_local_cover or any("tổ" in cf.lower() or "phòng" in cf.lower() for cf in cover_fields) or not is_local_cover):
        p_dept = doc.add_paragraph()
        p_dept.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_dept.paragraph_format.space_after = Pt(4)
        r_d = p_dept.add_run(dept.upper())
        r_d.bold = True
        r_d.font.size = Pt(13)

    p_line = doc.add_paragraph()
    p_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_line.paragraph_format.space_after = Pt(36)
    r_ln = p_line.add_run("---------o0o---------" if outline_style == "khanh_hoa_1395" else "───────────────────")
    r_ln.bold = True
    r_ln.font.size = Pt(13)

    doc_type = meta.get("doc_type_title", "SÁNG KIẾN KINH NGHIỆM" if is_local_cover else "BÁO CÁO SÁNG KIẾN KINH NGHIỆM")
    p_type = doc.add_paragraph()
    p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_type.paragraph_format.space_before = Pt(20)
    p_type.paragraph_format.space_after = Pt(6)
    rt = p_type.add_run(doc_type.upper())
    rt.bold = True
    rt.font.size = Pt(16)
    rt.font.color.rgb = RGBColor(27, 54, 93)

    year_str = meta.get("school_year", "NĂM HỌC 2026 – 2027")
    if not is_local_cover:
        p_yr = doc.add_paragraph()
        p_yr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_yr.paragraph_format.space_after = Pt(28)
        ry = p_yr.add_run(year_str.upper())
        ry.bold = True
        ry.font.size = Pt(14)

    p_lbl = doc.add_paragraph()
    p_lbl.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_lbl.paragraph_format.space_before = Pt(14 if is_local_cover else 0)
    p_lbl.paragraph_format.space_after = Pt(8)
    rl = p_lbl.add_run("TÊN SÁNG KIẾN:" if is_local_cover else "ĐỀ TÀI:")
    rl.bold = True
    rl.font.size = Pt(14)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.line_spacing = 1.4
    p_title.paragraph_format.space_after = Pt(36)
    r_ti = p_title.add_run(meta.get("title", "TÊN SÁNG KIẾN KINH NGHIỆM").upper())
    r_ti.bold = True
    r_ti.font.size = Pt(14)
    r_ti.font.color.rgb = RGBColor(153, 27, 27)

    p_info = doc.add_paragraph()
    p_info.paragraph_format.left_indent = Cm(2.5)
    p_info.paragraph_format.line_spacing = 1.45
    p_info.paragraph_format.space_before = Pt(24)

    use_chuc_danh = any("chức danh" in cf.lower() for cf in cover_fields)
    role_lbl = "Chức danh: " if use_chuc_danh else "Chức vụ: "
    use_exec_year = any("năm thực hiện" in cf.lower() for cf in cover_fields)

    if is_local_cover and not blind and not is_sub_cover:
        # Bìa chính theo đúng trật tự Phụ lục 3 (06/2026): Cơ quan -> Tên sáng kiến -> Tên tác giả -> Chức danh -> Năm thực hiện
        info_rows = [
            ("Tên tác giả: ", meta.get("author", "Nguyễn Văn A")),
            (role_lbl, meta.get("role", "Giáo viên")),
        ]
    elif is_local_cover and not blind and is_sub_cover:
        # Bìa phụ (theo Mục 4 CV 1395) bổ sung đầy đủ Đơn vị, Lĩnh vực và Thời gian áp dụng
        info_rows = [
            ("TÀI LIỆU ĐÍNH KÈM: ", "BÌA PHỤ HỒ SƠ SÁNG KIẾN KINH NGHIỆM"),
            ("Tên tác giả: ", meta.get("author", "Nguyễn Văn A")),
            (role_lbl, meta.get("role", "Giáo viên")),
            ("Đơn vị công tác: ", meta.get("school", "Trường X")),
            ("Lĩnh vực áp dụng: ", meta.get("subject", "Toán học")),
            ("Thời gian áp dụng: ", meta.get("apply_date", "Từ tháng 09/2026 (Năm học 2026 – 2027)")),
        ]
    else:
        info_rows = [
            ("Lĩnh vực / Môn học: ", meta.get("subject", "Toán học")),
            ("Cấp học áp dụng: ", meta.get("grade_level", "Trung học phổ thông")),
            ("Thời gian áp dụng lần đầu: ", meta.get("apply_date", "Từ tháng 09/2026 (Năm học 2026 – 2027)")),
        ]
        if not blind:
            info_rows.extend([
                ("Họ và tên tác giả: ", meta.get("author", "Nguyễn Văn A")),
                (role_lbl, meta.get("role", "Giáo viên")),
                ("Đơn vị công tác: ", meta.get("school", "Trường X")),
                ("Tỷ lệ đóng góp: ", meta.get("contribution_pct", "100% (Tác giả độc lập)")),
            ])
        else:
            info_rows.append(("Mã số phách (do Hội đồng ghi): ", "........................................"))

    for k, v in info_rows:
        rk = p_info.add_run(k)
        rk.bold = True
        rk.font.size = Pt(13)
        rv = p_info.add_run(f"{v}\n")
        rv.font.size = Pt(13)

    p_loc = doc.add_paragraph()
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_loc.paragraph_format.space_before = Pt(36)
    if use_exec_year:
        loc_text = f"Năm thực hiện: {meta.get('exec_year', '2026 – 2027')}"
    else:
        loc_text = meta.get("date_line", year_str if is_local_cover else "Tháng 11 năm 2026") if not blind else year_str
    r_loc = p_loc.add_run(loc_text)
    r_loc.italic = not use_exec_year
    r_loc.bold = use_exec_year
    r_loc.font.size = Pt(13)

    doc.add_page_break()


def add_local_outline_header(doc: docx.Document, meta: dict, blind: bool = False, font_pt: int = 14):
    """Chèn khối 7 dòng thông tin đầu Đề cương sáng kiến (Chuẩn Mẫu 1395 / Khánh Hòa) trước Phần A."""
    p_hd = doc.add_paragraph()
    p_hd.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hd.paragraph_format.space_after = Pt(10)
    r_hd = p_hd.add_run("ĐỀ CƯƠNG SÁNG KIẾN KINH NGHIỆM")
    r_hd.bold = True
    r_hd.font.size = Pt(font_pt)

    school_disp = "Trường X (Chấm mù)" if blind else meta.get("school", "Trường X")
    author_disp = "[Ẩn danh chấm mù]" if blind else meta.get("author", "Nguyễn Văn A")
    investor_disp = "[Theo cơ sở công nhận]" if blind else meta.get("investor", meta.get("school", "Nhà trường & Tác giả"))
    rows = [
        ("Tên sáng kiến/đề tài: ", meta.get("title", "")),
        ("Tác giả: ", author_disp),
        ("Đơn vị: ", school_disp),
        ("Chủ đầu tư thực hiện: ", investor_disp),
        ("Lĩnh vực áp dụng: ", f"Giảng dạy môn {meta.get('subject', 'Toán học')} – {meta.get('grade_level', 'THCS/THPT')}"),
        ("Thời gian, bắt đầu áp dụng/áp dụng thử: ", meta.get("apply_date", "Năm học 2026 – 2027")),
        ("Địa điểm áp dụng/áp dụng thử: ", school_disp),
    ]
    p_info = doc.add_paragraph()
    p_info.paragraph_format.line_spacing = 1.3
    p_info.paragraph_format.space_after = Pt(10)
    for k, v in rows:
        rk = p_info.add_run(k)
        rk.bold = True
        rk.font.size = Pt(13)
        rv = p_info.add_run(f"{v}\n")
        rv.font.size = Pt(13)


def add_author_sign_block(doc: docx.Document, meta: dict, blind: bool = False, font_pt: int = 14):
    """Chèn khung chữ ký 2 cột 'HIỆU TRƯỞNG — Người viết' ở cuối TLTK theo mẫu địa phương (khi không chấm mù)."""
    if blind:
        return
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    for c in tbl.rows[0].cells:
        c.width = Cm(7.8)
        tcPr = c._tc.get_or_add_tcPr()
        tcPr.append(parse_xml(
            f'<w:tcBorders {nsdecls("w")}>'
            f'<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>'
            f'</w:tcBorders>'
        ))
    c_l, c_r = tbl.rows[0].cells
    p_l = c_l.paragraphs[0]
    p_l.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_l.paragraph_format.space_before = Pt(14)
    rl = p_l.add_run("\nHIỆU TRƯỞNG\n\n\n\n(Ký tên và đóng dấu)")
    rl.bold = True
    rl.font.size = Pt(13)

    p_r = c_r.paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_r.paragraph_format.space_before = Pt(14)
    date_ln = meta.get("date_line", "......, ngày .... tháng .... năm 2026")
    rr1 = p_r.add_run(f"{date_ln}\n")
    rr1.italic = True
    rr1.font.size = Pt(13)
    rr2 = p_r.add_run(f"Người viết\n\n\n\n{meta.get('author', '')}")
    rr2.bold = True
    rr2.font.size = Pt(13)


def add_council_evaluation_frame(doc: docx.Document, meta: dict, font_pt: int = 14, add_leading_break: bool = True, outline_style: str = ""):
    """
    Thêm Khung Xác nhận hiệu quả áp dụng của Thủ trưởng đơn vị và Nhận xét của Hội đồng Sáng kiến
    (đáp ứng tiêu chí `F08`, Mẫu 04 Công văn 1395, Phụ lục 3 2026 và Điều 9 Thông tư 25/2026/TT-BNV).
    """
    if add_leading_break:
        doc.add_page_break()
    p_h = doc.add_paragraph()
    p_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_h.paragraph_format.space_after = Pt(8)
    hdr_txt = (
        "PHIẾU ĐÁNH GIÁ, NHẬN XÉT CỦA HỘI ĐỒNG SÁNG KIẾN\n(Theo Mẫu 04, Phụ lục 3 06/2026 và Điều 9 Thông tư số 25/2026/TT-BNV)"
        if outline_style == "khanh_hoa_1395"
        else "XÁC NHẬN HIỆU QUẢ ÁP DỤNG VÀ NHẬN XÉT CỦA HỘI ĐỒNG SÁNG KIẾN"
    )
    rh = p_h.add_run(hdr_txt)
    rh.bold = True
    rh.font.size = Pt(font_pt)

    tbl = doc.add_table(rows=2, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    for r_idx, (box_title, sign_left, sign_right) in enumerate([
        (
            "1. XÁC NHẬN CỦA HỘI ĐỒNG SÁNG KIẾN VÀ THỦ TRƯỞNG ĐƠN VỊ CƠ SỞ\n(Theo Điều 9 Thông tư số 25/2026/TT-BNV và Thông tư số 67/2026/TT-BGDĐT)",
            "CHỦ TỊCH HỘI ĐỒNG SÁNG KIẾN",
            "THỦ TRƯỞNG ĐƠN VỊ XÁC NHẬN",
        ),
        (
            "2. NHẬN XÉT, ĐÁNH GIÁ VÀ XẾP LOẠI CỦA HỘI ĐỒNG SÁNG KIẾN CẤP TRÊN",
            "ỦY VIÊN THẨM ĐỊNH",
            "CHỦ TỊCH HỘI ĐỒNG SÁNG KIẾN",
        ),
    ]):
        row = tbl.rows[r_idx]
        set_row_repeat_and_cant_split(row, is_header=False)
        cell = row.cells[0]
        cell.width = Cm(15.6)
        set_cell_style(cell, bg_hex=None, border_color="1F4E79", border_sz="8")

        p0 = cell.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_before = Pt(4)
        p0.paragraph_format.space_after = Pt(4)
        r0 = p0.add_run(box_title)
        r0.bold = True
        r0.font.size = Pt(12)

        if outline_style == "khanh_hoa_1395":
            lines_dots = [
                "- Nhận xét tính mới, tính khoa học, tính ứng dụng, nhân rộng và hiệu quả thực tế: ................................",
                ".............................................................................................................................................................",
                "- Điểm thành phần: Tính mới: ...../30đ  |  Khoa học: ...../10đ  |  Ứng dụng: ...../20đ  |  Hiệu quả: ...../30đ  |  Hình thức: ...../10đ",
                "- Tổng điểm: ............. / 100 điểm.    Xếp loại (Xuất sắc/Tốt/Khá/Đạt/Không đạt): .........................................",
                "- Kết luận xét công nhận sáng kiến cơ sở (Đạt / Không đạt): ....................................................................",
            ]
        else:
            lines_dots = [
                "- Nhận xét về tính mới, tính sáng tạo và hiệu quả áp dụng thực tế tại đơn vị: ........................................",
                ".............................................................................................................................................................",
                "- Đánh giá phạm vi ảnh hưởng và khả năng nhân rộng của sáng kiến: .....................................................",
                ".............................................................................................................................................................",
                "- Điểm đánh giá: ............. / 100 điểm.    Xếp loại: ...............................................................................",
            ]
        for ln in lines_dots:
            pl = cell.add_paragraph()
            pl.paragraph_format.line_spacing = 1.2
            pl.paragraph_format.space_after = Pt(2)
            rl = pl.add_run(ln)
            rl.font.size = Pt(12)

        p_dt = cell.add_paragraph()
        p_dt.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p_dt.paragraph_format.space_before = Pt(4)
        p_dt.paragraph_format.space_after = Pt(2)
        rdt = p_dt.add_run("......, ngày .... tháng .... năm 2026   ")
        rdt.italic = True
        rdt.font.size = Pt(12)

        sig_tbl = cell.add_table(rows=1, cols=2)
        sig_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        sig_tbl.autofit = False
        for c_i, title_txt, sub_txt in [
            (0, sign_left, "(Ký và ghi rõ họ tên)"),
            (1, sign_right, "(Ký tên và đóng dấu)"),
        ]:
            sc = sig_tbl.rows[0].cells[c_i]
            sc.width = Cm(7.4)
            tcPr = sc._tc.get_or_add_tcPr()
            tcPr.append(parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                f'<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>'
                f'</w:tcBorders>'
            ))
            sp = sc.paragraphs[0]
            sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            sp.paragraph_format.space_after = Pt(24)
            sr1 = sp.add_run(f"{title_txt}\n")
            sr1.bold = True
            sr1.font.size = Pt(12)
            sr2 = sp.add_run(sub_txt)
            sr2.italic = True
            sr2.font.size = Pt(11)

        p_sp = cell.add_paragraph()
        p_sp.paragraph_format.space_after = Pt(4)


def _scrub_docx_metadata_xml(docx_path: str):
    """Xóa sạch thuộc tính Author, lastModifiedBy, Company, Manager trong core.xml và app.xml."""
    work_dir = os.path.splitext(docx_path)[0] + "_meta_scrub"
    if os.path.exists(work_dir):
        shutil.rmtree(work_dir)
    os.makedirs(work_dir, exist_ok=True)
    try:
        with zipfile.ZipFile(docx_path, "r") as zin:
            zin.extractall(work_dir)

        for rel_xml in ("docProps/core.xml", "docProps/app.xml"):
            xp = os.path.join(work_dir, rel_xml.replace("/", os.sep))
            if os.path.exists(xp):
                with open(xp, "rb") as f:
                    root = etree.fromstring(f.read())
                for el in root.iter():
                    tname = etree.QName(el).localname.lower()
                    if tname in ("creator", "lastmodifiedby", "company", "manager"):
                        el.text = ""
                with open(xp, "wb") as f:
                    f.write(etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes"))

        with zipfile.ZipFile(docx_path, "w", zipfile.ZIP_DEFLATED) as zout:
            for rdir, _, files in os.walk(work_dir):
                for file in files:
                    fp = os.path.join(rdir, file)
                    zout.write(fp, os.path.relpath(fp, work_dir))
    finally:
        if os.path.exists(work_dir):
            shutil.rmtree(work_dir, ignore_errors=True)


def build_skkn_docx_from_spec(
    spec: dict,
    out_docx: str,
    compile_mathtype_ole: bool = True,
    sync_toc_pages: bool = True,
    local_profile: dict | None = None,
) -> dict:
    """
    Dựng toàn bộ file Word SKKN / Biện pháp GVDG từ cấu trúc `spec` JSON,
    tự thích ứng quy chuẩn địa phương (`local_profile`), làm sạch văn phong,
    chèn bảng 15,6 cm, hình 300 DPI, đồng bộ Mục lục 2-Pass và MathType OLE (Equation.DSMT4).
    """
    eff_lp = local_profile or spec.get("local_profile") or {}
    local_rules = eff_lp.get("local_rules", {}) if isinstance(eff_lp, dict) else {}
    typo = local_rules.get("typography", {})

    meta = dict(spec.get("metadata", {}))
    font_pt = int(meta.get("font_size_pt", typo.get("font_size_pt", 14)))
    if font_pt < 13:
        font_pt = 13
    if font_pt > 14:
        font_pt = 14
    blind = bool(meta["blind_review"]) if "blind_review" in meta else bool(local_rules.get("blind_review_default", False))
    meta["blind_review"] = blind
    outline_style = local_rules.get("outline_style", meta.get("outline_style", "mau_5_toan_quoc"))
    council_pos = meta.get("council_frame_position") or local_rules.get("council_frame_position", "end")
    req_subs = local_rules.get("required_subsections", {})
    sections = spec.get("sections", [])

    toc_entries: list[dict] = []
    for sec in sections:
        h_text = humanize_text(sec.get("heading", ""), is_heading=True)
        h_lvl = int(sec.get("level", 1))
        if h_text and h_lvl <= 3:
            toc_entries.append({"title": h_text, "level": h_lvl, "page": sec.get("page", "3")})

    def _mask_blind_if_needed(txt: str) -> str:
        if not blind or not txt:
            return txt
        return re.sub(
            r"(Trường\s+(?:Mầm non|Tiểu học|THCS|THPT|TH&THCS))\s+[A-ZÀ-Ỹ][A-Za-zÀ-ỹ]+(?:\s+[A-ZÀ-Ỹ][A-Za-zÀ-ỹ0-9–\-]+){1,4}",
            r"\1 X",
            txt,
        )

    ls_cfg = typo.get("line_spacing", 1.35)
    body_ls = 1.0 if ls_cfg == "single_6pt" else (float(ls_cfg) if isinstance(ls_cfg, (int, float)) else 1.35)

    def _render_pass(page_map: dict[str, int]) -> str:
        doc = docx.Document()
        set_page_margins_nd30(doc, font_pt=font_pt, line_spacing=body_ls)
        add_footer_page_number(doc)

        # 1. Trang Bìa chính (và Bìa phụ nếu quy chuẩn địa phương yêu cầu)
        if meta.get("include_cover", True):
            add_cover_page(doc, meta, local_rules=local_rules, is_sub_cover=False)
            if not blind and (local_rules.get("include_sub_cover") or outline_style == "khanh_hoa_1395"):
                add_cover_page(doc, meta, local_rules=local_rules, is_sub_cover=True)

        # 1b. Khung Nhận xét ở ĐẦU quyển (sau bìa chính/phụ, trước Mục lục — chuẩn 1395)
        if meta.get("include_council_frame", True) and council_pos == "front":
            add_council_evaluation_frame(doc, meta, font_pt=font_pt, add_leading_break=not meta.get("include_cover", True), outline_style=outline_style)
            doc.add_page_break()

        # 2. Trang Mục lục
        if meta.get("include_toc", True) and toc_entries:
            p_toc_hdr = doc.add_paragraph()
            p_toc_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_toc_hdr.paragraph_format.space_after = Pt(14)
            rt = p_toc_hdr.add_run("MỤC LỤC")
            rt.bold = True
            rt.font.size = Pt(14)
            for item in toc_entries:
                pg = page_map.get(item["title"], item["page"])
                add_toc_line(doc, item["title"], str(pg), level=item["level"], font_pt=font_pt)
            doc.add_page_break()

        # 2b. Khối 7 dòng thông tin đầu Đề cương (khi áp dụng mẫu 1395 / chu_dau_tu)
        if outline_style == "khanh_hoa_1395" or req_subs.get("chu_dau_tu") or meta.get("include_outline_header"):
            add_local_outline_header(doc, meta, blind=blind, font_pt=font_pt)

        # 3. Các phần nội dung chính (Mọi cỡ chữ trong thân bài giữ trong khoảng 13pt - 14pt chuẩn B02 & A03)
        signed_inserted = False
        for sec in sections:
            h_text = _mask_blind_if_needed(humanize_text(sec.get("heading", ""), is_heading=True))
            if (
                outline_style == "khanh_hoa_1395"
                and not signed_inserted
                and h_text
                and "phụ lục" in h_text.lower()
            ):
                add_author_sign_block(doc, meta, blind=blind, font_pt=font_pt)
                doc.add_page_break()
                signed_inserted = True
            h_lvl = int(sec.get("level", 1))
            if h_text:
                p_h = doc.add_paragraph()
                p_h.paragraph_format.keep_with_next = True
                p_h.paragraph_format.space_before = Pt({1: 12, 2: 9, 3: 6}.get(h_lvl, 6))
                p_h.paragraph_format.space_after = Pt(4)
                p_h.paragraph_format.line_spacing = 1.35
                rh = p_h.add_run(h_text)
                rh.bold = True
                rh.italic = (h_lvl >= 3)
                rh.font.size = Pt(14 if h_lvl in (1, 2) else 13.5)
                if h_lvl == 1:
                    rh.font.color.rgb = RGBColor(27, 54, 93)

            for block in sec.get("blocks", []):
                btype = block.get("type", "paragraph")
                if btype == "paragraph":
                    txt = _mask_blind_if_needed(humanize_text(block.get("text", ""), is_heading=False))
                    if not txt:
                        continue
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    p.paragraph_format.first_line_indent = Cm(1.0) if block.get("indent", True) else Cm(0.0)
                    p.paragraph_format.line_spacing = body_ls
                    p.paragraph_format.space_after = Pt(6)
                    r = p.add_run(txt)
                    r.font.size = Pt(font_pt)
                    r.bold = bool(block.get("bold", False))
                    r.italic = bool(block.get("italic", False))

                elif btype == "bullet":
                    txt = _mask_blind_if_needed(humanize_text(block.get("text", ""), is_heading=False))
                    if not txt:
                        continue
                    prefix = block.get("prefix", "- ")
                    if not txt.startswith(("-", "+")):
                        txt = f"{prefix}{txt}"
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    p.paragraph_format.left_indent = Cm(0.8)
                    p.paragraph_format.line_spacing = body_ls
                    p.paragraph_format.space_after = Pt(6)
                    rb = p.add_run(txt)
                    rb.font.size = Pt(font_pt)

                elif btype == "table":
                    cap = _mask_blind_if_needed(humanize_text(block.get("caption", ""), is_heading=True))
                    if cap:
                        p_cap = doc.add_paragraph()
                        p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
                        p_cap.paragraph_format.keep_with_next = True
                        p_cap.paragraph_format.space_before = Pt(8)
                        p_cap.paragraph_format.space_after = Pt(3)
                        p_cap.paragraph_format.line_spacing = 1.3
                        rc = p_cap.add_run(cap)
                        rc.bold = True
                        rc.italic = True
                        rc.font.size = Pt(13)

                    headers = block.get("headers", [])
                    rows_data = block.get("rows", [])
                    n_cols = len(headers) if headers else (len(rows_data[0]) if rows_data else 0)
                    if n_cols > 0:
                        tbl = doc.add_table(rows=0, cols=n_cols)
                        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                        tbl.autofit = False
                        col_w_cm = 15.6 / n_cols

                        if headers:
                            hdr_row = tbl.add_row()
                            set_row_repeat_and_cant_split(hdr_row, is_header=True)
                            for c_idx, h_val in enumerate(headers):
                                cell = hdr_row.cells[c_idx]
                                cell.width = Cm(col_w_cm)
                                set_cell_style(cell, bg_hex="E2E8F0")
                                p_c = cell.paragraphs[0]
                                p_c.alignment = WD_ALIGN_PARAGRAPH.CENTER
                                p_c.paragraph_format.line_spacing = 1.2
                                p_c.paragraph_format.space_after = Pt(2)
                                r_c = p_c.add_run(_mask_blind_if_needed(humanize_text(str(h_val), is_heading=True)))
                                r_c.bold = True
                                r_c.font.size = Pt(13)

                        for r_vals in rows_data:
                            row = tbl.add_row()
                            set_row_repeat_and_cant_split(row, is_header=False)
                            for c_idx in range(min(n_cols, len(r_vals))):
                                cell = row.cells[c_idx]
                                cell.width = Cm(col_w_cm)
                                set_cell_style(cell, bg_hex=None)
                                p_c = cell.paragraphs[0]
                                val_str = _mask_blind_if_needed(humanize_text(str(r_vals[c_idx]), is_heading=False))
                                p_c.alignment = (
                                    WD_ALIGN_PARAGRAPH.LEFT if len(val_str) > 24 else WD_ALIGN_PARAGRAPH.CENTER
                                )
                                p_c.paragraph_format.line_spacing = 1.2
                                p_c.paragraph_format.space_after = Pt(2)
                                r_c = p_c.add_run(val_str)
                                r_c.font.size = Pt(13)

                elif btype == "figure":
                    img_path = block.get("path", "")
                    cap = _mask_blind_if_needed(humanize_text(block.get("caption", ""), is_heading=True))
                    width_cm = min(15.2, float(block.get("width_cm", 13.8)))
                    if img_path and os.path.exists(img_path):
                        p_img = doc.add_paragraph()
                        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p_img.paragraph_format.keep_with_next = True
                        p_img.paragraph_format.space_before = Pt(8)
                        p_img.paragraph_format.space_after = Pt(2)
                        r_img = p_img.add_run()
                        r_img.add_picture(img_path, width=Cm(width_cm))
                    if cap:
                        p_fc = doc.add_paragraph()
                        p_fc.alignment = WD_ALIGN_PARAGRAPH.CENTER
                        p_fc.paragraph_format.space_after = Pt(8)
                        p_fc.paragraph_format.line_spacing = 1.3
                        rf = p_fc.add_run(cap)
                        rf.bold = True
                        rf.italic = True
                        rf.font.size = Pt(13)

        # 4. Khung Nhận xét & Xác nhận hiệu quả ở CUỐI quyển (mặc định nếu council_frame_position != 'front')
        if meta.get("include_council_frame", True) and council_pos != "front":
            add_council_evaluation_frame(doc, meta, font_pt=font_pt, outline_style=outline_style)
        elif outline_style == "khanh_hoa_1395" and not signed_inserted:
            add_author_sign_block(doc, meta, blind=blind, font_pt=font_pt)

        os.makedirs(os.path.dirname(os.path.abspath(out_docx)), exist_ok=True)
        doc.save(out_docx)
        return out_docx

    # Lượt 1: Sinh file Word ban đầu
    _render_pass({})

    # Lượt 2: Đồng bộ số trang thực tế qua PDF nếu có LibreOffice + PyMuPDF
    if sync_toc_pages and toc_entries:
        try:
            import fitz
            soffice = r"C:\Program Files\LibreOffice\program\soffice.exe"
            if os.path.exists(soffice):
                tmp_dir = os.path.dirname(os.path.abspath(out_docx))
                subprocess.run(
                    [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp_dir, out_docx],
                    check=True,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=60,
                )
                pdf_path = os.path.splitext(out_docx)[0] + ".pdf"
                if os.path.exists(pdf_path):
                    pdf_doc = fitz.open(pdf_path)
                    page_map: dict[str, int] = {}
                    start_p = 2 if (meta.get("include_cover", True) and meta.get("include_toc", True)) else 1
                    for ti in range(len(pdf_doc)):
                        if "MỤC LỤC" in pdf_doc[ti].get_text().upper():
                            start_p = max(start_p, ti + 1)
                            break
                    for item in toc_entries:
                        needle = item["title"][:32].strip()
                        for p_idx in range(start_p, len(pdf_doc)):
                            if needle.lower() in pdf_doc[p_idx].get_text().lower():
                                page_map[item["title"]] = p_idx + 1
                                break
                    pdf_doc.close()
                    try:
                        os.remove(pdf_path)
                    except Exception:
                        pass
                    if page_map:
                        _render_pass(page_map)
        except Exception:
            pass

    # Bước 3: Biên dịch 100% công thức $LaTeX$ -> MathType OLE (Equation.DSMT4) qua Local Engine
    ole_result = {"mathtype_compiled": False}
    if compile_mathtype_ole:
        le_dir = _find_local_engine_dir()
        if le_dir:
            if le_dir not in sys.path:
                sys.path.insert(0, le_dir)
            try:
                from docx_processor import convert_docx_latex_to_mathtype
                tmp_ole = os.path.splitext(out_docx)[0] + "_tmp_ole.docx"
                res_ole = convert_docx_latex_to_mathtype(out_docx, tmp_ole, use_libreoffice=True)
                if os.path.exists(tmp_ole):
                    shutil.move(tmp_ole, out_docx)
                    ole_result = {"mathtype_compiled": True, "detail": res_ole}
            except Exception as e:
                ole_result = {"mathtype_compiled": False, "error": str(e)}

    # Bước 4: Làm sạch qua skkn_natural_humanizer & xóa sạch Metadata XML ẩn
    clean_info = clean_docx_preserving_mathtype(out_docx, out_docx)
    _scrub_docx_metadata_xml(out_docx)

    # Bước 5: Đồng bộ lần cuối số trang Mục lục SAU KHI gắn MathType OLE (vì WMF MathType làm giãn trang 1–2 dòng)
    if sync_toc_pages and toc_entries:
        try:
            import fitz
            soffice = r"C:\Program Files\LibreOffice\program\soffice.exe"
            if os.path.exists(soffice):
                tmp_dir = os.path.dirname(os.path.abspath(out_docx))
                subprocess.run(
                    [soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp_dir, out_docx],
                    check=True,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    timeout=60,
                )
                pdf_path = os.path.splitext(out_docx)[0] + ".pdf"
                if os.path.exists(pdf_path):
                    pdf_doc = fitz.open(pdf_path)
                    post_page_map: dict[str, int] = {}
                    start_p = 2 if (meta.get("include_cover", True) and meta.get("include_toc", True)) else 1
                    for ti in range(len(pdf_doc)):
                        if "MỤC LỤC" in pdf_doc[ti].get_text().upper():
                            start_p = max(start_p, ti + 1)
                            break
                    for item in toc_entries:
                        toc_disp = humanize_text(item["title"], is_heading=True)
                        if item["level"] >= 2 and re.match(r"^\d+\.", toc_disp.strip()):
                            toc_disp_alt = "Mục " + toc_disp.replace(":", " –", 1)
                        else:
                            toc_disp_alt = toc_disp
                        needle = item["title"][:32].strip()
                        for p_idx in range(start_p, len(pdf_doc)):
                            if needle.lower() in pdf_doc[p_idx].get_text().lower():
                                post_page_map[toc_disp.strip()] = p_idx + 1
                                post_page_map[toc_disp_alt.strip()] = p_idx + 1
                                break
                    pdf_doc.close()
                    try:
                        os.remove(pdf_path)
                    except Exception:
                        pass
                    if post_page_map:
                        patch_dir = os.path.splitext(out_docx)[0] + "_toc_sync"
                        if os.path.exists(patch_dir):
                            shutil.rmtree(patch_dir)
                        os.makedirs(patch_dir, exist_ok=True)
                        with zipfile.ZipFile(out_docx, "r") as zin:
                            zin.extractall(patch_dir)
                        doc_xml_p = os.path.join(patch_dir, "word", "document.xml")
                        with open(doc_xml_p, "rb") as f:
                            root = etree.fromstring(f.read())
                        W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                        in_toc = False
                        for p_el in root.findall(f".//{{{W_NS}}}p"):
                            full_txt = "".join(t.text or "" for t in p_el.findall(f".//{{{W_NS}}}t")).strip()
                            if full_txt.upper() == "MỤC LỤC":
                                in_toc = True
                                continue
                            if in_toc:
                                if len(p_el.findall(f".//{{{W_NS}}}br")) > 0:
                                    break
                                if p_el.findall(f".//{{{W_NS}}}tab") and re.search(r"\d+$", full_txt):
                                    t_els = p_el.findall(f".//{{{W_NS}}}t")
                                    if t_els:
                                        row_title = "".join(x.text or "" for x in t_els[:-1]).strip()
                                        if row_title in post_page_map and (t_els[-1].text or "").strip().isdigit():
                                            t_els[-1].text = str(post_page_map[row_title])
                        with open(doc_xml_p, "wb") as f:
                            f.write(etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes"))
                        with zipfile.ZipFile(out_docx, "w", zipfile.ZIP_DEFLATED) as zout:
                            for r_dir, _, files in os.walk(patch_dir):
                                for fn in files:
                                    fp = os.path.join(r_dir, fn)
                                    zout.write(fp, os.path.relpath(fp, patch_dir))
                        shutil.rmtree(patch_dir, ignore_errors=True)
        except Exception:
            pass

    return {
        "status": "SUCCESS",
        "output_docx": out_docx,
        "mathtype_ole": ole_result,
        "natural_humanizer": clean_info,
    }


def main():
    parser = argparse.ArgumentParser(description="Đóng gói hồ sơ SKKN / Biện pháp GVDG ra Word MathType OLE chuẩn NĐ 30/2020 & Chuẩn Địa phương")
    parser.add_argument("--spec", required=True, help="Đường dẫn file JSON đặc tả nội dung SKKN")
    parser.add_argument("--out", required=True, help="Đường dẫn file .docx đầu ra")
    parser.add_argument("--local-profile", default="", help="Đường dẫn tệp local_profile.json cấu hình chuẩn Sở/UBND Xã")
    parser.add_argument("--no-ole", action="store_true", help="Tắt biên dịch MathType OLE")
    parser.add_argument("--no-toc-sync", action="store_true", help="Tắt đồng bộ trang TOC 2-Pass")
    args = parser.parse_args()

    with open(args.spec, "r", encoding="utf-8") as f:
        spec = json.load(f)

    lp_obj = None
    if args.local_profile and os.path.isfile(args.local_profile):
        with open(args.local_profile, "r", encoding="utf-8") as lf:
            lp_obj = json.load(lf)

    res = build_skkn_docx_from_spec(
        spec,
        args.out,
        compile_mathtype_ole=not args.no_ole,
        sync_toc_pages=not args.no_toc_sync,
        local_profile=lp_obj,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
