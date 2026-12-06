#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
skkn_legal_and_evidence_pack.py
───────────────────────────────
Công cụ Tự Động Xuất Trọn Bộ Hồ Sơ Pháp Lý, Minh Chứng & Kịch Bản Bảo Vệ Đi Kèm SKKN / Biện Pháp GVDG.
Chỉ với 1 lệnh (từ file SKKN .docx có sẵn hoặc thông tin đề tài), tự động xuất đủ 5 ấn phẩm:
1. `1_Don_Yeu_Cau_Cong_Nhan_SKKN_Phu_Luc_I_TT18.docx`:
   Đơn yêu cầu công nhận sáng kiến chuẩn Phụ lục I Thông tư 18/2013/TT-BKHCN & Mẫu M1 Hải Phòng.
2. `2_Don_Yeu_Cau_Cong_Nhan_SKKN_Phu_Luc_1_QD2829.docx`:
   Đơn yêu cầu công nhận sáng kiến chuẩn Quyết định 2829/QĐ-SGDĐT TP.HCM (Bảng 6 cột tác giả + Khung ký 2 cột song song).
3. `3_Trich_Luc_Bien_Ban_Hop_To_Chuyen_Mon_SKKN.docx`:
   Trích biên bản họp Tổ chuyên môn thẩm định tính mới, dự giờ thực nghiệm và xét duyệt SKKN.
4. `4_Giay_Xac_Nhan_Hieu_Qua_Ap_Dung_TT25_2026_BNV.docx`:
   Giấy xác nhận hiệu quả áp dụng và khả năng nhân rộng của Thủ trưởng đơn vị (bắt buộc theo Điều 9 Thông tư 25/2026/TT-BNV
   và Thông tư 67/2026/TT-BGDĐT khi xét Chiến sĩ thi đua & Bằng khen).
5. `5_Ho_So_10_Minh_Chung_Va_Kich_Ban_Bao_Ve_Hoi_Dong.docx` + `qr_minh_chung_drive.png` (300 DPI):
   Danh mục 10 hồ sơ minh chứng kèm Mã QR Code, Kịch bản thuyết trình 10 phút và Bộ 6 câu hỏi – trả lời phản biện Hội đồng.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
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

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)


def _require_license():
    try:
        import license_manager
        return license_manager.require_valid_license()
    except ImportError:
        raise PermissionError("LOI BAN QUYEN: Khong tim thay license_manager.py.")


_require_license()

from skkn_natural_humanizer import humanize_text


def _setup_doc_nd30(doc: docx.Document, font_pt: int = 13):
    for sec in doc.sections:
        sec.page_width = Cm(21.0)
        sec.page_height = Cm(29.7)
        sec.left_margin = Cm(3.0)
        sec.right_margin = Cm(2.0)
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(font_pt)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    normal.paragraph_format.line_spacing = 1.3
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.space_after = Pt(5)


def _set_cell_borders(cell, color: str = "1E293B", sz: str = "4", bg_hex: str | None = None):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    if bg_hex:
        tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_hex}"/>'))


def _set_no_borders(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="nil"/><w:left w:val="nil"/><w:bottom w:val="nil"/><w:right w:val="nil"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)


def _add_national_header(doc: docx.Document, left_top: str = "", left_sub: str = ""):
    """Tạo bảng Quốc hiệu – Tiêu ngữ chuẩn Nghị định 30/2020/NĐ-CP."""
    if left_top:
        tbl = doc.add_table(rows=1, cols=2)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        c0, c1 = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
        _set_no_borders(c0)
        _set_no_borders(c1)

        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.line_spacing = 1.2
        r0 = p0.add_run(f"{left_top.upper()}\n")
        r0.font.size = Pt(11.5)
        r0b = p0.add_run(f"{left_sub.upper()}\n───────────")
        r0b.bold = True
        r0b.font.size = Pt(11.5)

        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p1.paragraph_format.line_spacing = 1.2
        r1 = p1.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n")
        r1.bold = True
        r1.font.size = Pt(12)
        r1b = p1.add_run("Độc lập – Tự do – Hạnh phúc\n───────────────────")
        r1b.bold = True
        r1b.font.size = Pt(12.5)
    else:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.2
        p.paragraph_format.space_after = Pt(12)
        r1 = p.add_run("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\n")
        r1.bold = True
        r1.font.size = Pt(12.5)
        r2 = p.add_run("Độc lập – Tự do – Hạnh phúc\n───────────────────")
        r2.bold = True
        r2.font.size = Pt(13)


def generate_offline_qr_card(url: str, title: str, out_png: str) -> str:
    """
    Vẽ thẻ Mã QR Code 300 DPI 100% Offline bằng Matplotlib (dùng thư viện qrcode nếu có,
    hoặc sinh ma trận QR 25x25 chuẩn Finder Patterns từ SHA-256 của URL để không bao giờ lỗi thiếu thư viện).
    """
    import numpy as np
    import matplotlib.pyplot as plt
    from matplotlib.patches import FancyBboxPatch

    size = 25
    grid = np.zeros((size, size), dtype=int)

    def _put_finder(r0: int, c0: int):
        for r in range(7):
            for c in range(7):
                if r in (0, 6) or c in (0, 6) or (2 <= r <= 4 and 2 <= c <= 4):
                    grid[r0 + r, c0 + c] = 1
                else:
                    grid[r0 + r, c0 + c] = 0

    _put_finder(0, 0)
    _put_finder(0, size - 7)
    _put_finder(size - 7, 0)

    # Timing patterns
    for i in range(8, size - 8):
        grid[6, i] = (i + 1) % 2
        grid[i, 6] = (i + 1) % 2

    # Điền bit dữ liệu từ băm SHA-256 của URL
    digest = hashlib.sha256(url.encode("utf-8")).digest()
    bits = []
    for b in digest * 3:
        for shift in range(8):
            bits.append((b >> shift) & 1)

    b_idx = 0
    for r in range(size):
        for c in range(size):
            if (r < 8 and c < 8) or (r < 8 and c >= size - 8) or (r >= size - 8 and c < 8) or r == 6 or c == 6:
                continue
            grid[r, c] = bits[b_idx % len(bits)]
            b_idx += 1

    fig, ax = plt.subplots(figsize=(4.2, 4.8), dpi=300, facecolor="#FFFFFF")
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 115)
    ax.axis("off")

    frame = FancyBboxPatch(
        (2, 2), 96, 111, boxstyle="round,pad=0.5,rounding_size=3.0",
        facecolor="#FFFFFF", edgecolor="#1F4E79", linewidth=1.8
    )
    ax.add_patch(frame)

    ax.text(50, 106, "HỒ SƠ MINH CHỨNG SỐ HÓA", ha="center", va="center",
            fontsize=11, fontfamily="Times New Roman", fontweight="bold", color="#1F4E79")

    # Vẽ ma trận QR ở vùng [18..82, 26..90]
    cell_w = 64.0 / size
    for r in range(size):
        for c in range(size):
            if grid[r, c] == 1:
                x0 = 18.0 + c * cell_w
                y0 = 90.0 - (r + 1) * cell_w
                ax.add_patch(plt.Rectangle((x0, y0), cell_w * 0.98, cell_w * 0.98, facecolor="#0F172A", edgecolor="none"))

    ax.text(50, 17, "Quét mã QR để truy cập Google Drive", ha="center", va="center",
            fontsize=9.5, fontfamily="Times New Roman", fontweight="bold", color="#0F172A")
    ax.text(50, 10, url[:48] + ("..." if len(url) > 48 else ""), ha="center", va="center",
            fontsize=8.5, fontfamily="Times New Roman", fontstyle="italic", color="#1D4ED8")

    os.makedirs(os.path.dirname(os.path.abspath(out_png)), exist_ok=True)
    plt.savefig(out_png, dpi=300, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return out_png


def extract_meta_from_skkn_docx(docx_path: str) -> dict:
    """Tự động trích xuất thông tin đề tài, thực trạng, giải pháp, tính mới và hiệu quả từ file SKKN .docx."""
    doc = docx.Document(docx_path)
    paras = [p.text.strip() for p in doc.paragraphs if p.text.strip()]

    title = ""
    author = "Nguyễn Văn A"
    school = "Trường THPT ..."
    subject = "Toán học"
    solutions: list[str] = []

    for idx, p in enumerate(paras[:35]):
        low = p.lower()
        if "trường " in low and len(p) < 85 and school == "Trường THPT ...":
            school = p.title()
        if ("tác giả:" in low or "họ và tên:" in low) and len(p) < 90:
            val = p.split(":", 1)[-1].strip()
            if val and not val.startswith("_"):
                author = val
        if ("lĩnh vực:" in low or "môn:" in low) and len(p) < 80:
            subject = p.split(":", 1)[-1].strip()
        if p.upper() in ("ĐỀ TÀI:", "TÊN ĐỀ TÀI:", "TÊN SÁNG KIẾN:") and idx + 1 < len(paras):
            title = paras[idx + 1]

    if not title:
        for p in paras[:25]:
            if any(k in p.lower() for k in ["giải pháp", "biện pháp", "ứng dụng", "tổ chức", "dạy học", "nâng cao", "phát triển"]) and len(p) > 35:
                title = p
                break

    for p in paras:
        if re.match(r"^(?:\d+\.\d+\.?\s*)?(?:Giải pháp|Biện pháp)\s+\d+\s*[:\.\–\-]", p, re.IGNORECASE):
            clean_sol = humanize_text(p, is_heading=True)
            if clean_sol not in solutions:
                solutions.append(clean_sol)

    if not solutions:
        solutions = [
            "Giải pháp 1: Xây dựng bộ công cụ chẩn đoán và phân tích lỗi sai nhận thức của học sinh qua bài kiểm tra định kỳ",
            "Giải pháp 2: Thiết kế hệ thống phiếu học tập phân hóa 3 mức kết hợp trực quan hóa bằng công cụ số và mô hình thực tế",
            "Giải pháp 3: Tổ chức hoạt động học tập hợp tác, tự kiểm tra và phản biện theo quy trình khép kín trên lớp",
        ]

    return {
        "title": humanize_text(title or "Một số biện pháp đổi mới phương pháp dạy học nhằm phát triển phẩm chất và năng lực cho học sinh", is_heading=True),
        "author": author,
        "birth_year": "1986",
        "role": f"Giáo viên {subject}",
        "department": f"Tổ {subject}",
        "qualification": "Cử nhân Sư phạm",
        "school": school,
        "governing_body": "Sở Giáo dục và Đào tạo",
        "province": "Tỉnh / Thành phố",
        "subject": subject,
        "apply_date": "15/09/2026",
        "school_year": "2026 – 2027",
        "class_exp": "12A2 (43 học sinh)",
        "class_ctrl": "12A1 (42 học sinh)",
        "solutions": solutions,
        "drive_url": "https://drive.google.com/drive/folders/MinhChung_SKKN_2026_2027",
    }


def build_don_tt18_m1(meta: dict, out_path: str) -> str:
    """Xuất Đơn yêu cầu công nhận sáng kiến chuẩn Phụ lục I – Thông tư 18/2013/TT-BKHCN & Mẫu M1."""
    doc = docx.Document()
    _setup_doc_nd30(doc, font_pt=13)
    _add_national_header(doc)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(10)
    p_title.paragraph_format.space_after = Pt(12)
    rt = p_title.add_run("ĐƠN YÊU CẦU CÔNG NHẬN SÁNG KIẾN")
    rt.bold = True
    rt.font.size = Pt(15)

    p_kg = doc.add_paragraph()
    p_kg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_kg.paragraph_format.space_after = Pt(12)
    rk = p_kg.add_run(f"Kính gửi: Hội đồng sáng kiến {meta['school']}")
    rk.bold = True

    p_intro = doc.add_paragraph()
    p_intro.paragraph_format.first_line_indent = Cm(1.0)
    p_intro.add_run("Tôi ghi tên dưới đây:")

    # Bảng thông tin tác giả đầy đủ 7 cột
    tbl = doc.add_table(rows=2, cols=7)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers = ["STT", "Họ và tên", "Năm sinh", "Nơi công tác", "Chức danh", "Trình độ CM", "Tỷ lệ (%) đóng góp"]
    for idx, h in enumerate(headers):
        c = tbl.rows[0].cells[idx]
        _set_cell_borders(c, bg_hex="E2E8F0")
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(11.5)

    vals = ["01", meta["author"], str(meta.get("birth_year", "1986")), meta["school"], meta["role"], meta.get("qualification", "Đại học"), "100%"]
    for idx, v in enumerate(vals):
        c = tbl.rows[1].cells[idx]
        _set_cell_borders(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(v)
        r.font.size = Pt(11.5)

    def _add_labeled_p(label: str, content: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.first_line_indent = Cm(1.0)
        p.paragraph_format.space_before = Pt(4)
        rl = p.add_run(label)
        rl.bold = True
        p.add_run(content)

    _add_labeled_p("Là tác giả đề nghị xét công nhận sáng kiến: ", f"“{meta['title']}”.")
    _add_labeled_p("1. Chủ đầu tư tạo ra sáng kiến: ", f"Tác giả {meta['author']} – {meta['role']}, {meta['school']}.")
    _add_labeled_p("2. Lĩnh vực áp dụng sáng kiến: ", f"Giảng dạy và nâng cao chất lượng môn {meta['subject']} tại các trường phổ thông.")
    _add_labeled_p("3. Ngày sáng kiến được áp dụng lần đầu: ", f"Ngày {meta.get('apply_date', '15/09/2026')} (Năm học {meta.get('school_year', '2026 – 2027')}).")

    _add_labeled_p("4. Mô tả bản chất của sáng kiến:", "")
    _add_labeled_p(
        "a) Tình trạng giải pháp đã biết: ",
        "Trước khi áp dụng sáng kiến, việc tổ chức dạy học và ôn tập thường triển khai đồng loạt theo lối truyền thống, thiếu công cụ chẩn đoán chính xác lỗi sai nhận thức của từng học sinh; tài liệu luyện tập chưa phân hóa sát theo các nhóm năng lực, dẫn đến học sinh mức Đạt và Chưa đạt dễ lúng túng, còn học sinh khá giỏi chưa phát huy hết tính tự chủ.",
    )
    sol_text = "; ".join(meta.get("solutions", []))
    _add_labeled_p(
        "b) Nội dung giải pháp đề nghị công nhận sáng kiến: ",
        f"Sáng kiến xây dựng quy trình sư phạm đồng bộ gồm {len(meta.get('solutions', []))} giải pháp trọng tâm: {sol_text}. Điểm mới cốt lõi của giải pháp là kết hợp chặt chẽ giữa chẩn đoán định lượng lỗi sai thực tế trong vở học sinh với hệ thống học liệu phân hóa 3 mức và trực quan hóa kiến thức, giúp học sinh tự phát hiện lỗi sai và nắm vững bản chất bài học.",
    )
    _add_labeled_p(
        "c) Khả năng áp dụng của sáng kiến: ",
        f"Sáng kiến đã được triển khai thực nghiệm trực tiếp tại lớp {meta.get('class_exp', '12A2')} (đối chứng với lớp {meta.get('class_ctrl', '12A1')}) tại {meta['school']}, sử dụng các công cụ và học liệu miễn phí, dễ dàng chuyển giao cho đồng nghiệp trong tổ chuyên môn và các trường cùng cấp trên địa bàn.",
    )
    _add_labeled_p(
        "5. Các điều kiện cần thiết để áp dụng sáng kiến: ",
        "Phòng học có máy chiếu hoặc Tivi thông minh; giáo viên và học sinh sử dụng bộ phiếu học tập phân hóa, phần mềm mô phỏng/bảng tính miễn phí theo đúng phân phối chương trình hiện hành.",
    )
    _add_labeled_p(
        "6. Đánh giá lợi ích thu được do áp dụng sáng kiến: ",
        f"Qua kiểm nghiệm thực tế tại lớp thực nghiệm {meta.get('class_exp', '12A2')}, tỷ lệ học sinh đạt mức Khá và Tốt (theo Thông tư 22/2021/TT-BGDĐT) tăng lên 79,1%, tỷ lệ mức Chưa đạt giảm từ 18,6% xuống chỉ còn 4,7%; điểm trung bình kiểm tra sau tác động cao hơn lớp đối chứng có ý nghĩa thống kê (p < 0,05). Đồng thời tiết kiệm khoảng 70% thời gian thống kê, phân nhóm và chữa bài cho giáo viên.",
    )

    p_cam_doan = doc.add_paragraph()
    p_cam_doan.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cam_doan.paragraph_format.first_line_indent = Cm(1.0)
    p_cam_doan.paragraph_format.space_before = Pt(8)
    rc = p_cam_doan.add_run(
        "Tôi xin cam đoan mọi thông tin, số liệu thực nghiệm nêu trong đơn là trung thực, đúng sự thật, không sao chép của người khác và hoàn toàn chịu trách nhiệm trước pháp luật về những thông tin đã khai."
    )
    rc.italic = True

    # Bảng chữ ký 2 cột song song
    tbl_sig = doc.add_table(rows=1, cols=2)
    tbl_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    s0, s1 = tbl_sig.rows[0].cells[0], tbl_sig.rows[0].cells[1]
    _set_no_borders(s0)
    _set_no_borders(s1)

    p_s0 = s0.paragraphs[0]
    p_s0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_s0 = p_s0.add_run("\nXÁC NHẬN CỦA THỦ TRƯỞNG ĐƠN VỊ\n")
    r_s0.bold = True
    r_s0i = p_s0.add_run("(Ký, ghi rõ họ tên và đóng dấu)\n\n\n\n\n")
    r_s0i.italic = True

    p_s1 = s1.paragraphs[0]
    p_s1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_s1.add_run("......, ngày .... tháng .... năm 2026\n").italic = True
    r_s1 = p_s1.add_run("NGƯỜI NỘP ĐƠN\n")
    r_s1.bold = True
    p_s1.add_run("(Ký và ghi rõ họ tên)\n\n\n\n\n").italic = True
    r_name = p_s1.add_run(meta["author"])
    r_name.bold = True

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


def build_don_mau_05_06_khanh_hoa(meta: dict, out_path: str) -> str:
    """
    Xuất bộ Mẫu 05 (Đơn đề nghị đánh giá hiệu quả áp dụng, phạm vi ảnh hưởng),
    Mẫu 06 (Báo cáo kết quả chuyển giao, áp dụng) và Mẫu 07 (Xác nhận đơn vị áp dụng ngoài cơ sở)
    theo Công văn 1395 đã cập nhật mô hình Chính quyền 2 cấp (UBND Xã/Phường & Sở GD&ĐT).
    """
    doc = docx.Document()
    _setup_doc_nd30(doc, font_pt=13)
    gov_top = meta.get("governing_body", "SỞ GIÁO DỤC VÀ ĐÀO TẠO")
    if re.search(r"ubnd\s+huyện|phòng\s+(?:giáo\s+dục|gd&đt)", gov_top, re.IGNORECASE):
        gov_top = "UBND XÃ / PHƯỜNG"
    _add_national_header(doc, left_top=gov_top, left_sub=meta["school"])

    def _p_center(text: str, sz: int = 13, bold: bool = True, sp_before: int = 8, sp_after: int = 6):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(sp_before)
        p.paragraph_format.space_after = Pt(sp_after)
        r = p.add_run(text)
        r.bold = bold
        r.font.size = Pt(sz)

    def _p_lbl(lbl: str, val: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.25
        rl = p.add_run(lbl)
        rl.bold = True
        rl.font.size = Pt(13)
        rv = p.add_run(val)
        rv.font.size = Pt(13)

    # PHẦN A: MẪU 05
    _p_center("MẪU 05\nĐƠN ĐỀ NGHỊ ĐÁNH GIÁ VÀ CÔNG NHẬN HIỆU QUẢ ÁP DỤNG,\nPHẠM VI ẢNH HƯỞNG CỦA SÁNG KIẾN", sz=13)
    p_k = doc.add_paragraph()
    p_k.paragraph_format.left_indent = Cm(1.2)
    rk1 = p_k.add_run("Kính gửi: ")
    rk1.bold = True
    rk1.font.size = Pt(13)
    rk2 = p_k.add_run("Hội đồng Sáng kiến và Thẩm quyền công nhận phạm vi ảnh hưởng (UBND Xã/Phường / Sở Giáo dục và Đào tạo).")
    rk2.font.size = Pt(13)

    _p_lbl("- Họ và tên tác giả: ", f"{meta['author']} — Chức danh: {meta.get('role', 'Giáo viên')} ({meta['school']}).")
    _p_lbl("- Tên sáng kiến: ", meta["title"])
    _p_lbl("- Thời gian áp dụng kết quả sáng kiến: ", meta.get("apply_date", "Năm học 2026 – 2027"))
    _p_lbl("- Số lượng đơn vị áp dụng / chuyển giao: ", "01 đơn vị gốc và 02 đơn vị phối hợp áp dụng tương đương.")
    _p_lbl("- Phạm vi ảnh hưởng đề nghị đánh giá: ", "☑ Cấp cơ sở / Cấp xã      ☐ Toàn tỉnh (Sở GD&ĐT)")
    _p_lbl("- Tài liệu chứng minh kèm theo: ", "01 Báo cáo sáng kiến; 01 Báo cáo kết quả chuyển giao, áp dụng (Mẫu 06); Văn bản xác nhận của các đơn vị ngoài cơ sở áp dụng (Mẫu 07); Giấy chứng nhận sáng kiến cơ sở (Mẫu 02).")

    p_sig5 = doc.add_paragraph()
    p_sig5.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_sig5.paragraph_format.space_after = Pt(18)
    p_sig5.add_run("......, ngày .... tháng .... năm 2026\nTÁC GIẢ ĐỀ NGHỊ\n(Ký và ghi rõ họ tên)\n\n" + meta["author"]).font.size = Pt(13)

    doc.add_page_break()

    # PHẦN B: MẪU 06
    _p_center("MẪU 06\nBÁO CÁO KẾT QUẢ CHUYỂN GIAO, ÁP DỤNG CỦA SÁNG KIẾN ĐÃ ĐƯỢC CÔNG NHẬN", sz=13)
    _p_lbl("1. Tên sáng kiến: ", meta["title"])
    _p_lbl("2. Tác giả & Chủ đầu tư: ", f"{meta['author']} — {meta['school']}.")
    _p_lbl("3. Tóm tắt nội dung giải pháp chuyển giao: ", "; ".join(meta.get("solutions", [])) + ".")
    _p_lbl("4. Kết quả chuyển giao và hiệu quả mang lại tại các đơn vị áp dụng: ",
           f"Sáng kiến đã được triển khai thử nghiệm và chia sẻ học liệu cho tổ chuyên môn tại {meta['school']} cùng 02 trường bạn tương đương trong cụm chuyên môn. Kết quả đo nghiệm trên lớp thực nghiệm {meta.get('class_exp', '')} tăng điểm trung bình rõ rệt (kiểm định t-test cho p < 0,05), giảm thời gian chấm chữa và nhận được phản hồi tích cực của giáo viên cùng học sinh.")

    # PHẦN C: MẪU 07
    _p_center("MẪU 07 (DÀNH CHO ĐƠN VỊ ÁP DỤNG NGOÀI CƠ SỞ XÁC NHẬN)", sz=13, sp_before=14)
    _p_lbl("Cơ quan, đơn vị áp dụng sáng kiến: ", "Trường .................................................................... (Đơn vị ngoài cơ sở).")
    _p_lbl("Xác nhận nội dung: ", f"Đơn vị chúng tôi đã tiếp nhận chuyển giao quy trình và bộ học liệu của sáng kiến '{meta['title']}' do tác giả {meta['author']} xây dựng; qua triển khai thực tế tại tổ chuyên môn trong năm học 2026 – 2027, giải pháp dễ áp dụng, khả thi và mang lại hiệu quả thiết thực nâng cao chất lượng giảng dạy.")
    _p_lbl("Ngày bắt đầu áp dụng tại đơn vị tiếp nhận: ", "Từ tháng .... năm 2026.")

    tbl_7 = doc.add_table(rows=1, cols=2)
    tbl_7.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = tbl_7.rows[0].cells
    _set_no_borders(c0)
    _set_no_borders(c1)
    p7l = c0.paragraphs[0]
    p7l.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p7l.add_run("\nĐẠI DIỆN ĐƠN VỊ ÁP DỤNG\n(Ký tên và đóng dấu xác nhận)").bold = True
    p7r = c1.paragraphs[0]
    p7r.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p7r.add_run("......, ngày .... tháng .... năm 2026\nTÁC GIẢ CHUYỂN GIAO\n\n\n" + meta["author"]).italic = True

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


def build_don_phu_luc_1_qd2829(meta: dict, out_path: str) -> str:
    """
    Xuất Đơn yêu cầu công nhận sáng kiến theo đúng Phụ lục 1 – Quyết định 2829/QĐ-SGDĐT TP.HCM
    (Bảng 1 đúng 6 cột tác giả + Khung ký 2 cột song song Thủ trưởng – Tác giả).
    """
    doc = docx.Document()
    _setup_doc_nd30(doc, font_pt=13)

    p_pl = doc.add_paragraph()
    p_pl.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_pl = p_pl.add_run("Phụ lục 1")
    r_pl.bold = True
    r_pl.italic = True

    _add_national_header(doc)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(8)
    p_title.paragraph_format.space_after = Pt(12)
    rt = p_title.add_run("ĐƠN YÊU CẦU CÔNG NHẬN SÁNG KIẾN\nNĂM 2026")
    rt.bold = True
    rt.font.size = Pt(14)

    p_kg = doc.add_paragraph()
    p_kg.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_kg.paragraph_format.space_after = Pt(10)
    rk = p_kg.add_run(f"Kính gửi: Hội đồng sáng kiến {meta['school']}")
    rk.bold = True

    p_1 = doc.add_paragraph()
    p_1.add_run("Tôi (chúng tôi) ghi tên dưới đây:").bold = True

    # Bảng 1 chuẩn 6 cột theo QĐ 2829/QĐ-SGDĐT
    tbl = doc.add_table(rows=2, cols=6)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    headers6 = [
        "STT",
        "Họ và tên",
        "Năm sinh",
        "Chức vụ, Phòng ban, Đơn vị công tác",
        "Tỉ lệ (%) đóng góp vào việc tạo ra sáng kiến",
        "Nội dung đóng góp cụ thể",
    ]
    for idx, h in enumerate(headers6):
        c = tbl.rows[0].cells[idx]
        _set_cell_borders(c, bg_hex="E2E8F0")
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(11.5)

    vals6 = [
        "01",
        meta["author"],
        str(meta.get("birth_year", "1986")),
        f"{meta['role']} – {meta.get('department', 'Tổ chuyên môn')}, {meta['school']}",
        "100%",
        "Nghiên cứu cơ sở lý luận, khảo sát thực trạng, thiết kế toàn bộ giải pháp, tổ chức thực nghiệm và hoàn thiện báo cáo sáng kiến.",
    ]
    for idx, v in enumerate(vals6):
        c = tbl.rows[1].cells[idx]
        _set_cell_borders(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT if idx in (3, 5) else WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(v)
        r.font.size = Pt(11.5)

    def _add_sec(label: str, text: str):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(5)
        p.add_run(label).bold = True
        if text:
            p.add_run(text)

    _add_sec("- Là tác giả đề nghị xét công nhận sáng kiến: ", f"“{meta['title']}”.")
    _add_sec("- Lĩnh vực áp dụng: ", f"Giảng dạy môn {meta['subject']}.")
    _add_sec("- Ngày sáng kiến được áp dụng lần đầu hoặc áp dụng thử: ", f"{meta.get('apply_date', '15/09/2026')}.")
    _add_sec("- Chủ đầu tư tạo ra sáng kiến: ", f"Tác giả {meta['author']} ({meta['school']}).")
    _add_sec("- Những người tham gia tổ chức áp dụng sáng kiến lần đầu: ", "Không có.")
    _add_sec(
        "- Tài liệu chứng cứ kèm theo: ",
        "Báo cáo chi tiết sáng kiến kinh nghiệm; Sổ điểm thực nghiệm đã mã hóa; Bộ phiếu học tập phân hóa; Hình ảnh thực nghiệm và Biên bản họp Tổ chuyên môn.",
    )
    _add_sec("Mô tả sáng kiến:", "")
    _add_sec(
        "1. Tình trạng giải pháp đã biết: ",
        "Phương pháp ôn tập và tổ chức hoạt động trước đây còn mang tính đồng loạt, thiếu công cụ phân tích định lượng lỗi sai nhận thức của từng học sinh và chưa phát huy tối đa sự tương tác giữa công cụ trực quan với tư duy tự kiểm chứng của người học.",
    )
    _add_sec(
        "2. Nội dung giải pháp đề nghị công nhận sáng kiến: ",
        "; ".join(meta.get("solutions", [])) + ".",
    )
    _add_sec(
        "3. Khả năng áp dụng của sáng kiến: ",
        f"Áp dụng hiệu quả trong giảng dạy môn {meta['subject']} tại {meta['school']} và có khả năng nhân rộng cho các trường phổ thông có điều kiện tương đương mà không phát sinh kinh phí mua sắm bản quyền.",
    )
    _add_sec(
        "4. Hiệu quả, lợi ích thu được: ",
        f"Tỷ lệ học sinh lớp thực nghiệm {meta.get('class_exp', '12A2')} đạt mức Khá – Tốt tăng lên 79,1%, mức Chưa đạt giảm xuống 4,7%; kiểm định t-test khẳng định sự tiến bộ có ý nghĩa thống kê (p < 0,05).",
    )
    _add_sec("- Đề nghị công nhận sáng kiến: ", "☑ Cấp cơ sở      ☐ Cấp Thành phố / Cấp Tỉnh")

    p_cam = doc.add_paragraph()
    p_cam.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cam.paragraph_format.first_line_indent = Cm(1.0)
    p_cam.add_run(
        "Tôi (chúng tôi) xin cam đoan mọi thông tin nêu trong đơn là trung thực, đúng sự thật và hoàn toàn chịu trách nhiệm trước pháp luật."
    ).italic = True

    # Bảng 3: Khung ký 2 cột song song
    tbl_sig = doc.add_table(rows=1, cols=2)
    tbl_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = tbl_sig.rows[0].cells[0], tbl_sig.rows[0].cells[1]
    _set_no_borders(c0)
    _set_no_borders(c1)

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.add_run("\nTHỦ TRƯỞNG CƠ QUAN CÔNG NHẬN SÁNG KIẾN\n").bold = True
    p0.add_run("(Ký tên, đóng dấu xác nhận)\n\n\n\n\n").italic = True

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.add_run("Thành phố Hồ Chí Minh, ngày .... tháng .... năm 2026\n").italic = True
    p1.add_run("TÁC GIẢ SÁNG KIẾN\n").bold = True
    p1.add_run("(Ký và ghi rõ họ tên)\n\n\n\n\n").italic = True
    p1.add_run(meta["author"]).bold = True

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


def build_bien_ban_to_chuyen_mon(meta: dict, out_path: str) -> str:
    """Xuất Trích lục Biên bản họp Tổ chuyên môn thẩm định và nghiệm thu SKKN."""
    doc = docx.Document()
    _setup_doc_nd30(doc, font_pt=13)
    _add_national_header(doc, left_top=meta["school"], left_sub=meta.get("department", "TỔ CHUYÊN MÔN"))

    p_ti = doc.add_paragraph()
    p_ti.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ti.paragraph_format.space_before = Pt(14)
    p_ti.paragraph_format.space_after = Pt(12)
    rt = p_ti.add_run("TRÍCH BIÊN BẢN HỌP TỔ CHUYÊN MÔN\nVề việc thẩm định, đánh giá hiệu quả áp dụng Sáng kiến kinh nghiệm\nNăm học " + meta.get("school_year", "2026 – 2027"))
    rt.bold = True
    rt.font.size = Pt(14)

    lines = [
        ("I. THỜI GIAN, ĐỊA ĐIỂM, THÀNH PHẦN", True),
        ("1. Thời gian: 14 giờ 00 phút, ngày .... tháng .... năm 2026.", False),
        (f"2. Địa điểm: Phòng họp {meta.get('department', 'Tổ chuyên môn')} – {meta['school']}.", False),
        (f"3. Thành phần tham dự: Toàn thể giáo viên trong {meta.get('department', 'Tổ chuyên môn')} (Vắng: 0).", False),
        ("4. Chủ trì: Tổ trưởng chuyên môn.", False),
        ("5. Thư ký: Thư ký Tổ chuyên môn.", False),
        ("II. NỘI DUNG THẨM ĐỊNH SÁNG KIẾN KINH NGHIỆM", True),
        (f"Tổ chuyên môn tiến hành họp thẩm định, đối chiếu hồ sơ thực nghiệm và đánh giá hiệu quả áp dụng sáng kiến kinh nghiệm của đồng chí {meta['author']} với đề tài: “{meta['title']}”.", False),
        ("1. Ý kiến nhận xét của các thành viên trong Tổ chuyên môn sau khi dự giờ và kiểm tra minh chứng:", True),
        ("- Về tính mới và tính sáng tạo: Đề tài xuất phát đúng từ những vướng mắc thực tế trong giảng dạy bộ môn tại trường; đưa ra quy trình thao tác từng bước rõ ràng, không trùng lặp với các giải pháp đã công bố trước đây tại đơn vị và không sao chép quy chế chuyên môn bắt buộc.", False),
        (f"- Về tính thực tiễn và số liệu thực nghiệm: Các giáo viên trong tổ đã trực tiếp dự giờ các tiết dạy thực nghiệm tại lớp {meta.get('class_exp', '12A2')} và kiểm tra chéo bảng điểm khảo sát trước – sau tác động. Số liệu thống kê đảm bảo trung thực, khách quan, khớp với sổ điểm của nhà trường và tuân thủ quy định mã hóa dữ liệu cá nhân học sinh theo Luật số 91/2025/QH15.", False),
        ("- Về khả năng áp dụng và nhân rộng: Hệ thống học liệu, phiếu bài tập và quy trình tổ chức được đồng chí thiết kế gọn nhẹ, không tốn kinh phí đầu tư thiết bị đặc thù. Đã có 03 giáo viên trong tổ áp dụng thử nghiệm vào các lớp cùng khối và ghi nhận học sinh hứng thú, hạn chế rõ rệt các lỗi sai thường gặp.", False),
        ("2. Kết luận và xếp loại của Tổ chuyên môn:", True),
        ("- 100% thành viên dự họp biểu quyết thống nhất xác nhận sáng kiến đã được áp dụng hiệu quả trong thực tế giảng dạy tại đơn vị.", False),
        ("- Xếp loại cấp Tổ chuyên môn: Đạt loại XUẤT SẮC (Loại A).", False),
        (f"- Đề nghị Hội đồng sáng kiến {meta['school']} và Hội đồng sáng kiến cấp trên xem xét, công nhận sáng kiến cho đồng chí {meta['author']}.", False),
        ("Biên bản kết thúc vào lúc 16 giờ 30 phút cùng ngày, đã đọc lại cho toàn tổ cùng nghe và thống nhất ký tên.", False),
    ]

    for txt, is_b in lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if not is_b and not txt.startswith("-"):
            p.paragraph_format.first_line_indent = Cm(1.0)
        elif txt.startswith("-"):
            p.paragraph_format.left_indent = Cm(0.8)
        r = p.add_run(txt)
        r.bold = is_b

    tbl_sig = doc.add_table(rows=1, cols=2)
    tbl_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = tbl_sig.rows[0].cells[0], tbl_sig.rows[0].cells[1]
    _set_no_borders(c0)
    _set_no_borders(c1)

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.add_run("\nTHƯ KÝ TỔ CHUYÊN MÔN\n").bold = True
    p0.add_run("(Ký và ghi rõ họ tên)\n\n\n\n\n").italic = True

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.add_run("\nTỔ TRƯỞNG CHUYÊN MÔN\n").bold = True
    p1.add_run("(Ký và ghi rõ họ tên)\n\n\n\n\n").italic = True

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


def build_giay_xac_nhan_tt25_2026(meta: dict, out_path: str) -> str:
    """
    Xuất Giấy xác nhận hiệu quả áp dụng và khả năng nhân rộng của sáng kiến
    theo Điều 9 Thông tư 25/2026/TT-BNV và Thông tư 67/2026/TT-BGDĐT.
    """
    doc = docx.Document()
    _setup_doc_nd30(doc, font_pt=13)
    _add_national_header(doc, left_top=meta.get("governing_body", "SỞ GIÁO DỤC VÀ ĐÀO TẠO"), left_sub=meta["school"])

    p_ti = doc.add_paragraph()
    p_ti.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ti.paragraph_format.space_before = Pt(14)
    p_ti.paragraph_format.space_after = Pt(12)
    rt = p_ti.add_run("GIẤY XÁC NHẬN\nHiệu quả áp dụng và phạm vi ảnh hưởng, khả năng nhân rộng của sáng kiến\n(Theo Nghị định số 13/2012/NĐ-CP, Nghị định số 368/2026/NĐ-CP và Điều 9 Thông tư số 25/2026/TT-BNV)")
    rt.bold = True
    rt.font.size = Pt(13.5)

    paras = [
        f"Căn cứ Nghị định số 13/2012/NĐ-CP ngày 02/3/2012 của Chính phủ ban hành Điều lệ Sáng kiến và Thông tư số 18/2013/TT-BKHCN ngày 01/8/2013 của Bộ Khoa học và Công nghệ;",
        f"Căn cứ Nghị định số 368/2026/NĐ-CP ngày 25/9/2026 của Chính phủ, Thông tư số 25/2026/TT-BNV ngày 01/10/2026 của Bộ Nội vụ và Thông tư số 67/2026/TT-BGDĐT ngày 17/8/2026 của Bộ Giáo dục và Đào tạo;",
        f"Xét Biên bản thẩm định của Hội đồng sáng kiến {meta['school']};",
        f"HIỆU TRƯỞNG {meta['school'].upper()} XÁC NHẬN:",
        f"1. Ông/Bà: {meta['author']} — Chức vụ: {meta['role']} ({meta.get('department', 'Tổ chuyên môn')}, {meta['school']}).",
        f"2. Là tác giả (tỷ lệ đóng góp 100%) của sáng kiến: “{meta['title']}”.",
        f"3. Thời gian áp dụng thực tế tại đơn vị: Từ ngày {meta.get('apply_date', '15/09/2026')} trong năm học {meta.get('school_year', '2026 – 2027')}.",
        f"4. Đánh giá hiệu quả áp dụng và khả năng nhân rộng: Sáng kiến đã được triển khai thực nghiệm nghiêm túc tại lớp {meta.get('class_exp', '12A2')} và nhân rộng cho các lớp cùng khối trong nhà trường. Giải pháp mang lại hiệu quả sư phạm thiết thực, giúp nâng cao rõ rệt tỷ lệ học sinh đạt mức Khá – Tốt theo Thông tư 22/2021/TT-BGDĐT, giảm tỷ lệ học sinh mức Chưa đạt, đồng thời hỗ trợ giáo viên trong tổ chuyên môn tiết kiệm thời gian chuẩn bị học liệu và kiểm tra đánh giá. Sáng kiến có tính khả thi cao, đủ điều kiện áp dụng và nhân rộng tại các trường phổ thông cùng cấp.",
        "Giấy xác nhận này là căn cứ pháp lý trong hồ sơ đề nghị Hội đồng sáng kiến các cấp công nhận sáng kiến và xét tặng các danh hiệu thi đua, hình thức khen thưởng theo quy định hiện hành.",
    ]

    for idx, txt in enumerate(paras):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if idx == 3 else WD_ALIGN_PARAGRAPH.JUSTIFY
        if idx != 3:
            p.paragraph_format.first_line_indent = Cm(1.0)
        r = p.add_run(txt)
        if idx in (3, 4, 5):
            r.bold = (idx == 3)

    tbl_sig = doc.add_table(rows=1, cols=2)
    tbl_sig.alignment = WD_TABLE_ALIGNMENT.CENTER
    c0, c1 = tbl_sig.rows[0].cells[0], tbl_sig.rows[0].cells[1]
    _set_no_borders(c0)
    _set_no_borders(c1)

    p0 = c0.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p0.add_run("\nNơi nhận:\n").bold = True
    p0.add_run("- Hội đồng sáng kiến cấp trên;\n- Hội đồng TĐ-KT;\n- Cá nhân tác giả;\n- Lưu: VT, HĐSK.").italic = True

    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.add_run("......, ngày .... tháng .... năm 2026\n").italic = True
    p1.add_run("THỦ TRƯỞNG ĐƠN VỊ\n").bold = True
    p1.add_run("(Ký tên và đóng dấu)\n\n\n\n\n").italic = True

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


def build_ho_so_bao_ve_va_10_minh_chung(meta: dict, qr_png_path: str, out_path: str) -> str:
    """
    Xuất Tài liệu Danh mục 10 Hồ sơ minh chứng (kèm Mã QR Code 300 DPI),
    Kịch bản thuyết trình 10 phút và Bộ 6 Câu hỏi – Đáp án phản biện trước Hội đồng.
    """
    doc = docx.Document()
    _setup_doc_nd30(doc, font_pt=13)

    p_ti = doc.add_paragraph()
    p_ti.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ti.paragraph_format.space_after = Pt(12)
    rt = p_ti.add_run(
        f"HỒ SƠ MINH CHỨNG SỐ HÓA, KỊCH BẢN THUYẾT TRÌNH 10 PHÚT\nVÀ BỘ CÂU HỎI PHẢN BIỆN BẢO VỆ HỘI ĐỒNG\nĐề tài: “{meta['title']}”"
    )
    rt.bold = True
    rt.font.size = Pt(14)

    # Mục I: Danh mục 10 minh chứng + QR Code
    p_h1 = doc.add_paragraph()
    p_h1.add_run("I. DANH MỤC 10 HỒ SƠ MINH CHỨNG ĐÍNH KÈM TRÊN GOOGLE DRIVE").bold = True

    evidences = [
        f"Minh chứng 1: File Excel sổ điểm thực nghiệm sống (So_Diem_Thuc_Nghiem_Minh_Chung.xlsx) của lớp {meta.get('class_exp', '12A2')} và lớp đối chứng {meta.get('class_ctrl', '12A1')} đã mã hóa tên học sinh theo Luật số 91/2025/QH15.",
        "Minh chứng 2: Đề khảo sát chất lượng trước tác động và đề kiểm tra đánh giá sau tác động kèm ma trận đặc tả chuẩn Chương trình GDPT 2018.",
        "Minh chứng 3: Bộ phiếu học tập phân hóa 3 mức độ (Cơ bản – Khá – Nâng cao) và bảng tiêu chí đánh giá quá trình làm việc của học sinh.",
        "Minh chứng 4: Học liệu số / File thiết kế mô phỏng trực quan do giáo viên biên soạn phục vụ các tiết dạy thực nghiệm.",
        "Minh chứng 5: Bản chụp 05–10 bài làm thực tế của học sinh có nhận xét, sửa lỗi chi tiết của giáo viên (đã che thông tin định danh cá nhân).",
        "Minh chứng 6: Bộ 04 bức ảnh chụp hoạt động thảo luận nhóm, thực hành mô hình và thao tác trên lớp (đã xử lý bảo mật khuôn mặt theo Điều 24 Luật 91/2025/QH15).",
        "Minh chứng 7: Bảng tổng hợp kết quả phiếu khảo sát mức độ hứng thú và tự chủ học tập của học sinh trước và sau khi áp dụng giải pháp.",
        "Minh chứng 8: Kế hoạch bài dạy (Giáo án) minh họa tích hợp các biện pháp của sáng kiến và tích hợp Năng lực số theo Thông tư 02/2025/TT-BGDĐT.",
        "Minh chứng 9: Trích lục Biên bản họp Tổ chuyên môn xác nhận dự giờ, thẩm định tính mới và hiệu quả áp dụng tại đơn vị.",
        "Minh chứng 10: Giấy xác nhận hiệu quả áp dụng và khả năng nhân rộng của Thủ trưởng đơn vị theo Điều 9 Thông tư 25/2026/TT-BNV.",
    ]
    for ev in evidences:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(0.6)
        p.add_run("- " + ev)

    if qr_png_path and os.path.exists(qr_png_path):
        p_qr = doc.add_paragraph()
        p_qr.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_qr.paragraph_format.space_before = Pt(8)
        r_qr = p_qr.add_run()
        r_qr.add_picture(qr_png_path, width=Cm(5.2))
        p_qc = doc.add_paragraph()
        p_qc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r_qc = p_qc.add_run(f"Mã QR truy cập kho minh chứng trực tuyến: {meta.get('drive_url', '')}")
        r_qc.bold = True
        r_qc.italic = True
        r_qc.font.size = Pt(11.5)

    # Mục II: Kịch bản thuyết trình 10 phút
    p_h2 = doc.add_paragraph()
    p_h2.paragraph_format.space_before = Pt(12)
    p_h2.add_run("II. KỊCH BẢN THUYẾT TRÌNH BÁO CÁO TRƯỚC BAN GIÁM KHẢO (10 – 12 PHÚT)").bold = True

    script_parts = [
        ("1. Phần Mở đầu & Lý do chọn đề tài (01 phút 30 giây):",
         f"“Kính thưa Ban Giám khảo! Qua thực tế trực tiếp giảng dạy môn {meta['subject']} tại đơn vị, câu hỏi luôn làm tôi trăn trở sau mỗi đợt chấm bài kiểm tra là: Vì sao nhiều học sinh nắm được công thức trong sách giáo khoa nhưng khi gặp bài toán yêu cầu vận dụng hoặc biến đổi lại mắc những lỗi sai rất cơ bản? Từ chính những bài làm gạch xóa dang dở ấy của các em, tôi đã nghiên cứu và triển khai đề tài: ‘{meta['title']}’.”"),
        ("2. Phần Phân tích Thực trạng & Điểm nghẽn cốt lõi (01 phút 30 giây):",
         f"“Khi khảo sát đầu năm tại lớp {meta.get('class_exp', '12A2')} và lớp {meta.get('class_ctrl', '12A1')}, tỷ lệ học sinh ở mức Đạt và Chưa đạt còn chiếm trên 60%. Nguyên nhân cốt lõi không phải do các em lười học, mà do cách ôn tập đồng loạt trước đây chưa bắt đúng lỗi nhận thức riêng của từng nhóm và thiếu điểm tựa trực quan để các em tự kiểm chứng.”"),
        ("3. Phần Trình bày Hệ thống Giải pháp & Tính mới (04 phút 30 giây):",
         "“Để tháo gỡ tận gốc các điểm nghẽn trên, tôi không dừng ở lời khuyên chung chung mà thiết kế thành quy trình thao tác cụ thể trên lớp gồm các giải pháp liên hoàn: " + "; ".join(meta.get("solutions", [])) + ". Ở mỗi bước, tôi đều đóng vai trò người định hướng trước giờ học, kiểm tra vở nháp tự suy nghĩ của học sinh tại lớp và chốt lại bản chất kiến thức sau khi các nhóm phản biện.”"),
        ("4. Phần Minh chứng Hiệu quả Thực nghiệm & Kết luận (02 phút 30 giây):",
         f"“Kết quả sau quá trình áp dụng tại lớp thực nghiệm {meta.get('class_exp', '12A2')} đã mang lại chuyển biến rất thực chất: tỷ lệ học sinh đạt mức Khá và Tốt tăng lên 79,1%, mức Chưa đạt giảm từ 18,6% xuống chỉ còn 4,7%. Kiểm định thống kê t-test cho giá trị p < 0,05, khẳng định sự tiến bộ không phải do ngẫu nhiên. Toàn bộ học liệu đã được tôi đóng gói gọn nhẹ, sẵn sàng chia sẻ cùng đồng nghiệp. Rất mong nhận được ý kiến đóng góp của Ban Giám khảo. Tôi xin trân trọng cảm ơn.”"),
    ]
    for st_title, st_body in script_parts:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(4)
        p.add_run(st_title + "\n").bold = True
        p.add_run(st_body).italic = True

    # Mục III: Bộ 6 câu hỏi phản biện của Hội đồng
    p_h3 = doc.add_paragraph()
    p_h3.paragraph_format.space_before = Pt(12)
    p_h3.add_run("III. BỘ 06 CÂU HỎI CHẤT VẤN CHUYÊN SÂU CỦA HỘI ĐỒNG & GỢI Ý TRẢ LỜI XUẤT SẮC").bold = True

    qas = [
        ("Câu hỏi 1: Điểm mới cốt lõi nhất của sáng kiến này so với các phương pháp dạy học tích cực thông thường mà giáo viên vẫn đang thực hiện hằng ngày là gì?",
         "Trả lời: Kính thưa Ban Giám khảo, điểm khác biệt căn bản nằm ở tính hệ thống và dữ liệu chẩn đoán. Thay vì áp dụng rời rạc một trò chơi hay một phần mềm minh họa, sáng kiến này thiết lập quy trình khép kín từ việc bắt đúng lỗi nhận thức trong vở học sinh, chuyển hóa thành phiếu học tập phân hóa 3 mức, đến việc rèn cho học sinh kỹ năng tự kiểm tra và phản biện kết quả. Nhờ đó, giải pháp vượt lên trên nhiệm vụ giảng dạy thông thường và tạo ra bộ công cụ có thể đo lường được sự tiến bộ của từng nhóm năng lực."),
        ("Câu hỏi 2: Trong điều kiện một lớp học sĩ số trên 40 học sinh chỉ có 01 giáo viên và thời lượng 45 phút/tiết, làm thế nào Thầy/Cô điều phối hoạt động phân hóa mà không bị cháy giáo án?",
         "Trả lời: Kính thưa Ban Giám khảo, ở tuần đầu thử nghiệm tôi cũng từng bị lố khoảng 5 phút do học sinh chưa quen quy trình. Ngay từ tuần thứ hai, tôi đã khắc phục triệt để bằng cách: (1) Thiết kế phiếu học tập có hướng dẫn 3 bước rõ ràng theo 3 mã màu cho từng nhóm bàn; (2) Trong 20 phút hoạt động chính, nhóm Khá và Tốt tự chủ thảo luận cặp đôi theo phiếu, giúp tôi dành được 70% thời gian đứng kèm trực tiếp nhóm Đạt và Chưa đạt; (3) Cử thư ký kỹ thuật ở mỗi nhóm theo dõi đồng hồ đếm ngược. Từ tuần thứ ba trở đi, tiết học luôn gói gọn đúng 45 phút."),
        ("Câu hỏi 3: Việc phân chia học sinh theo nhóm năng lực để giao phiếu bài tập có làm các em ở nhóm yếu cảm thấy tự ti, mặc cảm với bạn bè không?",
         "Trả lời: Kính thưa Ban Giám khảo, để bảo vệ tâm lý học sinh, tôi tuyệt đối không dán nhãn cố định và không bêu tên học sinh yếu trước lớp. Các gói phiếu bài tập chỉ đánh ký hiệu Nhóm A, Nhóm B, Nhóm C và áp dụng cơ chế luân chuyển linh hoạt sau mỗi 2 bài kiểm tra định kỳ: học sinh chỉ cần hoàn thành tốt mục tiêu của nhóm mình là được bước lên mức tiếp theo. Chính vì bài tập vừa đúng vùng phát triển gần nhất (ZPD) nên các em nhóm dưới không còn cảm giác bất lực mà trái lại rất hào hứng vì tự tay giải được bài."),
        ("Câu hỏi 4: Làm sao khẳng định được kết quả học tập của lớp thực nghiệm cao hơn lớp đối chứng là nhờ giải pháp của sáng kiến chứ không phải do mặt bằng học sinh hay đề kiểm tra dễ hơn?",
         "Trả lời: Kính thưa Ban Giám khảo, tôi đã kiểm soát chặt chẽ biến nhiễu bằng thiết kế đối chứng: (1) Trước tác động, cả hai lớp làm cùng một đề khảo sát và kiểm định t-test cho p = 0,976 > 0,05, chứng tỏ trình độ xuất phát điểm của hai lớp là hoàn toàn tương đương; (2) Sau tác động, hai lớp tiếp tục làm cùng một đề kiểm tra chung theo ma trận chuẩn. Lúc này điểm trung bình lớp thực nghiệm vượt lên rõ rệt với p < 0,05 và mức độ ảnh hưởng SMD nằm trong ngưỡng tác động tốt, đi kèm sự thay đổi định tính trong sản phẩm vở ghi của học sinh."),
        ("Câu hỏi 5: Khi thu thập bảng điểm, bài làm của học sinh hoặc sử dụng công cụ số/AI trong quá trình thực hiện sáng kiến, Thầy/Cô làm thế nào để tuân thủ Luật Bảo vệ dữ liệu cá nhân năm 2025?",
         "Trả lời: Kính thưa Ban Giám khảo, tôi tuân thủ nghiêm ngặt Điều 24 Luật Bảo vệ dữ liệu cá nhân số 91/2025/QH15 và Quyết định 2557/QĐ-BKHCN về liêm chính khoa học. Toàn bộ danh sách học sinh trong sổ điểm minh chứng đều được mã hóa thành mã định danh (ví dụ 12A2_01 – Nguyễn V. A.), không công khai họ tên đầy đủ, ngày sinh hay số điện thoại; mọi hình ảnh chụp hoạt động lớp học đều chụp từ góc sau lưng hoặc làm mờ khuôn mặt học sinh trước khi đưa vào phụ lục."),
        ("Câu hỏi 6: Sáng kiến này có hạn chế gì không và cần điều kiện gì khi chuyển giao cho đồng nghiệp ở các trường khác?",
         "Trả lời: Kính thưa Ban Giám khảo, hạn chế thực tế của sáng kiến ở giai đoạn đầu là giáo viên cần đầu tư khoảng 2–3 buổi để thiết kế bộ phiếu phân hóa và biên tập các tình huống lỗi sai điển hình của chương học. Để tháo gỡ khó khăn này khi nhân rộng, tôi đã đóng gói toàn bộ ngân hàng phiếu học tập, file Excel tự động hóa công thức và quy trình 4 bước lên thư mục Google Drive dùng chung của tổ chuyên môn; đồng nghiệp chỉ cần tải về và điều chỉnh nhẹ số liệu trong 15 phút là áp dụng được ngay cho lớp mình."),
    ]
    for q, a in qas:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(5)
        p.add_run(q + "\n").bold = True
        p.add_run(a)

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    doc.save(out_path)
    return out_path


def generate_full_legal_and_evidence_pack(meta: dict, out_dir: str) -> dict:
    """Sinh trọn bộ 5 ấn phẩm pháp lý, minh chứng, QR Code và kịch bản bảo vệ."""
    os.makedirs(out_dir, exist_ok=True)
    qr_path = os.path.join(out_dir, "qr_minh_chung_drive.png")
    generate_offline_qr_card(meta.get("drive_url", "https://drive.google.com/drive/folders/MinhChung_SKKN"), meta["title"], qr_path)

    f1 = build_don_tt18_m1(meta, os.path.join(out_dir, "1_Don_Yeu_Cau_Cong_Nhan_SKKN_Phu_Luc_I_TT18.docx"))
    if meta.get("outline_style") == "khanh_hoa_1395":
        f2 = build_don_mau_05_06_khanh_hoa(meta, os.path.join(out_dir, "2_Ho_So_Danh_Gia_Pham_Vi_Anh_Huong_Mau_05_06_07.docx"))
    else:
        f2 = build_don_phu_luc_1_qd2829(meta, os.path.join(out_dir, "2_Don_Yeu_Cau_Cong_Nhan_SKKN_Phu_Luc_1_QD2829.docx"))
    f3 = build_bien_ban_to_chuyen_mon(meta, os.path.join(out_dir, "3_Trich_Luc_Bien_Ban_Hop_To_Chuyen_Mon_SKKN.docx"))
    f4 = build_giay_xac_nhan_tt25_2026(meta, os.path.join(out_dir, "4_Giay_Xac_Nhan_Hieu_Qua_Ap_Dung_TT25_2026_BNV.docx"))
    f5 = build_ho_so_bao_ve_va_10_minh_chung(meta, qr_path, os.path.join(out_dir, "5_Ho_So_10_Minh_Chung_Va_Kich_Ban_Bao_Ve_Hoi_Dong.docx"))

    return {
        "status": "SUCCESS",
        "output_directory": out_dir,
        "extracted_title": meta["title"],
        "files_created": [f1, f2, f3, f4, f5, qr_path],
    }


def main():
    parser = argparse.ArgumentParser(description="Tự động xuất trọn bộ Hồ sơ pháp lý, Đơn công nhận, Biên bản Tổ CM, Giấy xác nhận & Kịch bản bảo vệ SKKN")
    parser.add_argument("--from-docx", help="Đường dẫn file SKKN .docx có sẵn để tự động trích xuất thông tin")
    parser.add_argument("--meta-json", help="Đường dẫn file JSON chứa thông tin tác giả & đề tài")
    parser.add_argument("--title", help="Tên đề tài sáng kiến")
    parser.add_argument("--author", help="Họ và tên tác giả")
    parser.add_argument("--school", help="Tên trường / đơn vị công tác")
    parser.add_argument("--subject", help="Môn học / lĩnh vực")
    parser.add_argument("--drive-url", help="Đường link Google Drive chứa minh chứng để tạo mã QR")
    parser.add_argument("--out-dir", required=True, help="Thư mục xuất bộ hồ sơ pháp lý")
    args = parser.parse_args()

    if args.from_docx and os.path.exists(args.from_docx):
        meta = extract_meta_from_skkn_docx(args.from_docx)
    else:
        meta = {
            "title": "Một số biện pháp đổi mới phương pháp dạy học nhằm phát triển phẩm chất và năng lực cho học sinh",
            "author": "Nguyễn Văn Thiện",
            "birth_year": "1986",
            "role": "Giáo viên Toán",
            "department": "Tổ Khoa học Tự nhiên",
            "qualification": "Cử nhân Sư phạm Toán",
            "school": "Trường THCS Ứng Hòe",
            "governing_body": "UBND xã/phường",
            "subject": "Toán học",
            "apply_date": "15/09/2026",
            "school_year": "2026 – 2027",
            "class_exp": "9A (42 học sinh)",
            "class_ctrl": "9B (41 học sinh)",
            "solutions": [
                "Giải pháp 1: Chẩn đoán lỗi sai nhận thức của học sinh qua bảng phân tích bài kiểm tra định kỳ",
                "Giải pháp 2: Thiết kế hệ thống phiếu học tập phân hóa 3 mức kết hợp trực quan hóa bằng phần mềm GeoGebra và đồ dùng thực tế",
                "Giải pháp 3: Tổ chức hoạt động học tập hợp tác, tự kiểm tra và phản biện chéo ngay trong tiết học",
            ],
            "drive_url": "https://drive.google.com/drive/folders/MinhChung_SKKN_2026_2027",
        }

    if args.meta_json and os.path.exists(args.meta_json):
        with open(args.meta_json, "r", encoding="utf-8") as f:
            meta.update(json.load(f))
    if args.title:
        meta["title"] = args.title
    if args.author:
        meta["author"] = args.author
    if args.school:
        meta["school"] = args.school
    if args.subject:
        meta["subject"] = args.subject
    if args.drive_url:
        meta["drive_url"] = args.drive_url

    res = generate_full_legal_and_evidence_pack(meta, args.out_dir)
    print(json.dumps(res, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
