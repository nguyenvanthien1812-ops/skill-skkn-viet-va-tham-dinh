# -*- coding: utf-8 -*-
"""
skkn_extractor.py
─────────────────
Bóc tách toàn diện cấu trúc, văn bản, bảng biểu, định dạng XML ẩn (màu chữ, nền đoạn,
font chữ từng run), đối tượng MathType OLE (Equation.DSMT4), OMML (m:oMath),
thuộc tính metadata (Author/Company), Header/Footer, số trang và đường link từ file .docx / .pdf.
"""
from __future__ import annotations

import os
import re
import sys
import zipfile
from dataclasses import dataclass, field
from typing import Optional
import lxml.etree as ET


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
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "o": "urn:schemas-microsoft-com:office:office",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "dc": "http://purl.org/dc/elements/1.1/",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
}


@dataclass
class ParagraphInfo:
    index: int
    text: str
    style_name: str = ""
    is_heading: bool = False
    heading_level: int = 0
    font_names: list[str] = field(default_factory=list)
    font_sizes_pt: list[float] = field(default_factory=list)
    alignment: str = ""
    line_spacing: Optional[float] = None
    text_colors_hex: list[str] = field(default_factory=list)
    bg_shading_hex: list[str] = field(default_factory=list)
    ole_count: int = 0
    omml_count: int = 0
    urls: list[str] = field(default_factory=list)
    section_role: str = "body"  # cover, toc, intro, theory, reality, solutions, effectiveness, conclusion, references, appendix


@dataclass
class TableInfo:
    index: int
    rows: list[list[str]] = field(default_factory=list)
    width_cm: float = 0.0
    has_header_repeat: bool = False
    preceding_caption: str = ""
    preceding_para_index: int = -1
    section_role: str = "body"


@dataclass
class SKKNData:
    file_path: str
    file_ext: str
    title: str = ""
    detected_subject: str = ""
    detected_level: str = "thcs"  # mam_non, tieu_hoc, thcs, thpt, da_nganh
    is_science_math_subject: bool = False
    paragraphs: list[ParagraphInfo] = field(default_factory=list)
    tables: list[TableInfo] = field(default_factory=list)
    headers_footers_text: list[str] = field(default_factory=list)
    has_page_numbers: bool = False
    page_setup: dict = field(default_factory=lambda: {
        "width_cm": 21.0, "height_cm": 29.7,
        "top_cm": 2.0, "bottom_cm": 2.0, "left_cm": 3.0, "right_cm": 2.0
    })
    total_words: int = 0
    body_words: int = 0
    estimated_body_pages: float = 0.0
    estimated_total_pages: float = 0.0
    word_counts_by_section: dict[str, int] = field(default_factory=dict)
    detected_sections: dict[str, bool] = field(default_factory=dict)
    metadata: dict[str, str] = field(default_factory=dict)
    ole_total: int = 0
    omml_total: int = 0
    image_count: int = 0
    small_or_lowres_images: int = 0
    all_urls: list[str] = field(default_factory=list)
    co_authors_percentages: list[float] = field(default_factory=list)
    solution_titles_intro: list[str] = field(default_factory=list)
    solution_titles_body: list[str] = field(default_factory=list)
    domain_category: str = "pho_thong_bo_mon"  # mam_non, pho_thong_bo_mon, quan_ly_chu_nhiem, da_nganh
    heading_sequence_issues: list[str] = field(default_factory=list)
    title_grades: list[int] = field(default_factory=list)
    mentioned_grades_in_body: list[int] = field(default_factory=list)
    body_class_grades: list[int] = field(default_factory=list)
    title_age_bands: list[str] = field(default_factory=list)
    body_age_bands: list[str] = field(default_factory=list)
    is_scanned_pdf: bool = False
    used_ocr_for_pdf: bool = False
    converted_docx_path: str = ""


URL_REGEX = re.compile(r"https?://[^\s<>\"'\)\]]+", re.IGNORECASE)


def _count_words(text: str) -> int:
    return len(re.findall(r"\S+", text or ""))


def _detect_subject_and_level(full_text_head: str, title: str = "") -> tuple[str, str, bool, str]:
    low = full_text_head.lower()
    title_low = (title or "").lower()
    low_clean = re.sub(r"(?:tuyển sinh|ôn thi|thi)\s+vào\s+(?:lớp\s+)?10(?:\s+thpt)?", "", low)

    # Cấp học (ưu tiên Tên đề tài & tên Trường/Cấp trước văn bản chung để tránh "thi vào lớp 10 THPT" đánh lừa THCS)
    level = "thcs"
    explicit_school_src = f"{title_low}\n{low[:2000]}"
    if any(k in title_low for k in ["mầm non", "mẫu giáo", "nhà trẻ", "trẻ 3-4 tuổi", "trẻ 4-5 tuổi", "trẻ 5-6 tuổi"]) or re.search(r"\b(?:trường|cấp|bậc)\s+(?:mầm non|mẫu giáo|nhà trẻ)\b", explicit_school_src):
        level = "mam_non"
    elif re.search(r"\b(?:cấp|bậc|trường)\s+(?:thcs|trung học cơ sở)\b", explicit_school_src) or any(k in title_low for k in ["thcs", "trung học cơ sở"]) or re.search(r"\blớp\s+[6-9]\b", title_low):
        level = "thcs"
    elif re.search(r"\b(?:cấp|bậc|trường)\s+(?:thpt|trung học phổ thông)\b", explicit_school_src) or any(k in re.sub(r"vào\s+(?:lớp\s+)?10(?:\s+thpt)?", "", title_low) for k in ["thpt", "trung học phổ thông"]) or re.search(r"(?<!vào\s)\blớp\s+1[0-2]\b", title_low):
        level = "thpt"
    elif re.search(r"\b(?:cấp|bậc|trường)\s+tiểu học\b", explicit_school_src) or "tiểu học" in title_low or re.search(r"\blớp\s+[1-5]\b", title_low):
        level = "tieu_hoc"
    elif any(k in low_clean for k in ["mầm non", "mẫu giáo", "nhà trẻ", "trẻ 3-4 tuổi", "trẻ 4-5 tuổi", "trẻ 5-6 tuổi"]):
        level = "mam_non"
    elif any(k in low_clean for k in ["thpt", "trung học phổ thông", "lớp 10", "lớp 11", "lớp 12"]):
        level = "thpt"
    elif any(k in low_clean for k in ["thcs", "trung học cơ sở", "lớp 6", "lớp 7", "lớp 8", "lớp 9"]):
        level = "thcs"
    elif any(k in low_clean for k in ["tiểu học", "công văn 2345", "thông tư 27/2020"]) or re.search(r"\blớp\s+[1-5]\b", low_clean):
        level = "tieu_hoc"
    elif not any(k in low for k in ["học sinh", "giáo viên", "nhà trường", "dạy học", "bài dạy", "giảng dạy", "trẻ"]):
        level = "da_nganh"

    # Môn học (ưu tiên Tên đề tài trước; chặn dương tính giả "học sinh học ...")
    subject_map = [
        ("Toán", ["môn toán", "toán học", "hình học", "đại số", "giải tích", "phương trình", "hàm số"]),
        ("Khoa học tự nhiên", ["khoa học tự nhiên", "khtn"]),
        ("Vật lý", ["vật lí", "vật lý", "điện học", "quang học", "cơ học"]),
        ("Hóa học", ["hóa học", "hoá học", "phản ứng hóa học", "nguyên tử", "phân tử"]),
        ("Sinh học", ["sinh học", "di truyền", "tế bào", "sinh thái"]),
        ("Tin học", ["tin học", "lập trình", "python", "scratch", "thuật toán"]),
        ("Ngữ văn", ["ngữ văn", "đọc hiểu", "làm văn", "văn bản"]),
        ("Tiếng Anh", ["tiếng anh", "english", "vocabulary", "listening", "speaking"]),
        ("Lịch sử và Địa lý", ["lịch sử", "địa lí", "địa lý"]),
        ("GDCD / KTPL", ["giáo dục công dân", "gdcd", "kinh tế và pháp luật"]),
        ("Công tác chủ nhiệm / Quản lý", ["chủ nhiệm", "quản lý", "hiệu trưởng", "phó hiệu trưởng", "tổ chuyên môn"]),
    ]

    def _kw_hits(txt: str, kw: str) -> bool:
        if kw == "sinh học":
            return bool(re.search(r"(?<!học\s)\bsinh\s+học\b", txt))
        return kw in txt

    detected_subj = "Chung / Giáo dục"
    if title_low:
        for name, kw_list in subject_map:
            if any(_kw_hits(title_low, kw) for kw in kw_list):
                detected_subj = name
                break
    if detected_subj == "Chung / Giáo dục":
        for name, kw_list in subject_map:
            if any(_kw_hits(low, kw) for kw in kw_list):
                detected_subj = name
                break

    is_sci = detected_subj in ("Toán", "Khoa học tự nhiên", "Vật lý", "Hóa học")

    # Phân nhóm đặc thù (domain_category)
    mgmt_kws = (
        "quản lý", "chỉ đạo", "công tác chủ nhiệm", "giáo viên chủ nhiệm",
        "đoàn thanh niên", "đội thiếu niên", "tổ chuyên môn", "phối hợp gia đình"
    )
    if level == "mam_non":
        domain_cat = "mam_non"
    elif level == "da_nganh":
        domain_cat = "da_nganh"
    elif detected_subj == "Công tác chủ nhiệm / Quản lý" or any(kw in title_low for kw in mgmt_kws):
        domain_cat = "quan_ly_chu_nhiem"
    else:
        domain_cat = "pho_thong_bo_mon"

    return detected_subj, level, is_sci, domain_cat


def _extract_title_from_paragraphs(paragraphs: list[ParagraphInfo]) -> str:
    """Bóc tách Tên đề tài dùng chung cho cả .docx và .pdf (hỗ trợ cả Bìa chính + Bìa phụ + Đề cương)."""
    for idx_p, p_info in enumerate(paragraphs[:75]):
        s = p_info.text.strip()
        if not s:
            continue
        if re.match(r"^(?:tên\s+sáng\s+kiến|tên\s+đề\s+tài|tên\s+biện\s+pháp|đề\s+tài)\s*:\s*$", s, re.IGNORECASE):
            if idx_p + 1 < len(paragraphs):
                nxt = paragraphs[idx_p + 1].text.strip().strip('"“”')
                if len(nxt) > 12 and re.search(r"[a-zà-ỹ]{3,}", nxt, re.IGNORECASE):
                    return nxt
        m_t = re.search(
            r"(?:tên\s+đề\s+tài|tên\s+sáng\s+kiến(?:\s*/\s*đề\s+tài)?|tên\s+biện\s+pháp|đề\s+tài)\s*[\:\-]\s*(.+)",
            s, re.IGNORECASE
        )
        if m_t and len(m_t.group(1).strip()) > 10:
            raw_t = m_t.group(1).strip()
            m_q = re.match(r"^[“\"'‘]([^”\"'’]{10,240})[”\"'’]", raw_t)
            if m_q:
                return m_q.group(1).strip()
            return raw_t.strip('"“”')
    for p_info in paragraphs[:75]:
        s = p_info.text.strip()
        m_cd = re.search(
            r"(?:chọn|đăng\s+ký|nghiên\s+cứu|thực\s+hiện)\s+(?:đề\s+tài|sáng\s+kiến)\s*[\:\-\s]*[“\"'‘]([^”\"'’]{12,240})[”\"'’]",
            s, re.IGNORECASE
        )
        if m_cd:
            return m_cd.group(1).strip()
    for p_info in paragraphs[:40]:
        s = p_info.text.strip()
        if not re.search(r"[a-zà-ỹ]{3,}", s, re.IGNORECASE) or "o0o" in s.lower():
            continue
        if len(s) >= 20 and not any(
            skip in s.lower() for skip in (
                "cộng hòa xã hội", "độc lập", "sở giáo dục", "phòng giáo dục",
                "ubnd", "sáng kiến kinh nghiệm", "báo cáo biện pháp", "đơn yêu cầu", "mục lục",
                "trường mầm non", "trường tiểu học", "trường thcs", "trường thpt", "phụ lục",
                "lý do chọn đề tài", "lí do chọn đề tài", "mục đích nghiên cứu",
                "khách thể nghiên cứu", "đối tượng nghiên cứu", "giả thuyết nghiên cứu",
                "nhiệm vụ nghiên cứu", "phạm vi nghiên cứu", "phạm vi và giới hạn", "phương pháp nghiên cứu"
            )
        ):
            return s
    return ""


def _analyze_headings_and_grades(data: SKKNData):
    """Kiểm tra thứ tự đánh số đề mục (B03) và trích xuất khối lớp / độ tuổi Mầm non giữa Tên đề tài vs Thân bài (G15)."""
    re_grade = re.compile(r"\b(?:lớp|khối)\s+(1[0-2]|[1-9])(?:\b|[a-zA-Z])", re.IGNORECASE)
    re_class_code = re.compile(r"\blớp\s+(1[0-2]|[1-9])(?=[a-zA-Z/]\S*)", re.IGNORECASE)
    re_age = re.compile(r"\btrẻ\s+([345])\s*[\-–]\s*([456])\s*tuổi\b", re.IGNORECASE)

    # 1. Trích xuất khối lớp & độ tuổi trong Tên đề tài
    if data.title:
        for mg in re_grade.finditer(data.title):
            g_num = int(mg.group(1))
            if g_num not in data.title_grades:
                data.title_grades.append(g_num)
        for ma in re_age.finditer(data.title):
            band = f"{ma.group(1)}-{ma.group(2)}"
            if band not in data.title_age_bands:
                data.title_age_bands.append(band)

    # 2. Quét nhảy bậc đề mục & khối lớp trong phần nội dung chính
    last_sol_num = None
    last_part2_num = None
    for p in data.paragraphs:
        st = p.text.strip()
        if not st:
            continue
        if p.section_role in ("reality", "solutions", "effectiveness"):
            for mg in re_grade.finditer(st):
                data.mentioned_grades_in_body.append(int(mg.group(1)))
            for mc in re_class_code.finditer(st):
                data.body_class_grades.append(int(mc.group(1)))
            for ma in re_age.finditer(st):
                data.body_age_bands.append(f"{ma.group(1)}-{ma.group(2)}")

        if len(st) <= 160 and re.match(r"^(?:PHẦN|CHƯƠNG|[A-C]\.|[IVX]+\.)\s+", st, re.IGNORECASE):
            last_part2_num = None

        if p.section_role in ("theory", "reality", "solutions", "effectiveness"):
            m_p2 = re.match(r"^([1-9])\.\s+(Cơ sở|Thực trạng|Các biện pháp|Các giải pháp|Hệ thống|Hiệu quả|Kết quả)", st, re.IGNORECASE)
            if m_p2:
                cur_p2 = int(m_p2.group(1))
                if last_part2_num is not None and cur_p2 != last_part2_num + 1:
                    data.heading_sequence_issues.append(f"Đoạn {p.index+1}: Mục lớn nhảy từ {last_part2_num}. sang '{st[:35]}'")
                last_part2_num = cur_p2

        if len(st) > 160:
            continue

        if p.section_role == "solutions":
            m_sol_n = re.match(r"^(?:\d+(?:\.\d+)*[\.\)]\s*)?(?:Biện pháp|Giải pháp)\s*(\d+)\s*[\:\.\-–]", st, re.IGNORECASE)
            if m_sol_n:
                cur_n = int(m_sol_n.group(1))
                if last_sol_num is None:
                    if cur_n != 1:
                        data.heading_sequence_issues.append(f"Đoạn {p.index+1}: Bắt đầu từ '{st[:35]}' thay vì số 1")
                elif cur_n != last_sol_num + 1:
                    data.heading_sequence_issues.append(f"Đoạn {p.index+1}: Nhảy/lặp thứ tự từ số {last_sol_num} sang '{st[:35]}'")
                last_sol_num = cur_n


def _classify_heading_section(text: str, current_role: str) -> str:
    if re.search(r"\t\d+\s*$", text or ""):
        return "toc" if current_role == "toc" else current_role
    t = re.sub(r"\s+", " ", text.strip().lower())
    if len(t) > 160:
        return current_role

    pfx = r"^(?:(?:[ivx]{1,4}|[a-z]|\d+(?:\.\d+)*)[\.\)\:\-]\s*|(?:phần|chương|mục)\s+(?:thứ\s+\S+|[ivx]{1,4}|[0-9a-z]+)[\.\:\-\s]+)*"

    # Mục lục / Viết tắt
    if re.search(r"^(mục lục|danh mục chữ viết tắt|danh mục các chữ viết tắt|bảng viết tắt)", t):
        return "toc"
    # Đặt vấn đề / Mở đầu
    if re.search(pfx + r"(mở đầu|đặt vấn đề|lý do chọn đề tài|lí do chọn đề tài|sự cần thiết)", t):
        return "intro"
    # Cơ sở lý luận
    if re.search(pfx + r"(cơ sở lý luận|cơ sở lí luận|cơ sở khoa học)", t):
        return "theory"
    # Thực trạng (lưu ý '1.2. Cơ sở thực tiễn' hoặc '2. Cơ sở thực tiễn' nằm trong Chương 1 Cơ sở lý luận theo mẫu 1395 không nhảy sang Thực trạng)
    if re.search(pfx + r"(thực trạng|tình trạng giải pháp đã biết|tình trạng của giải pháp)", t):
        return "reality"
    if "cơ sở thực tiễn" in t and not (current_role == "theory" and re.match(r"^(?:1\.\d+|2)[\.\)\s]+cơ sở thực tiễn", t)):
        if re.search(pfx + r"cơ sở thực tiễn", t):
            return "reality"
    # Giải pháp / Biện pháp
    if re.search(pfx + r"(các biện pháp|các giải pháp|hệ thống giải pháp|nội dung giải pháp|giải pháp nghiên cứu|biện pháp nghiên cứu|đề xuất giải pháp|đề xuất biện pháp|giải pháp khắc phục|biện pháp khắc phục|giải pháp chủ yếu|biện pháp chủ yếu|giải pháp thực hiện|biện pháp thực hiện|một số biện pháp|một số giải pháp|nội dung của giải pháp)", t):
        return "solutions"
    if re.search(pfx + r"(biện pháp|giải pháp)\s*\d+(?:\s*[\:\.\-–]|\b)", t) and (current_role != "effectiveness" or ":" in t):
        return "solutions"
    # Hiệu quả / Thực nghiệm
    if re.search(pfx + r"(hiệu quả|kết quả hoặc hiệu quả|kết quả và hiệu quả|kết quả của sáng kiến|kết quả áp dụng|kết quả sau tác động|kết quả thực nghiệm|kết quả đạt được|thực nghiệm sư phạm|đánh giá lợi ích|khả năng áp dụng)", t):
        return "effectiveness"
    # Kết luận & Kiến nghị
    if re.search(pfx + r"(kết luận|kết luận và kiến nghị|kết luận và khuyến nghị|kiến nghị|đề xuất)", t):
        return "conclusion"
    # Tài liệu tham khảo
    if re.search(pfx + r"(tài liệu tham khảo|danh mục tài liệu tham khảo)", t):
        return "references"
    # Phụ lục
    if re.search(pfx + r"(phụ lục|minh chứng đính kèm|hồ sơ minh chứng)", t):
        return "appendix"
    # Giải quyết vấn đề (chuyển khỏi intro sang nội dung)
    if re.search(pfx + r"(giải quyết vấn đề|nội dung nghiên cứu|nội dung sáng kiến)", t):
        return "theory"

    return current_role


def _extract_docx(file_path: str) -> SKKNData:
    data = SKKNData(file_path=file_path, file_ext=".docx")
    for k in ("toc", "intro", "theory", "reality", "solutions", "effectiveness", "conclusion", "references", "appendix"):
        data.detected_sections[k] = False
        data.word_counts_by_section[k] = 0
    data.word_counts_by_section["cover"] = 0
    data.word_counts_by_section["body"] = 0

    rels_urls: dict[str, str] = {}
    raw_doc_root = None

    # 1. Đọc mức ZIP / XML để lấy OLE, OMML, màu sắc/shading thật, metadata, header/footer, page numbers, hyperlinks
    with zipfile.ZipFile(file_path, "r") as zf:
        namelist = zf.namelist()

        # Core properties
        if "docProps/core.xml" in namelist:
            try:
                c_root = ET.fromstring(zf.read("docProps/core.xml"))
                for tag, key in [("dc:creator", "author"), ("cp:lastModifiedBy", "last_modified_by"), ("dc:title", "doc_title")]:
                    el = c_root.find(tag, namespaces=NS)
                    if el is not None and el.text:
                        data.metadata[key] = el.text.strip()
            except Exception:
                pass

        if "docProps/app.xml" in namelist:
            try:
                a_root = ET.fromstring(zf.read("docProps/app.xml"))
                comp = a_root.find("ep:Company", namespaces=NS)
                if comp is not None and comp.text:
                    data.metadata["company"] = comp.text.strip()
                pages_el = a_root.find("ep:Pages", namespaces=NS)
                if pages_el is not None and pages_el.text and pages_el.text.isdigit():
                    p_val = int(pages_el.text)
                    if p_val > 1:
                        data.estimated_total_pages = float(p_val)
            except Exception:
                pass

        # Rels hyperlinks & OLE preview media
        ole_preview_media: set[str] = set()
        if "word/_rels/document.xml.rels" in namelist:
            try:
                r_root = ET.fromstring(zf.read("word/_rels/document.xml.rels"))
                for rel in r_root:
                    rid = rel.get("Id", "")
                    target = rel.get("Target", "")
                    tmode = rel.get("TargetMode", "")
                    if tmode == "External" or target.startswith(("http://", "https://")):
                        rels_urls[rid] = target
                        data.all_urls.append(target)
                    elif rid.startswith("rIdOle") and target:
                        ole_preview_media.add("word/" + target.lstrip("/"))
            except Exception:
                pass

        # Media images count & tiny image check (bỏ qua ảnh preview của đối tượng MathType OLE)
        for name in namelist:
            if name in ole_preview_media:
                continue
            if name.startswith("word/media/") and any(name.lower().endswith(ext) for ext in (".png", ".jpg", ".jpeg", ".bmp", ".gif")):
                data.image_count += 1
                info = zf.getinfo(name)
                if info.file_size < 4500:  # < 4.5KB thường là icon hoặc ảnh chụp công thức vỡ nét
                    data.small_or_lowres_images += 1

        # Headers & Footers + Page Numbering detection
        for name in namelist:
            if re.match(r"word/(header|footer)\d*\.xml$", name):
                try:
                    hf_bytes = zf.read(name)
                    hf_root = ET.fromstring(hf_bytes)
                    texts = [t.text for t in hf_root.xpath(".//w:t", namespaces=NS) if t.text]
                    joined = "".join(texts).strip()
                    if joined:
                        data.headers_footers_text.append(joined)
                    # Check PAGE field or pgNum
                    instrs = " ".join(i.text for i in hf_root.xpath(".//w:instrText", namespaces=NS) if i.text)
                    fld_simples = " ".join(f.get(f"{{{NS['w']}}}instr", "") for f in hf_root.xpath(".//w:fldSimple", namespaces=NS))
                    if "PAGE" in instrs.upper() or "PAGE" in fld_simples.upper() or hf_root.xpath(".//w:pgNum", namespaces=NS):
                        data.has_page_numbers = True
                except Exception:
                    pass

        if "word/document.xml" in namelist:
            raw_doc_root = ET.fromstring(zf.read("word/document.xml"))

    # 2. Đọc python-docx kết hợp cây XML w:p của body
    doc = docx.Document(file_path)

    # Page setup từ section đầu tiên
    if doc.sections:
        sec = doc.sections[0]
        try:
            data.page_setup = {
                "width_cm": round(sec.page_width.cm, 2) if sec.page_width else 21.0,
                "height_cm": round(sec.page_height.cm, 2) if sec.page_height else 29.7,
                "top_cm": round(sec.top_margin.cm, 2) if sec.top_margin else 2.0,
                "bottom_cm": round(sec.bottom_margin.cm, 2) if sec.bottom_margin else 2.0,
                "left_cm": round(sec.left_margin.cm, 2) if sec.left_margin else 3.0,
                "right_cm": round(sec.right_margin.cm, 2) if sec.right_margin else 2.0,
            }
        except Exception:
            pass

    default_font_name = "Times New Roman"
    default_font_size = 14.0
    try:
        normal_style = doc.styles["Normal"]
        if normal_style.font and normal_style.font.name:
            default_font_name = normal_style.font.name
        if normal_style.font and normal_style.font.size:
            default_font_size = round(normal_style.font.size.pt, 1)
    except Exception:
        pass

    current_role = "cover"
    align_map = {
        WD_ALIGN_PARAGRAPH.LEFT: "left",
        WD_ALIGN_PARAGRAPH.CENTER: "center",
        WD_ALIGN_PARAGRAPH.RIGHT: "right",
        WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    }

    for idx, p in enumerate(doc.paragraphs):
        txt = p.text or ""
        stripped = txt.strip()
        style_name = p.style.name if p.style else ""
        is_h = style_name.lower().startswith("heading") or bool(
            stripped and len(stripped) < 150 and re.match(
                r"^(PHẦN\s+[IVX1-9A-D]|CHƯƠNG\s+[IVX1-9]|[IVX]+\.|[1-9]\.[1-9]?|Biện pháp\s+\d+|Giải pháp\s+\d+)",
                stripped, re.IGNORECASE
            )
        )

        new_role = _classify_heading_section(stripped, current_role) if stripped else current_role
        if new_role != current_role:
            current_role = new_role
            if current_role in data.detected_sections:
                data.detected_sections[current_role] = True

        # Bắt tên đề tài từ phần cover / đầu bài (dừng ở ngoặc kép đóng nếu có)
        if not data.title and idx < 35 and stripped:
            m_t = re.search(r"(?:tên\s+đề\s+tài|đề\s+tài|tên\s+sáng\s+kiến|tên\s+biện\s+pháp)\s*[\:\-]\s*(.+)", stripped, re.IGNORECASE)
            if m_t and len(m_t.group(1).strip()) > 10:
                raw_t = m_t.group(1).strip()
                m_q = re.match(r"^[“\"'‘]([^”\"'’]{10,240})[”\"'’]", raw_t)
                data.title = m_q.group(1).strip() if m_q else raw_t.strip('"“”')

        # Bắt danh sách tên biện pháp (hỗ trợ cả dạng '3.2.1. Giải pháp 1: ...')
        if stripped and len(stripped) < 200:
            m_sol = re.match(r"^(?:\d+(?:\.\d+){0,2}[\.\)]\s*)?(?:Biện pháp|Giải pháp)\s*(\d+)\s*[\:\.\-]\s*(.+)", stripped, re.IGNORECASE)
            if m_sol:
                sol_title = m_sol.group(2).strip()
                if current_role in ("intro", "toc"):
                    data.solution_titles_intro.append(sol_title)
                elif current_role == "solutions":
                    data.solution_titles_body.append(sol_title)

        # Bắt tỷ lệ % đóng góp đồng tác giả ở phần đầu/đơn
        if current_role in ("cover", "intro") and "%" in stripped and any(
            k in stripped.lower() for k in ("đóng góp", "tác giả", "đồng tác giả")
        ):
            for m_pct in re.findall(r"(\d{1,3}(?:[\.,]\d+)?)\s*%", stripped):
                val = float(m_pct.replace(",", "."))
                if 0 < val <= 100:
                    data.co_authors_percentages.append(val)

        p_xml = p._p
        # Đếm OLE Equation.DSMT4 & OMML (dùng findall Clark notation tương thích mọi phiên bản python-docx)
        ole_objs = p_xml.findall(f".//{{{NS['o']}}}OLEObject")
        ole_eq_count = sum(
            1 for o in ole_objs
            if "equation" in (o.get("ProgID", "") or "").lower() or "dsmt" in (o.get("ProgID", "") or "").lower() or o.get("ProgID") is not None
        )
        omml_objs = p_xml.findall(f".//{{{NS['m']}}}oMath")
        data.ole_total += ole_eq_count
        data.omml_total += len(omml_objs)

        # XML Colors, Shading, Fonts, Hyperlinks
        text_colors = []
        bg_shadings = []
        font_names = []
        font_sizes = []
        p_urls = list(URL_REGEX.findall(txt))

        for hlink in p_xml.findall(f".//{{{NS['w']}}}hyperlink"):
            rid = hlink.get(f"{{{NS['r']}}}id", "")
            if rid and rid in rels_urls:
                p_urls.append(rels_urls[rid])

        for shd in p_xml.findall(f".//{{{NS['w']}}}shd"):
            fill = (shd.get(f"{{{NS['w']}}}fill", "") or "").upper()
            if fill and fill not in ("AUTO", "FFFFFF", "NONE"):
                bg_shadings.append(fill)

        for col in p_xml.findall(f".//{{{NS['w']}}}rPr/{{{NS['w']}}}color"):
            cval = (col.get(f"{{{NS['w']}}}val", "") or "").upper()
            if cval and cval not in ("AUTO", "000000"):
                text_colors.append(cval)

        for rfont in p_xml.findall(f".//{{{NS['w']}}}rPr/{{{NS['w']}}}rFonts"):
            for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                fn = rfont.get(f"{{{NS['w']}}}{attr}")
                if fn:
                    font_names.append(fn)

        for run in p.runs:
            if run.text and run.text.strip():
                fn = run.font.name or default_font_name
                font_names.append(fn)
                fs = round(run.font.size.pt, 1) if run.font.size else default_font_size
                font_sizes.append(fs)

        for u in p_urls:
            if u not in data.all_urls:
                data.all_urls.append(u)

        align_str = align_map.get(p.alignment, "")
        ls_val = None
        try:
            if p.paragraph_format and p.paragraph_format.line_spacing:
                if isinstance(p.paragraph_format.line_spacing, (int, float)) and p.paragraph_format.line_spacing < 5:
                    ls_val = round(float(p.paragraph_format.line_spacing), 2)
        except Exception:
            pass

        wc = _count_words(stripped)
        data.total_words += wc
        data.word_counts_by_section[current_role] = data.word_counts_by_section.get(current_role, 0) + wc
        if current_role not in ("cover", "toc", "references", "appendix"):
            data.body_words += wc

        p_info = ParagraphInfo(
            index=idx,
            text=txt,
            style_name=style_name,
            is_heading=is_h,
            font_names=list(dict.fromkeys(font_names)),
            font_sizes_pt=list(dict.fromkeys(font_sizes)),
            alignment=align_str,
            line_spacing=ls_val,
            text_colors_hex=list(dict.fromkeys(text_colors)),
            bg_shading_hex=list(dict.fromkeys(bg_shadings)),
            ole_count=ole_eq_count,
            omml_count=len(omml_objs),
            urls=list(dict.fromkeys(p_urls)),
            section_role=current_role,
        )
        data.paragraphs.append(p_info)

    if not data.title:
        data.title = _extract_title_from_paragraphs(data.paragraphs)

    # Lập bản đồ thứ tự bảng (0..N-1) -> đoạn văn ngay trước nó để định vị chính xác Comment Word
    tbl_idx_to_prec_p: dict[int, int] = {}
    p_counter = -1
    t_counter = 0
    for child in doc._body._body:
        tag_loc = child.tag.split("}")[-1]
        if tag_loc == "p":
            p_counter += 1
        elif tag_loc == "tbl":
            tbl_idx_to_prec_p[t_counter] = max(0, p_counter)
            t_counter += 1

    # 3. Trích xuất các bảng biểu (Tables)
    for t_idx, tbl in enumerate(doc.tables):
        rows_data: list[list[str]] = []
        for row in tbl.rows:
            row_cells = []
            seen_tc = set()
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id in seen_tc:
                    row_cells.append("")  # merged cell ngang
                else:
                    seen_tc.add(tc_id)
                    cell_txt = re.sub(r"\s+", " ", cell.text.strip())
                    row_cells.append(cell_txt)
                    # Kiểm tra % đóng góp đồng tác giả trong bảng đầu bài
                    if t_idx <= 1 and any("đóng góp" in h.lower() for h in (rows_data[0] if rows_data else [])):
                        for m_pct in re.findall(r"^(\d{1,3}(?:[\.,]\d+)?)\s*%?$", cell_txt):
                            val = float(m_pct.replace(",", "."))
                            if 0 < val <= 100:
                                data.co_authors_percentages.append(val)
            rows_data.append(row_cells)

            # Đếm OLE/OMML nằm trong ô bảng
            ole_in_row = row._tr.findall(f".//{{{NS['o']}}}OLEObject")
            omml_in_row = row._tr.findall(f".//{{{NS['m']}}}oMath")
            data.ole_total += len(ole_in_row)
            data.omml_total += len(omml_in_row)

        # Ước tính chiều rộng bảng từ tblW hoặc tổng gridCol (dxa: 1 cm ≈ 567 dxa)
        width_cm = 0.0
        try:
            grid_cols = tbl._tbl.findall(f"./{{{NS['w']}}}tblGrid/{{{NS['w']}}}gridCol")
            total_dxa = sum(int(gc.get(f"{{{NS['w']}}}w", "0")) for gc in grid_cols if gc.get(f"{{{NS['w']}}}w", "0").isdigit())
            if total_dxa > 0:
                width_cm = round(total_dxa / 567.0, 2)
        except Exception:
            pass

        first_tr = tbl._tbl.find(f"./{{{NS['w']}}}tr")
        has_repeat = bool(first_tr is not None and first_tr.find(f"./{{{NS['w']}}}trPr/{{{NS['w']}}}tblHeader") is not None)
        prec_idx = tbl_idx_to_prec_p.get(t_idx, -1)
        prec_role = data.paragraphs[prec_idx].section_role if (0 <= prec_idx < len(data.paragraphs)) else "body"
        data.tables.append(TableInfo(
            index=t_idx,
            rows=rows_data,
            width_cm=width_cm,
            has_header_repeat=has_repeat,
            preceding_para_index=prec_idx,
            section_role=prec_role,
        ))

    # 4. Ước tính số trang (khoảng 330 từ / trang chuẩn 14pt giãn 1.3–1.5 + quy đổi bảng/ảnh)
    table_equiv_pages = len(data.tables) * 0.35 + data.image_count * 0.25
    data.estimated_body_pages = round(max(1.0, data.body_words / 330.0 + table_equiv_pages * 0.7), 1)
    if data.estimated_total_pages <= 1.0:
        data.estimated_total_pages = round(max(1.0, data.total_words / 330.0 + table_equiv_pages), 1)

    head_sample = "\n".join(p.text for p in data.paragraphs[:60])
    subj, lvl, is_sci, domain_cat = _detect_subject_and_level(head_sample, data.title)
    data.detected_subject = subj
    data.detected_level = lvl
    data.is_science_math_subject = is_sci
    data.domain_category = domain_cat
    _analyze_headings_and_grades(data)

    return data


def _populate_pdf_paragraphs(data: SKKNData, pages_text: list[str]) -> int:
    """Phân đoạn danh sách văn bản PDF theo trang vào SKKNData (dùng chung cho text layer và OCR fallback)."""
    for k in ("toc", "intro", "theory", "reality", "solutions", "effectiveness", "conclusion", "references", "appendix"):
        data.detected_sections[k] = False
        data.word_counts_by_section[k] = 0
    data.word_counts_by_section["cover"] = 0
    data.word_counts_by_section["body"] = 0
    data.paragraphs = []
    data.total_words = 0
    data.body_words = 0

    current_role = "cover"
    idx = 0
    total_chars = 0
    for pg_txt in pages_text:
        pg_norm = pg_txt.replace("\xa0", " ").replace("\xad", "-")
        total_chars += len(pg_norm.strip())
        for line in pg_norm.splitlines():
            stripped = re.sub(r"[ \t]+", " ", line.strip())
            if not stripped:
                continue
            new_role = _classify_heading_section(stripped, current_role)
            if new_role != current_role:
                current_role = new_role
                if current_role in data.detected_sections:
                    data.detected_sections[current_role] = True
            wc = _count_words(stripped)
            data.total_words += wc
            data.word_counts_by_section[current_role] = data.word_counts_by_section.get(current_role, 0) + wc
            if current_role not in ("cover", "toc", "references", "appendix"):
                data.body_words += wc
            urls = URL_REGEX.findall(stripped)
            for u in urls:
                if u not in data.all_urls:
                    data.all_urls.append(u)
            data.paragraphs.append(ParagraphInfo(index=idx, text=stripped, urls=urls, section_role=current_role))
            idx += 1
    return total_chars


def _extract_pdf_fallback(file_path: str, enable_ocr_pdf: bool = True) -> SKKNData:
    """Đọc toàn diện file PDF: văn bản, bảng biểu (pdfplumber/PyMuPDF), số ảnh, khổ trang và OCR PDF scan ảnh."""
    data = SKKNData(file_path=file_path, file_ext=".pdf")
    pages_text: list[str] = []
    num_pages = 0

    # 1. Trích xuất văn bản, khổ trang & đếm hình ảnh (ưu tiên PyMuPDF -> pypdf)
    try:
        import fitz  # PyMuPDF
        seen_img_xrefs = set()
        with fitz.open(file_path) as pdf_doc:
            num_pages = len(pdf_doc)
            if num_pages > 0:
                rect = pdf_doc[0].rect
                data.page_setup["width_cm"] = round(rect.width * 2.54 / 72.0, 2)
                data.page_setup["height_cm"] = round(rect.height * 2.54 / 72.0, 2)
            for pg in pdf_doc:
                pages_text.append(pg.get_text("text") or "")
                for img in pg.get_images(full=True):
                    seen_img_xrefs.add(img[0])
            data.image_count = len(seen_img_xrefs)
        data.estimated_total_pages = float(num_pages)
    except Exception:
        try:
            import pypdf
            reader = pypdf.PdfReader(file_path)
            num_pages = len(reader.pages)
            for pg in reader.pages:
                pages_text.append(pg.extract_text() or "")
            data.estimated_total_pages = float(num_pages)
        except Exception as exc:
            raise RuntimeError(f"Không thể đọc file PDF (cần cài pymupdf/pdfplumber/pypdf hoặc chuyển sang .docx): {exc}")

    # 2. Trích xuất Bảng biểu từ PDF (ưu tiên pdfplumber -> PyMuPDF find_tables)
    raw_pdf_tables: list[list[list[str]]] = []
    try:
        import pdfplumber
        with pdfplumber.open(file_path) as pl_doc:
            if num_pages == 0:
                num_pages = len(pl_doc.pages)
                data.estimated_total_pages = float(num_pages)
            for pg in pl_doc.pages:
                tbls = pg.extract_tables() or []
                for tbl in tbls:
                    cleaned_rows = []
                    for row in tbl:
                        if not row:
                            continue
                        c_row = [re.sub(r"\s+", " ", (cell or "").replace("\xa0", " ").replace("\xad", "-").strip()) for cell in row]
                        if any(c_row):
                            cleaned_rows.append(c_row)
                    if len(cleaned_rows) >= 2 and len(cleaned_rows[0]) >= 2:
                        raw_pdf_tables.append(cleaned_rows)
    except Exception:
        try:
            import fitz
            with fitz.open(file_path) as pdf_doc:
                for pg in pdf_doc:
                    if hasattr(pg, "find_tables"):
                        tf = pg.find_tables()
                        for tab in tf.tables:
                            ex = tab.extract() or []
                            cleaned_rows = [[re.sub(r"\s+", " ", (c or "").replace("\xa0", " ").replace("\xad", "-").strip()) for c in r] for r in ex if any(r)]
                            if len(cleaned_rows) >= 2 and len(cleaned_rows[0]) >= 2:
                                raw_pdf_tables.append(cleaned_rows)
        except Exception:
            pass

    for t_i, t_rows in enumerate(raw_pdf_tables):
        data.tables.append(TableInfo(index=t_i, rows=t_rows, width_cm=16.0))

    # 3. Phân đoạn văn bản PDF & tự động kích hoạt OCR ngoại tuyến nếu phát hiện PDF scan ảnh HOẶC lớp OCR cũ bị vỡ font/lẫn số
    total_chars = _populate_pdf_paragraphs(data, pages_text)
    raw_tokens = re.findall(r"\S+", "\n".join(pages_text))
    corrupted_tokens = sum(
        1 for tk in raw_tokens
        if re.search(r"[a-zà-ỹ]\d+[a-zà-ỹ]|\d+[a-zà-ỹ]{2,}|[{}\[\]|~]", tk, re.IGNORECASE)
    )
    broken_ocr_layer = (len(raw_tokens) >= 40 and (corrupted_tokens / len(raw_tokens)) >= 0.06 and data.image_count >= max(1, num_pages // 2))
    is_sparse_text = (num_pages > 0 and total_chars < num_pages * 45 and (data.image_count >= max(1, num_pages // 2) or total_chars < 30))
    if is_sparse_text or broken_ocr_layer:
        data.is_scanned_pdf = True
        if enable_ocr_pdf:
            try:
                from .vision_ocr_auditor import ocr_scanned_pdf
                ocr_pages = ocr_scanned_pdf(file_path)
                if ocr_pages and sum(len(x.strip()) for x in ocr_pages) >= 50:
                    _populate_pdf_paragraphs(data, ocr_pages)
                    data.used_ocr_for_pdf = True
            except Exception:
                pass

    data.title = _extract_title_from_paragraphs(data.paragraphs)
    data.estimated_body_pages = round(max(1.0, data.estimated_total_pages * 0.85), 1)
    head_sample = "\n".join(p.text for p in data.paragraphs[:80])
    subj, lvl, is_sci, domain_cat = _detect_subject_and_level(head_sample, data.title)
    data.detected_subject = subj
    data.detected_level = lvl
    data.is_science_math_subject = is_sci
    data.domain_category = domain_cat
    data.has_page_numbers = True
    _analyze_headings_and_grades(data)
    return data


def _convert_doc_to_temp_docx(doc_path: str) -> str:
    """Chuyển đổi tạm file .doc cũ sang .docx bằng LibreOffice Headless để đọc chuẩn XML/MathType OLE."""
    import shutil
    import subprocess
    import tempfile

    candidates = [
        shutil.which("soffice"),
        shutil.which("libreoffice"),
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    soffice = next((c for c in candidates if c and os.path.isfile(c)), None)
    if not soffice:
        raise RuntimeError("Không tìm thấy LibreOffice (soffice) để chuyển đổi file .doc sang .docx. Vui lòng lưu file sang .docx trong Word rồi chạy lại.")
    tmp_dir = tempfile.mkdtemp(prefix="skkn_doc2docx_")
    ascii_doc = os.path.join(tmp_dir, "input_skkn.doc")
    shutil.copy2(doc_path, ascii_doc)
    proc = subprocess.run(
        [soffice, "--headless", "--convert-to", "docx", "--outdir", tmp_dir, ascii_doc],
        capture_output=True, text=True, timeout=90
    )
    out_docx = os.path.join(tmp_dir, "input_skkn.docx")
    if proc.returncode != 0 or not os.path.isfile(out_docx):
        raise RuntimeError(f"Lỗi chuyển đổi .doc -> .docx qua LibreOffice: {proc.stderr or proc.stdout}")
    return out_docx


def extract_skkn_data(file_path: str, enable_ocr_pdf: bool = True) -> SKKNData:
    """Điểm vào bóc tách dữ liệu từ file .docx, .doc hoặc .pdf."""
    ext = os.path.splitext(file_path)[1].lower()
    if ext == ".docx":
        if not HAS_DOCX:
            raise ImportError("Thiếu thư viện python-docx. Vui lòng chạy: pip install python-docx lxml openpyxl")
        return _extract_docx(file_path)
    elif ext == ".doc":
        if not HAS_DOCX:
            raise ImportError("Thiếu thư viện python-docx. Vui lòng chạy: pip install python-docx lxml openpyxl")
        tmp_docx = _convert_doc_to_temp_docx(file_path)
        data = _extract_docx(tmp_docx)
        data.file_path = file_path
        data.converted_docx_path = tmp_docx
        return data
    elif ext == ".pdf":
        return _extract_pdf_fallback(file_path, enable_ocr_pdf=enable_ocr_pdf)
    else:
        raise ValueError(f"Định dạng file không được hỗ trợ: {ext} (chỉ hỗ trợ .docx, .doc và .pdf)")
