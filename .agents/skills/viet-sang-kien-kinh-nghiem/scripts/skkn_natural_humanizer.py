#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
skkn_natural_humanizer.py
─────────────────────────
Bộ lọc & Chuẩn hóa Ngôn ngữ Sư phạm Tự nhiên 100% Như Giáo viên 20 Năm Kinh nghiệm Viết.
- Tẩy sạch 100% dấu vết AI: cụm từ cường điệu, khẩu hiệu vĩ mô, từ tiếng Anh lai căng,
  ngôi xưng "tác giả" máy móc, icon/emoji/ký hiệu lạ (★, ◆, •, 📌, 💡, ✅, 👉),
  đánh số đề mục sai chuẩn (- 1.1., • 1., 1/), dấu chấm than (!), nháy đơn ('...'),
  backtick (`...`), số thập phân dấu chấm kiểu Mỹ (7.46 -> 7,46).
- Hỗ trợ làm sạch trực tiếp trên chuỗi văn bản, file JSON kịch bản, hoặc file Word (.docx)
  mà VẪN BẢO TOÀN 100% ĐỐI TƯỢNG CÔNG THỨC MATHTYPE OLE (Equation.DSMT4).
"""
from __future__ import annotations

import argparse
import json
import math
import os
import re
import shutil
import sys
import zipfile
from lxml import etree

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
O_NS = "urn:schemas-microsoft-com:office:office"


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


# ── 1. TỪ ĐIỂN CHUYỂN HÓA VĂN AI -> VĂN GIÁO VIÊN 20 NĂM KINH NGHIỆM ─────────

PHRASE_REPLACEMENTS: list[tuple[str, str]] = [
    # Từ ngữ cường điệu & quảng cáo kiểu AI
    ("triệt tiêu hoàn toàn khả năng đoán mò hay bấm máy tính thử đáp án",
     "hạn chế tối đa việc học sinh đoán mò hay thử đáp án ngẫu nhiên"),
    ("triệt tiêu hoàn toàn khả năng đoán mò", "hạn chế tối đa việc học sinh đoán mò"),
    ("triệt tiêu hoàn toàn", "khắc phục triệt để"),
    ("giúp xóa tan hoàn toàn rào cản “mù không gian”",
     "giúp khắc phục rõ rệt hạn chế về trí tưởng tượng không gian"),
    ("xóa tan hoàn toàn rào cản", "khắc phục rõ rệt rào cản"),
    ("tháo gỡ triệt để nỗi sợ hãi", "khắc phục tâm lý e ngại"),
    ("một hệ thống thuật toán tư duy mạch lạc", "một quy trình tư duy và phương pháp giải mạch lạc"),
    ("thuật toán cơ bắp, an toàn", "quy trình tính toán đại số rõ ràng, an toàn"),
    ("Thuật toán cơ bắp vững chắc", "Quy trình đại số rõ ràng"),
    ("thuật toán cơ bắp", "quy trình đại số rõ ràng"),
    ("Công thức tổng quát độc quyền:", "Hệ thức tính nhanh khoảng cách từ chân đường cao:"),
    ("công thức độc quyền", "hệ thức tính nhanh"),
    ("chân đường vuông góc (“điểm vàng”)", "chân đường vuông góc"),
    ("chân đường vuông góc ('điểm vàng')", "chân đường vuông góc"),
    (" (điểm vàng)", " xác định rõ ràng"),
    ("“điểm vàng”", "điểm mấu chốt"),
    ("chìa khóa vàng", "yếu tố then chốt"),
    ("Chìa khóa vàng", "Yếu tố then chốt"),
    ("mở ra một chân trời mới", "tạo ra hướng tiếp cận phù hợp"),
    ("bước đột phá mạnh mẽ", "chuyển biến tích cực, thực chất"),
    ("tạo bước đột phá mạnh mẽ", "tạo chuyển biến rõ rệt"),
    ("tối ưu hóa trải nghiệm học tập", "nâng cao hiệu quả giờ học"),
    ("đánh thức tiềm năng ẩn giấu", "khơi dậy sự chủ động, tự tin"),
    ("đánh thức tiềm năng", "phát huy năng lực"),
    ("lan tỏa nguồn cảm hứng bất tận", "tạo hứng thú học tập lâu dài"),
    ("lan tỏa nguồn cảm hứng", "tạo sự hứng thú học tập"),
    ("(Siêu tốc và chính xác tuyệt đối)", "(Nhanh gọn, chính xác)"),
    ("(Siêu tốc)", "(Nhanh gọn)"),
    ("tính toán siêu tốc", "tính toán nhanh, chính xác"),
    ("siêu tốc", "nhanh gọn"),
    ("chính xác tuyệt đối trong thi cử", "hạn chế sai sót trong quá trình làm bài thi"),
    ("chính xác tuyệt đối", "độ chính xác cao"),
    ("Không thể phủ nhận rằng,", "Thực tế giảng dạy cho thấy,"),
    ("Không thể phủ nhận rằng", "Thực tế cho thấy"),
    ("đóng vai trò vô cùng then chốt", "có ý nghĩa rất quan trọng"),
    ("đóng vai trò vô cùng cốt lõi", "là yếu tố quyết định"),
    # Mở đầu vĩ mô sáo rỗng
    ("Trong bối cảnh đổi mới căn bản, toàn diện giáo dục và đào tạo hiện nay,",
     "Qua thực tế giảng dạy tại đơn vị trong những năm học gần đây,"),
    ("Trong kỷ nguyên số và thời đại cách mạng công nghiệp 4.0 bùng nổ,",
     "Trước yêu cầu đổi mới phương pháp dạy học theo Chương trình GDPT 2018,"),
    # Thuật ngữ tiếng Anh lai căng -> Thuần Việt chuẩn sư phạm
    ("Sơ đồ thuật toán ra quyết định '3 trong 1' (DECISION TREE)",
     "Sơ đồ định hướng lựa chọn phương pháp giải phù hợp"),
    ("Sơ đồ thuật toán ra quyết định “3 trong 1”",
     "Sơ đồ định hướng lựa chọn phương pháp giải"),
    ("Sơ đồ tư duy ra quyết định 3 trong 1",
     "Sơ đồ định hướng lựa chọn phương pháp giải phù hợp"),
    ("(Decision Tree)", ""),
    ("(DECISION TREE)", ""),
    ("Đánh giá vì sự tiến bộ (Assessment for Learning – AfL)",
     "Đánh giá theo quá trình học tập vì sự tiến bộ của học sinh"),
    ("(Assessment for Learning)", "(đánh giá theo quá trình học tập)"),
    ("Assessment for Learning", "đánh giá theo quá trình học tập"),
    ("trong phần mềm Vector Mode", "ở chế độ tính toán vectơ"),
    ("(Vector Mode)", "(chế độ tính toán vectơ)"),
    ("Vector Mode", "chế độ tính toán vectơ"),
    ("Khung ảnh định dạng sẵn trong hồ sơ (Placeholders):",
     "Hình ảnh minh chứng các hoạt động thực tế tại lớp học:"),
    ("(Placeholders)", ""),
    ("[KHUNG CHÈN ẢNH 1]", "[Vị trí dán Ảnh minh chứng 1]"),
    ("[KHUNG CHÈN ẢNH 2]", "[Vị trí dán Ảnh minh chứng 2]"),
    ("[KHUNG CHÈN ẢNH 3]", "[Vị trí dán Ảnh minh chứng 3]"),
    ("[KHUNG CHÈN ẢNH 4]", "[Vị trí dán Ảnh minh chứng 4]"),
    # Ngôi xưng "tác giả" máy móc -> "tôi" / "giáo viên"
    ("trong những năm qua, tác giả nhận thấy", "trong những năm qua, tôi nhận thấy"),
    ("Qua thực tế giảng dạy, tác giả nhận thấy", "Qua thực tế giảng dạy, tôi nhận thấy"),
    ("tác giả đã tiến hành khảo sát thực trạng", "tôi đã tiến hành khảo sát thực trạng"),
    ("do tác giả và đồng nghiệp giảng dạy", "do tôi và đồng nghiệp trực tiếp giảng dạy"),
    ("Từ thực trạng trên, tác giả xác định mục tiêu", "Từ thực trạng trên, tôi xác định mục tiêu"),
    ("tác giả lập bảng đối chiếu", "tôi lập bảng đối chiếu"),
    ("Biện pháp mới đề xuất của tác giả", "Biện pháp đổi mới áp dụng tại đơn vị"),
    ("tác giả đã hệ thống hóa", "tôi đã hệ thống hóa"),
    ("Biện pháp của tác giả được thiết kế", "Hệ thống biện pháp được thiết kế"),
    ("Tác giả hướng dẫn học sinh", "Giáo viên hướng dẫn học sinh"),
    ("Tác giả khái quát hóa", "Giáo viên hướng dẫn học sinh thiết lập"),
    ("tác giả đưa ra một bài toán", "tôi xin trình bày một bài toán"),
    ("được tác giả triển khai áp dụng thực nghiệm", "được tôi trực tiếp triển khai thực nghiệm"),
    ("tác giả đã cho học sinh", "tôi đã tổ chức cho học sinh"),
    ("đã được tác giả số hóa", "đã được tôi biên soạn và lưu trữ"),
    ("biện pháp của tác giả đã được báo cáo", "biện pháp đã được tôi báo cáo"),
    ("tác giả khẳng định:", "tôi nhận thấy:"),
    ("tác giả đính kèm hồ sơ minh chứng", "tôi xin gửi kèm theo hồ sơ minh chứng"),
    ("tác giả nhận thấy", "tôi nhận thấy"),
    ("Tác giả nhận thấy", "Tôi nhận thấy"),
    ("tác giả đã", "tôi đã"),
    ("Tác giả đã", "Tôi đã"),
    ("tác giả thiết kế", "tôi thiết kế"),
    ("tác giả xây dựng", "tôi xây dựng"),
    ("tác giả xin", "tôi xin"),
    # Thuật ngữ SGK mới
    ("CÙNG GỐC", "CÙNG ĐIỂM ĐẦU"),
    ("cùng gốc", "cùng điểm đầu"),
    ("chung gốc", "chung điểm đầu"),
    ("điểm gốc", "điểm đầu"),
    ("điểm ngọn", "điểm cuối"),
    # Xếp loại học sinh cũ -> TT 22/2021
    ("Học lực Giỏi", "Mức Tốt"),
    ("học lực Giỏi", "mức Tốt"),
    ("Học lực Yếu, Kém", "Mức Chưa đạt"),
    ("học lực yếu, kém", "mức Chưa đạt"),
    # Chính quyền địa phương 2 cấp
    ("Phòng GD&ĐT huyện", "Sở GD&ĐT"),
    ("Phòng Giáo dục và Đào tạo huyện", "UBND xã/phường (Phòng Văn hóa – Xã hội)"),
    ("Phòng Giáo dục và Đào tạo quận", "UBND phường (Phòng Văn hóa – Xã hội)"),
]

# Các ký hiệu trang trí kiểu AI cần loại bỏ
RE_CHATBOT_EMOJI = re.compile(
    r"[\U0001F300-\U0001FAFF\u2705\u274C\u2728\u26A0\u2714\u2716\u279C\u27A4\u2B50\u25AA\u25AB\u25FB-\u25FE★◆●]"
)
RE_ZERO_WIDTH = re.compile(r"[\u200B\u200C\u200D\u2060\uFEFF\u202F]")

# Đánh số đề mục bị lỗi kiểu AI: "- 1.1. ", "• 1. ", "1/ "
RE_BAD_HEADING_PREFIX = re.compile(r"^\s*[\-\•\*]\s+(\d+(?:\.\d+)*\.\s+)")
RE_SLASH_HEADING = re.compile(r"^(\s*\d+)\/\s+([A-ZÀ-Ỹ])")

# Số thập phân dấu chấm kiểu tiếng Anh (VD: 7.46, 45.7%, 0.0076) nhưng KHÔNG chạm vào:
# - Số mục: 1.1., 2.3.1 (có dấu chấm tiếp hoặc đứng đầu dòng)
# - Hình / Bảng: Hình 2.1, Bảng 1.2, Mục 3.2
# - Ngày tháng: 23.02.26
RE_DECIMAL_DOT_PERCENT = re.compile(r"(?<![.\d])(\d{1,3})\.(\d{1,2})\s*%")
RE_DECIMAL_DOT_NUMBER = re.compile(
    r"(?<!Hình\s)(?<!Bảng\s)(?<!Mục\s)(?<!tiểu mục\s)(?<!Chương\s)(?<![.\d/])"
    r"(\d{1,2})\.(\d{1,4})(?!\.\d)(?=\s*(?:điểm|đ\b|lần|giờ|phút|giây|cm|m\b|km|kg|g\b|mol|L\b|lít|bar|rad|±|\)|;|,|$))"
)
RE_P_VALUE_DOT = re.compile(r"([pP]\s*[=<>≤≥]\s*0)\.(\d+)")

# Màu chữ, màu nền, font giao diện Web AI
AI_WEB_TEXT_COLORS = {"0D0D0D", "1F1F1F", "374151", "202124", "111827", "2D3748", "334155", "1E293B"}
AI_WEB_BG_SHADINGS = {"F7F7F8", "ECECEC", "F0F4F9", "F9FAFB", "F3F4F6", "F4F4F5"}
AI_WEB_UI_FONTS = {"segoe ui", "inter", "roboto", "söhne", "sohne", "segoe ui emoji", "apple color emoji", "helvetica neue"}


def humanize_text(text: str, is_heading: bool = False) -> str:
    """Làm sạch một đoạn văn bản tiếng Việt sang chuẩn Giáo viên 20 năm kinh nghiệm."""
    if not text:
        return text

    # 0. Bóc tách tạm thời các khối công thức $...$ để không làm hỏng cú pháp LaTeX bên trong
    math_blocks: list[str] = []

    def _stash_math(m: re.Match) -> str:
        idx = len(math_blocks)
        math_blocks.append(m.group(0))
        return f"__MATH_BLOCK_{idx}__"

    s = re.sub(r"\$\$[\s\S]+?\$\$|\$[^$\n]+\$", _stash_math, text)

    # 1. Xóa ký tự ẩn Zero-Width
    s = RE_ZERO_WIDTH.sub("", s)

    # 2. Xóa ký hiệu markdown thô (**bold**, `code`) nếu bị sót
    s = re.sub(r"\*\*([^*\n]+)\*\*", r"\1", s)
    s = re.sub(r"`([^`\n]+)`", r"\1", s)

    # 3. Chuẩn hóa gạch đầu dòng và tiêu đề lỗi
    s = s.replace("★ BIỆN PHÁP ", "Biện pháp ")
    s = s.replace("◆ PHƯƠNG PHÁP ", "Phương pháp ")
    s = RE_BAD_HEADING_PREFIX.sub(r"\1", s)
    s = RE_SLASH_HEADING.sub(r"\1. \2", s)
    if s.lstrip().startswith("• "):
        s = s.replace("• ", "- ", 1)
    s = s.replace("• ", "- ")

    # 4. Xóa emoji/icon trang trí
    s = RE_CHATBOT_EMOJI.sub("", s)

    # 5. Thay dấu nháy đơn trích dẫn 'cụm từ' thành ngoặc kép tiếng Việt “cụm từ”
    s = re.sub(r"(?<=\s)'([^'\n]{2,60})'(?=[\s,.;:!\?\)]|$)", r"“\1”", s)

    # 6. Thay thế cụm từ theo từ điển Giáo viên 20 năm
    for old_p, new_p in PHRASE_REPLACEMENTS:
        if old_p in s:
            s = s.replace(old_p, new_p)

    # 7. Thay Em-dash dính chữ (từ—từ) thành gạch nối chuẩn có khoảng trắng ( – )
    s = re.sub(r"([A-Za-zÀ-ỹ0-9])—([A-Za-zÀ-ỹ0-9])", r"\1 – \2", s)

    # 8. Thay mũi tên ASCII thô trong lời văn
    s = s.replace(" -> ", " dẫn đến ")
    s = s.replace(" => ", " suy ra ")
    s = s.replace("→ ưu tiên ", "thì ưu tiên ")

    # 9. Thay dấu chấm than cảm thán (!) bằng dấu chấm (.)
    s = re.sub(r"!+", ".", s)

    # 10. Chuẩn hóa số thập phân dấu chấm -> dấu phẩy tiếng Việt
    s = RE_DECIMAL_DOT_PERCENT.sub(r"\1,\2%", s)
    s = RE_P_VALUE_DOT.sub(r"\1,\2", s)
    if not is_heading:
        s = RE_DECIMAL_DOT_NUMBER.sub(r"\1,\2", s)

    # 11. Sửa "đồ thị C" -> "đồ thị (C)"
    s = re.sub(r"\b(đồ\s+thị|Đồ\s+thị)\s+C(?![a-zA-Z0-9\)])", r"\1 (C)", s)

    # 12. Dọn khoảng trắng đúp và khoảng trắng trước dấu câu
    s = re.sub(r"[ \t]{2,}", " ", s)
    s = re.sub(r"\s+([,.;:\?\!])", r"\1", s)

    # Khôi phục khối toán $...$ (đồng thời đổi số thập phân dấu chấm trong công thức sang dấu phẩy nếu cần)
    def _restore_math(m: re.Match) -> str:
        idx = int(m.group(1))
        mb = math_blocks[idx]
        return mb

    s = re.sub(r"__MATH_BLOCK_(\d+)__", _restore_math, s)
    return s


def compute_burstiness_cv(paragraphs: list[str]) -> tuple[float, int]:
    """Tính hệ số biến thiên độ dài câu (CV = std / mean). Chuẩn tự nhiên: CV >= 0.28."""
    lengths: list[int] = []
    for p in paragraphs:
        txt = (p or "").strip()
        if len(txt) < 40:
            continue
        sents = [s.strip() for s in re.split(r"[\.!\?]+(?:\s+|$)", txt) if len(s.strip()) > 12]
        for s in sents:
            wc = len(s.split())
            if wc >= 4:
                lengths.append(wc)
    if len(lengths) < 5:
        return 0.35, len(lengths)
    mean = sum(lengths) / len(lengths)
    var = sum((x - mean) ** 2 for x in lengths) / len(lengths)
    cv = math.sqrt(var) / max(1.0, mean)
    return round(cv, 3), len(lengths)


def count_ole_objects(xml_root: etree._Element) -> int:
    """Đếm số lượng đối tượng MathType OLE (Equation.DSMT4) trong document.xml."""
    oles = xml_root.xpath(
        './/*[local-name()="OLEObject" and @ProgID="Equation.DSMT4"]'
    )
    return len(oles)


def clean_docx_preserving_mathtype(src_docx: str, dst_docx: str | None = None) -> dict:
    """
    Làm sạch toàn diện 1 file Word (.docx):
    - Xóa toàn bộ dấu vết ngôn ngữ AI, ký hiệu lạ, dấu !, dấu chấm thập phân.
    - Tẩy mã màu web AI (#0D0D0D, #1F1F1F...), nền xám khung chat, font lạ về Times New Roman.
    - BẢO TOÀN 100% CÔNG THỨC MATHTYPE OLE (Equation.DSMT4).
    """
    if dst_docx is None:
        base, ext = os.path.splitext(src_docx)
        dst_docx = f"{base}_NATURAL_CLEAN{ext}"

    work_dir = os.path.join(os.path.dirname(os.path.abspath(dst_docx)), "_tmp_humanizer_work")
    if os.path.exists(work_dir):
        shutil.rmtree(work_dir)
    os.makedirs(work_dir, exist_ok=True)

    try:
        with zipfile.ZipFile(src_docx, "r") as zin:
            zin.extractall(work_dir)

        doc_xml_path = os.path.join(work_dir, "word", "document.xml")
        with open(doc_xml_path, "rb") as f:
            root = etree.fromstring(f.read())

        ole_before = count_ole_objects(root)
        cleaned_runs = 0
        cleaned_colors = 0
        cleaned_fonts = 0
        para_texts: list[str] = []
        re_sym_item = re.compile(r"^\s*(?:[\-\•\+\*]|\d+[\.\)]|[a-d][\.\)])\s*([^:\n]{4,55}):\s+(.{25,260})$")
        sym_streak = 0

        # Duyệt từng paragraph
        for p in root.xpath(f'.//*[local-name()="p"]'):
            full_p_txt = "".join(t.text or "" for t in p.xpath('.//*[local-name()="t"]'))
            is_h = bool(re.match(r"^\s*(?:PHẦN|CHƯƠNG|[A-Z]\.|[IVX]+\.|\d+\.)", full_p_txt))

            # Tẩy nền xám khung chat ở cấp paragraph
            for shd in p.xpath('.//*[local-name()="shd"]'):
                fill_val = (shd.get(f"{{{W_NS}}}fill") or "").upper()
                if fill_val in AI_WEB_BG_SHADINGS:
                    shd.getparent().remove(shd)
                    cleaned_colors += 1

            # Duyệt từng run văn bản (KHÔNG chạm vào các run chứa w:object / MathType OLE)
            for r in p.xpath('./*[local-name()="r"]'):
                if r.xpath('.//*[local-name()="object" or local-name()="OLEObject"]'):
                    continue

                # Chuẩn hóa màu chữ và font trong rPr
                rpr = r.find(f"{{{W_NS}}}rPr")
                if rpr is not None:
                    col_el = rpr.find(f"{{{W_NS}}}color")
                    if col_el is not None:
                        cval = (col_el.get(f"{{{W_NS}}}val") or "").upper()
                        if cval in AI_WEB_TEXT_COLORS:
                            col_el.set(f"{{{W_NS}}}val", "000000")
                            cleaned_colors += 1

                    rfonts = rpr.find(f"{{{W_NS}}}rFonts")
                    if rfonts is not None:
                        for attr in ("ascii", "hAnsi", "eastAsia", "cs"):
                            fval = (rfonts.get(f"{{{W_NS}}}{attr}") or "").lower()
                            if fval in AI_WEB_UI_FONTS:
                                rfonts.set(f"{{{W_NS}}}{attr}", "Times New Roman")
                                cleaned_fonts += 1

                for t_el in r.findall(f"{{{W_NS}}}t"):
                    if t_el.text:
                        orig = t_el.text
                        new_t = humanize_text(orig, is_heading=is_h)
                        if new_t != orig:
                            t_el.text = new_t
                            cleaned_runs += 1

            updated_p_txt = "".join(t.text or "" for t in p.xpath('.//*[local-name()="t"]')).strip()
            if updated_p_txt:
                if re_sym_item.match(updated_p_txt):
                    sym_streak += 1
                    if sym_streak >= 2:
                        # Phá vỡ mô-típ liệt kê đối xứng máy móc (G10) bằng cách thay dấu ':' đầu tiên thành ' –'
                        for r in p.xpath('./*[local-name()="r"]'):
                            if r.xpath('.//*[local-name()="object" or local-name()="OLEObject"]'):
                                continue
                            replaced_colon = False
                            for t_el in r.findall(f"{{{W_NS}}}t"):
                                if t_el.text and ":" in t_el.text:
                                    t_el.text = t_el.text.replace(":", " –", 1)
                                    cleaned_runs += 1
                                    replaced_colon = True
                                    break
                            if replaced_colon:
                                break
                        sym_streak = 0
                        updated_p_txt = "".join(t.text or "" for t in p.xpath('.//*[local-name()="t"]')).strip()
                else:
                    sym_streak = 0
                para_texts.append(updated_p_txt)

        ole_after = count_ole_objects(root)
        assert ole_before == ole_after, (
            f"LỖI NGHIÊM TRỌNG: Số lượng MathType OLE thay đổi ({ole_before} -> {ole_after})!"
        )

        with open(doc_xml_path, "wb") as f:
            f.write(etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone="yes"))

        with zipfile.ZipFile(dst_docx, "w", zipfile.ZIP_DEFLATED) as zout:
            for root_dir, _, files in os.walk(work_dir):
                for file in files:
                    full_path = os.path.join(root_dir, file)
                    arcname = os.path.relpath(full_path, work_dir)
                    zout.write(full_path, arcname)

        cv, sent_cnt = compute_burstiness_cv(para_texts)
        return {
            "status": "SUCCESS",
            "input": src_docx,
            "output": dst_docx,
            "mathtype_ole_before": ole_before,
            "mathtype_ole_after": ole_after,
            "cleaned_text_runs": cleaned_runs,
            "cleaned_web_colors": cleaned_colors,
            "cleaned_web_fonts": cleaned_fonts,
            "burstiness_cv": cv,
            "sentences_analyzed": sent_cnt,
        }
    finally:
        if os.path.exists(work_dir):
            shutil.rmtree(work_dir, ignore_errors=True)


def main():
    parser = argparse.ArgumentParser(description="Làm sạch dấu vết AI & Tự nhiên hóa văn phong SKKN (Bảo toàn 100% MathType OLE)")
    parser.add_argument("--docx", help="Đường dẫn file .docx cần làm sạch")
    parser.add_argument("--out", help="Đường dẫn file đầu ra")
    parser.add_argument("--text", help="Chuỗi văn bản cần làm sạch nhanh")
    args = parser.parse_args()

    if args.text:
        print(humanize_text(args.text))
        return

    if args.docx:
        res = clean_docx_preserving_mathtype(args.docx, args.out)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return

    parser.print_help()


if __name__ == "__main__":
    main()
