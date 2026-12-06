# -*- coding: utf-8 -*-
"""
ai_forensics_scanner.py
───────────────────────
Quét Pháp y Ký hiệu AI, Mã nền XML Web Paste, Văn phong LLM (Stylometry) & Trùng lặp Nội bộ
theo đúng Nhóm G (G01 -> G15) trong Bộ 65 Tiêu chí Vàng Thẩm định SKKN v3.0.
"""
from __future__ import annotations

import os
import re
import sys
import math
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

from .skkn_extractor import SKKNData


@dataclass
class AIForensicHit:
    code: str             # G01 .. G10, G13
    category: str         # Nhãn nhóm dấu hiệu
    paragraph_idx: int    # Chỉ số đoạn văn (1-based khi hiển thị)
    snippet: str          # Đoạn trích bằng chứng ngắn
    detail: str           # Mô tả chi tiết dấu vết
    weight: float = 1.0   # Trọng số tính điểm rủi ro AI
    fixable: bool = False


@dataclass
class AIForensicsReport:
    hits: list[AIForensicHit] = field(default_factory=list)
    counts_by_code: dict[str, int] = field(default_factory=dict)
    burstiness_cv: float = 0.5          # Hệ số biến thiên độ dài câu (CV = std / mean)
    sentence_count_analyzed: int = 0
    cliche_count: int = 0
    cliche_per_1k_words: float = 0.0
    symmetrical_bullet_count: int = 0
    corpus_max_similarity: float = 0.0
    corpus_matched_file: str = ""
    risk_score: float = 0.0             # 0 -> 100
    risk_level: str = "THẤP"            # THẤP / TRUNG BÌNH / CAO / RẤT CAO (BẰNG CHỨNG RÕ)

    def add_hit(self, hit: AIForensicHit):
        self.hits.append(hit)
        self.counts_by_code[hit.code] = self.counts_by_code.get(hit.code, 0) + 1


# ── REGEX BỘ QUÉT 7 NHÓM KÝ HIỆU VẬT LÝ & XML ───────────────────────────────

RE_MD_BOLD_ITALIC = re.compile(r"(\*\*[^*\n]{2,120}\*\*|__[^_\n]{2,120}__)")
RE_MD_HEADING = re.compile(r"^\s*#{1,6}\s+\S+")
RE_MD_HR = re.compile(r"^\s*(?:---|\*\*\*|___)\s*$")
RE_MD_BACKTICK = re.compile(r"`[^`\n]{1,80}`|```")
RE_MD_PIPE_TABLE = re.compile(r"^\s*\|.*\|.*\|\s*$")

RE_LATEX_DELIM = re.compile(r"(\\\(.+?\\\)|\\\[.+?\\\]|\$\$.+?\$\$|\$[A-Za-z0-9\\][^$\n]{0,100}[+\-=^_{}\\]+[^$\n]{0,80}\$)")
RE_LATEX_CMD = re.compile(r"\\(?:frac|sqrt|sum|int|rightarrow|Rightarrow|Leftrightarrow|times|cdot|Delta|alpha|beta|gamma|le|ge|neq)\b")
RE_ASCII_ARROW_RAW = re.compile(r"(?<!-)(?:->|=>|-->)(?!>)")
RE_RAW_SUP_SUB = re.compile(r"\b(?:[A-Za-z]\^\d+|H_2O|H_2SO_4|CO_2|O_2|SO_2|CaCO_3|NaOH|Fe_2O_3)\b")

# Dải Emoji & Dingbats phổ biến của Chatbot
RE_CHATBOT_EMOJI = re.compile(
    r"[\U0001F300-\U0001FAFF\u2705\u274C\u2728\u26A0\u2714\u2716\u279C\u27A4\u2B50\u25AA\u25AB\u25FB-\u25FE]"
)

# Ký hiệu trích dẫn đặc trưng của AI
RE_OPENAI_CITE = re.compile(r"【[^】]*†[^】]*】")
RE_UTM_AI = re.compile(r"utm_source=(?:chatgpt\.com|openai|perplexity|claude|gemini)", re.IGNORECASE)
RE_MD_LINK = re.compile(r"\[[^\]]{2,80}\]\(https?://[^\)]+\)")
RE_NUMERIC_CITE = re.compile(r"(?<!\d)\[(\d{1,2}(?:\s*,\s*\d{1,2})*)\](?!\d)")

# Khung điền khuyết (Placeholder) & Lời thoại mở/kết của Chatbot
RE_PLACEHOLDER = re.compile(
    r"\[\s*(?:tên\s+trường|tên\s+lớp|tên\s+tác\s+giả|tên\s+đơn\s+vị|tên\s+học\s+sinh|năm\s+học|"
    r"điền\s+[^]]+|chèn\s+[^]]+|bổ\s+sung\s+[^]]+|số\s+liệu\s*[^]]*|ví\s+dụ\s*:[^]]+|x|xx|\.\.\.)\s*\]",
    re.IGNORECASE
)
RE_CHATBOT_CHATTER = re.compile(
    r"^(?:dưới đây là (?:bản|nội dung|phần|đề cương|chi tiết)|chắc chắn rồi[\!\,\.]|"
    r"tuyệt vời[\!\,\.]|hy vọng (?:nội dung|gợi ý|bài viết|phần) trên giúp ích|"
    r"(?:bạn|thầy/cô|thầy cô) có muốn (?:tôi|mình|em) viết tiếp|nếu (?:bạn|thầy/cô) cần chỉnh sửa thêm)",
    re.IGNORECASE
)

# Em-dash dính liền chữ kiểu tiếng Anh & Ký tự Zero-Width ẩn
RE_TIGHT_EMDASH = re.compile(r"[A-Za-zÀ-ỹ0-9]—[A-Za-zÀ-ỹ0-9]")
RE_ZERO_WIDTH = re.compile(r"[\u200B\u200C\u200D\u2060\uFEFF\u202F]")

# Mã màu & Font giao diện Web của ChatGPT / Gemini / Claude / Copilot
AI_WEB_TEXT_COLORS = {"0D0D0D", "1F1F1F", "374151", "202124", "111827", "2D3748", "334155", "1E293B"}
AI_WEB_BG_SHADINGS = {"F7F7F8", "ECECEC", "F0F4F9", "F9FAFB", "F3F4F6", "F4F4F5", "F8FAFC"}
AI_WEB_UI_FONTS = {"segoe ui", "inter", "roboto", "söhne", "sohne", "segoe ui emoji", "apple color emoji", "helvetica neue", "ui-sans-serif"}

# Cụm từ cửa miệng sáo rỗng đặc trưng của LLM tiếng Việt trong SKKN
LLM_CLICHE_PATTERNS = [
    r"trong bối cảnh đổi mới căn bản,?\s*toàn diện",
    r"trong kỷ nguyên số",
    r"thời đại cách mạng công nghiệp 4\.0",
    r"không thể phủ nhận rằng",
    r"đóng vai trò (?:vô cùng )?(?:then chốt|cốt lõi|quan trọng hàng đầu)",
    r"chìa khóa vàng",
    r"mở ra một chân trời mới",
    r"tối ưu hóa trải nghiệm học tập",
    r"đánh thức tiềm năng",
    r"lan tỏa nguồn cảm hứng",
    r"tạo bước đột phá mạnh mẽ",
    r"không chỉ giúp [^\.;]{5,80} mà còn góp phần",
    r"^(?:hơn nữa|thêm vào đó|mặt khác|tóm lại|kết luận là)\s*,",
]
RE_LLM_CLICHES = [re.compile(pat, re.IGNORECASE) for pat in LLM_CLICHE_PATTERNS]

# Mẫu liệt kê đối xứng kiểu AI: Bắt đầu bằng bullet/số + cụm danh từ ngắn + dấu hai chấm + giải thích
RE_SYMMETRIC_ITEM = re.compile(r"^\s*(?:[\-\•\+\*]|\d+[\.\)]|[a-d][\.\)])\s*([^:\n]{4,55}):\s+(.{25,260})$")


def _clip(text: str, max_len: int = 110) -> str:
    s = re.sub(r"\s+", " ", text.strip())
    return s if len(s) <= max_len else s[: max_len - 3] + "..."


def build_text_shingles(txt: str, k: int = 5) -> set[str]:
    """Tạo tập cụm k-gram từ liên tiếp phục vụ so trùng lặp nội bộ và ma trận Hội đồng."""
    words = re.findall(r"[a-zà-ỹ0-9]+", (txt or "").lower())
    if len(words) < k:
        return set()
    return {" ".join(words[i: i + k]) for i in range(len(words) - k + 1)}


def compute_shingle_similarity(base_set: set[str], other_set: set[str]) -> float:
    """Tính tỷ lệ tương đồng (%) kết hợp Jaccard & Containment giữa hai văn bản."""
    if not base_set or not other_set:
        return 0.0
    inter = len(base_set & other_set)
    union = len(base_set | other_set)
    sim = max(inter / max(1, union), inter / max(1, len(base_set)))
    return round(sim * 100.0, 1)


def _compute_corpus_similarity(target_text: str, corpus_dir: str) -> tuple[float, str]:
    """Tính độ tương đồng 5-gram với thư mục kho SKKN cũ (nếu có)."""
    if not corpus_dir or not os.path.isdir(corpus_dir):
        return 0.0, ""

    base_set = build_text_shingles(target_text, k=5)
    if not base_set:
        return 0.0, ""

    best_sim = 0.0
    best_file = ""
    from .skkn_extractor import extract_skkn_data

    for fname in os.listdir(corpus_dir):
        fpath = os.path.join(corpus_dir, fname)
        if not os.path.isfile(fpath) or not fname.lower().endswith((".docx", ".pdf", ".txt")):
            continue
        if fname.startswith("~$") or os.path.abspath(fpath) == os.path.abspath(corpus_dir):
            continue
        try:
            if fname.lower().endswith(".txt"):
                with open(fpath, "r", encoding="utf-8", errors="ignore") as f:
                    other_txt = f.read()
            else:
                other_data = extract_skkn_data(fpath)
                other_txt = "\n".join(p.text for p in other_data.paragraphs)
            other_set = build_text_shingles(other_txt, k=5)
            sim = compute_shingle_similarity(base_set, other_set)
            if sim > best_sim and sim < 99.9:  # Bỏ qua chính file đó nếu nằm chung thư mục
                best_sim = sim
                best_file = fname
        except Exception:
            continue

    return best_sim, best_file


def scan_ai_forensics(data: SKKNData, corpus_dir: str = "") -> AIForensicsReport:
    """Chạy toàn bộ bộ quét dấu hiệu AI 7 lớp vật lý/XML + Stylometry."""
    rpt = AIForensicsReport()
    has_ref_section = data.detected_sections.get("references", False)

    sentence_lengths: list[int] = []
    streak_symmetric = 0
    web_color_paras = 0
    web_bg_paras = 0
    web_font_paras = 0

    for p in data.paragraphs:
        txt = p.text or ""
        stripped = txt.strip()
        if not stripped:
            streak_symmetric = 0
            continue

        p_num = p.index + 1

        # G01: Markdown thô
        if RE_MD_BOLD_ITALIC.search(stripped) or RE_MD_HEADING.search(stripped) or RE_MD_HR.search(stripped) or RE_MD_BACKTICK.search(stripped) or RE_MD_PIPE_TABLE.search(stripped):
            rpt.add_hit(AIForensicHit(
                code="G01", category="Markdown thô bị sót", paragraph_idx=p_num,
                snippet=_clip(stripped), detail="Còn nguyên ký hiệu định dạng Markdown (**, ###, ---, `...` hoặc |...|) chưa chuyển sang Word.",
                weight=8.0, fixable=True
            ))

        # G02: LaTeX / Toán thô của Chatbot
        if RE_LATEX_DELIM.search(stripped) or RE_LATEX_CMD.search(stripped) or RE_ASCII_ARROW_RAW.search(stripped) or RE_RAW_SUP_SUB.search(stripped):
            rpt.add_hit(AIForensicHit(
                code="G02", category="Ký hiệu Toán/LaTeX thô", paragraph_idx=p_num,
                snippet=_clip(stripped), detail="Sót cú pháp LaTeX ($...$, \\(...\\), \\frac, \\sqrt) hoặc mũi tên/chỉ số thô (->, x^2, H_2SO_4).",
                weight=7.0, fixable=True
            ))

        # G03: Emoji / Icon trang trí Chatbot
        emojis = RE_CHATBOT_EMOJI.findall(stripped)
        if emojis:
            rpt.add_hit(AIForensicHit(
                code="G03", category="Emoji & Icon Chatbot", paragraph_idx=p_num,
                snippet=_clip(stripped), detail=f"Chứa biểu tượng trang trí kiểu Chatbot ({' '.join(dict.fromkeys(emojis))}) trái quy chuẩn SKKN.",
                weight=9.0, fixable=True
            ))

        # G04: Trích dẫn tự động của AI Search / File Search
        all_p_text_and_urls = stripped + " " + " ".join(p.urls)
        if RE_OPENAI_CITE.search(stripped) or RE_UTM_AI.search(all_p_text_and_urls) or RE_MD_LINK.search(stripped):
            rpt.add_hit(AIForensicHit(
                code="G04", category="Bằng chứng thép Trích dẫn AI", paragraph_idx=p_num,
                snippet=_clip(all_p_text_and_urls), detail="Dính mã trích dẫn đặc thù của AI (【...†...】, ?utm_source=chatgpt.com hoặc link Markdown).",
                weight=25.0, fixable=True
            ))
        elif p.section_role not in ("references", "toc") and RE_NUMERIC_CITE.search(stripped) and not has_ref_section:
            rpt.add_hit(AIForensicHit(
                code="G04", category="Chú thích số [1] mồ côi", paragraph_idx=p_num,
                snippet=_clip(stripped), detail="Có ký hiệu trích dẫn [1], [2] cuối câu kiểu AI Search nhưng bài không có Danh mục TLTK đối ứng.",
                weight=8.0, fixable=False
            ))

        # G05: Khung điền khuyết Placeholder & Thoại mở/kết của Chatbot
        if RE_PLACEHOLDER.search(stripped) or RE_CHATBOT_CHATTER.search(stripped):
            rpt.add_hit(AIForensicHit(
                code="G05", category="Sót Placeholder / Thoại AI", paragraph_idx=p_num,
                snippet=_clip(stripped), detail="Quên xóa khung nhắc điền ([Tên trường], [Điền số liệu...]) hoặc câu rào đón mở/kết của Chatbot.",
                weight=25.0, fixable=False
            ))

        # G06: Em-dash dính chữ & Ký tự Zero-Width ẩn
        has_zw = bool(RE_ZERO_WIDTH.search(txt))
        has_em = bool(RE_TIGHT_EMDASH.search(stripped))
        if has_zw or has_em:
            detail_g6 = []
            if has_em:
                detail_g6.append("dấu gạch ngang dài '—' viết dính sát chữ kiểu tiếng Anh")
            if has_zw:
                detail_g6.append("ký tự trắng ẩn Zero-Width từ trình duyệt web AI")
            rpt.add_hit(AIForensicHit(
                code="G06", category="Dấu câu ngoại lai & Unicode ẩn", paragraph_idx=p_num,
                snippet=_clip(stripped), detail="Phát hiện " + " và ".join(detail_g6) + ".",
                weight=4.0, fixable=True
            ))

        # G07: Pháp y mã nền XML (Web Paste Colors / Shading / Fonts)
        bad_colors = [c for c in p.text_colors_hex if c in AI_WEB_TEXT_COLORS]
        bad_bgs = [b for b in p.bg_shading_hex if b in AI_WEB_BG_SHADINGS]
        bad_fonts = [f for f in p.font_names if f.lower() in AI_WEB_UI_FONTS]
        if bad_colors or bad_bgs or bad_fonts:
            if bad_colors:
                web_color_paras += 1
            if bad_bgs:
                web_bg_paras += 1
            if bad_fonts:
                web_font_paras += 1
            # Ghi nhận tối đa 15 mẫu tiêu biểu để không làm tràn biên bản nếu cả bài bị paste
            if rpt.counts_by_code.get("G07", 0) < 15:
                parts = []
                if bad_colors:
                    parts.append(f"màu chữ web #{bad_colors[0]}")
                if bad_bgs:
                    parts.append(f"nền xám khung chat #{bad_bgs[0]}")
                if bad_fonts:
                    parts.append(f"font giao diện '{bad_fonts[0]}'")
                rpt.add_hit(AIForensicHit(
                    code="G07", category="Pháp y XML Paste từ Web AI", paragraph_idx=p_num,
                    snippet=_clip(stripped), detail="Dính " + ", ".join(parts) + " khi copy trực tiếp từ cửa sổ trình duyệt AI.",
                    weight=3.5, fixable=True
                ))
            else:
                rpt.counts_by_code["G07"] = rpt.counts_by_code.get("G07", 0) + 1

        # Chỉ phân tích Stylometry (G08, G09, G10) trên phần nội dung chính
        if p.section_role in ("intro", "theory", "reality", "solutions", "effectiveness", "conclusion"):
            # G08: Thu thập độ dài câu (số từ mỗi câu)
            if not p.is_heading and len(stripped) > 40:
                sents = [s.strip() for s in re.split(r"[\.!\?]+(?:\s+|$)", stripped) if len(s.strip()) > 15]
                for s in sents:
                    wc_s = len(s.split())
                    if wc_s >= 5:
                        sentence_lengths.append(wc_s)

            # G09: Cụm từ sáo rỗng cửa miệng của LLM
            for creg in RE_LLM_CLICHES:
                m_c = creg.search(stripped)
                if m_c:
                    rpt.cliche_count += 1
                    if rpt.counts_by_code.get("G09", 0) < 12:
                        rpt.add_hit(AIForensicHit(
                            code="G09", category="Cụm từ sáo rỗng kiểu LLM", paragraph_idx=p_num,
                            snippet=_clip(stripped), detail=f"Sử dụng cụm từ khuôn mẫu đặc trưng của AI: '{m_c.group(0)}'.",
                            weight=2.0, fixable=False
                        ))
                    else:
                        rpt.counts_by_code["G09"] = rpt.counts_by_code.get("G09", 0) + 1

            # G10: Cấu trúc liệt kê đối xứng máy móc
            if RE_SYMMETRIC_ITEM.match(stripped):
                streak_symmetric += 1
                if streak_symmetric == 3:
                    rpt.symmetrical_bullet_count += 1
                    rpt.add_hit(AIForensicHit(
                        code="G10", category="Liệt kê đối xứng rập khuôn", paragraph_idx=p_num,
                        snippet=_clip(stripped), detail="Chuỗi ≥ 3 ý liên tiếp lặp đúng công thức 'Nhãn ngắn + dấu hai chấm + câu giải thích đều nhau' đặc trưng của AI.",
                        weight=4.0, fixable=False
                    ))
            else:
                streak_symmetric = 0

    # Tính G08 Burstiness (Hệ số biến thiên CV = độ lệch chuẩn / trung bình độ dài câu)
    rpt.sentence_count_analyzed = len(sentence_lengths)
    if len(sentence_lengths) >= 12:
        mean_len = sum(sentence_lengths) / len(sentence_lengths)
        variance = sum((x - mean_len) ** 2 for x in sentence_lengths) / len(sentence_lengths)
        std_len = math.sqrt(variance)
        rpt.burstiness_cv = round(std_len / max(1.0, mean_len), 3)
        if rpt.burstiness_cv < 0.27:
            rpt.add_hit(AIForensicHit(
                code="G08", category="Nhịp câu đều máy móc (Low Burstiness)", paragraph_idx=1,
                snippet=f"Độ biến thiên độ dài câu CV = {rpt.burstiness_cv} (< 0.27 trên {len(sentence_lengths)} câu)",
                detail="Các câu văn dài gần bằng nhau xuyên suốt toàn bài, thiếu sự ngắt nhịp tự nhiên của người viết.",
                weight=10.0, fixable=False
            ))

    # Mật độ cụm từ sáo rỗng / 1.000 từ
    if data.body_words > 0:
        rpt.cliche_per_1k_words = round(rpt.cliche_count * 1000.0 / data.body_words, 2)

    # G13: So khớp kho SKKN nội bộ (nếu có)
    if corpus_dir:
        full_body_txt = "\n".join(p.text for p in data.paragraphs if p.section_role not in ("cover", "toc", "references"))
        sim_pct, matched_name = _compute_corpus_similarity(full_body_txt, corpus_dir)
        rpt.corpus_max_similarity = sim_pct
        rpt.corpus_matched_file = matched_name
        if sim_pct >= 25.0:
            rpt.add_hit(AIForensicHit(
                code="G13", category="Trùng lặp cao với kho SKKN cũ", paragraph_idx=1,
                snippet=f"Tương đồng {sim_pct}% với '{matched_name}'",
                detail=f"Tỷ lệ trùng lặp cụm 5 từ đạt {sim_pct}% (vượt ngưỡng an toàn 25%) so với tài liệu '{matched_name}'.",
                weight=20.0, fixable=False
            ))

    # Tổng hợp Điểm Rủi ro Phụ thuộc AI (0 -> 100)
    raw_score = 0.0
    if rpt.counts_by_code.get("G04", 0) > 0:
        raw_score += 35.0
    if rpt.counts_by_code.get("G05", 0) > 0:
        raw_score += 35.0
    raw_score += min(20.0, rpt.counts_by_code.get("G01", 0) * 6.0)
    raw_score += min(15.0, rpt.counts_by_code.get("G02", 0) * 5.0)
    raw_score += min(20.0, rpt.counts_by_code.get("G03", 0) * 7.0)
    raw_score += min(12.0, rpt.counts_by_code.get("G06", 0) * 3.0)
    if web_color_paras > 0 or web_bg_paras > 0 or web_font_paras > 0:
        raw_score += min(22.0, 8.0 + (web_color_paras + web_bg_paras) * 1.5)
    if rpt.burstiness_cv < 0.27 and rpt.sentence_count_analyzed >= 12:
        raw_score += 12.0
    if rpt.cliche_per_1k_words >= 4.0:
        raw_score += min(18.0, rpt.cliche_per_1k_words * 2.5)
    raw_score += min(15.0, rpt.symmetrical_bullet_count * 5.0)

    rpt.risk_score = round(min(100.0, raw_score), 1)
    if rpt.risk_score >= 60.0 or rpt.counts_by_code.get("G04", 0) > 0 or rpt.counts_by_code.get("G05", 0) > 0:
        rpt.risk_level = "RẤT CAO (CÓ BẰNG CHỨNG RÕ)"
    elif rpt.risk_score >= 35.0:
        rpt.risk_level = "CAO"
    elif rpt.risk_score >= 15.0:
        rpt.risk_level = "TRUNG BÌNH"
    else:
        rpt.risk_level = "THẤP (AN TOÀN)"

    return rpt
