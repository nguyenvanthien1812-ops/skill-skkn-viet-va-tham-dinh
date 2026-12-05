# -*- coding: utf-8 -*-
"""
auto_fixer.py
─────────────
Tự động làm sạch dấu vết AI, chuẩn hóa thể thức A4, ẩn danh chấm mù (rọc phách)
và chuyển công thức LaTeX thô / OMML sang chuẩn MathType OLE (Equation.DSMT4) qua Local Engine.

QUY TẮC TỐI THƯỢNG:
  - Thao tác trực tiếp trên các node XML <w:t>, <w:rPr>, <w:pPr>, <w:sectPr>, docProps/core.xml.
  - TUYỆT ĐỐI KHÔNG gán đè `paragraph.text = ...` để bảo toàn 100% đối tượng MathType OLE
    (<w:object><o:OLEObject ProgID="Equation.DSMT4".../></w:object>), hình vẽ và ô bảng gộp!
"""
from __future__ import annotations

import os
import re
import sys
import copy
import shutil
import zipfile
import tempfile
import lxml.etree as ET

from .data_auditor import EXPIRED_LEGAL_MAP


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

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "o": "urn:schemas-microsoft-com:office:office",
    "m": "http://schemas.openxmlformats.org/officeDocument/2006/math",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "dc": "http://purl.org/dc/elements/1.1/",
    "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "ep": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
}
W_NS = f"{{{NS['w']}}}"

AI_WEB_TEXT_COLORS = {"0D0D0D", "1F1F1F", "374151", "202124", "111827", "2D3748", "334155", "1E293B"}
AI_WEB_BG_SHADINGS = {"F7F7F8", "ECECEC", "F0F4F9", "F9FAFB", "F3F4F6", "F4F4F5", "F8FAFC"}
AI_WEB_UI_FONTS = {"segoe ui", "inter", "roboto", "söhne", "sohne", "segoe ui emoji", "apple color emoji", "helvetica neue", "ui-sans-serif"}

RE_CHATBOT_EMOJI = re.compile(
    r"[\U0001F300-\U0001FAFF\u2705\u274C\u2728\u26A0\u2714\u2716\u279C\u27A4\u2B50\u25AA\u25AB\u25FB-\u25FE]\s*"
)
RE_ZERO_WIDTH = re.compile(r"[\u200B\u200C\u200D\u2060\uFEFF\u202F]")
RE_OPENAI_CITE = re.compile(r"【[^】]*†[^】]*】")
RE_UTM_PARAM = re.compile(r"([?&])utm_(?:source|medium|campaign)=[^&#\s\)\]]+&?", re.IGNORECASE)
RE_RAW_CHEM = re.compile(r"\b(H_2O|H_2SO_4|CO_2|O_2|SO_2|CaCO_3|Fe_2O_3|Al_2O_3|HNO_3|HCl)\b")
RE_RAW_ALG = re.compile(r"(?<!\$)\b([xyabn]\^[234])\b(?!\$)")
RE_MD_BOLD_PAIR = re.compile(r"\*\*([^*\n]{1,120})\*\*")
RE_MD_PIPE_LINE = re.compile(r"^\s*\|.*\|.*\|\s*$")
RE_MD_PIPE_SEP = re.compile(r"^\s*\|[\s:\-\|]+\|\s*$")
RE_PLACEHOLDER_HIGHLIGHT = re.compile(
    r"\[\s*(?:tên\s+trường|tên\s+lớp|tên\s+tác\s+giả|tên\s+đơn\s+vị|tên\s+học\s+sinh|năm\s+học|"
    r"điền\s+[^]]+|chèn\s+[^]]+|bổ\s+sung\s+[^]]+|số\s+liệu\s*[^]]*|ví\s+dụ\s*:[^]]+|x|xx|\.\.\.)\s*\]",
    re.IGNORECASE,
)


def _anonymize_text_snippet(text: str, author_name_hint: str = "", school_name_hint: str = "") -> str:
    """Dùng chung cho cả chính văn, bảng biểu và Header/Footer để ẩn danh chấm mù."""
    s = re.sub(
        r"(Trường\s+(?:Mầm non|Tiểu học|THCS|THPT|TH&THCS))\s+[A-ZÀ-Ỹ][A-Za-zÀ-ỹ]+(?:\s+[A-ZÀ-Ỹ][A-Za-zÀ-ỹ0-9]+){1,3}",
        r"\1 X", text,
    )
    s = re.sub(r"\b0[35789]\d{8}\b", "09xxxxxxxx", s)
    if author_name_hint and len(author_name_hint) > 4:
        s = re.sub(re.escape(author_name_hint), "[Tác giả]", s, flags=re.IGNORECASE)
    if school_name_hint and len(school_name_hint) > 4:
        s = re.sub(re.escape(school_name_hint), "Trường X", s, flags=re.IGNORECASE)
    return s


def _split_run_for_md_and_placeholders(p_el, r_el, clean_md: bool, highlight_ph: bool) -> list:
    """
    Tách run <w:r> thuần văn bản thành các run con để:
      - Chỉ in đậm đúng phần nằm trong **...** (không in đậm lan sang cả câu).
      - Tô highlight vàng đúng khung [Placeholder] nhắc tác giả điền thật.
    Trả về danh sách các <w:r> hiện hành sau tách (hoặc [r_el] nếu không cần/không an toàn để tách).
    """
    if r_el.find(f"{W_NS}object") is not None or r_el.xpath(".//o:OLEObject", namespaces=NS) or r_el.find(f"{W_NS}drawing") is not None:
        return [r_el]
    # Chỉ tách run đơn giản thuần chứa rPr + đúng 1 <w:t>
    other_children = [c for c in r_el if c.tag not in (f"{W_NS}rPr", f"{W_NS}t")]
    t_children = r_el.findall(f"{W_NS}t")
    if other_children or len(t_children) != 1 or not t_children[0].text:
        return [r_el]

    raw = t_children[0].text
    has_bold_pair = bool(clean_md and RE_MD_BOLD_PAIR.search(raw))
    has_ph = bool(highlight_ph and RE_PLACEHOLDER_HIGHLIGHT.search(raw))
    if not has_bold_pair and not has_ph:
        return [r_el]

    # Tokenize thành các đoạn (text, add_bold, add_yellow_highlight)
    combined_pat = re.compile(
        r"(\*\*[^*\n]{1,120}\*\*)|(" + RE_PLACEHOLDER_HIGHLIGHT.pattern + r")",
        re.IGNORECASE,
    )
    tokens: list[tuple[str, bool, bool]] = []
    pos = 0
    for m in combined_pat.finditer(raw):
        if m.start() > pos:
            tokens.append((raw[pos:m.start()], False, False))
        if m.group(1) is not None and clean_md:
            inner = m.group(1)[2:-2]
            if inner:
                tokens.append((inner, True, False))
        elif m.group(2) is not None and highlight_ph:
            tokens.append((m.group(2), False, True))
        else:
            tokens.append((m.group(0), False, False))
        pos = m.end()
    if pos < len(raw):
        tokens.append((raw[pos:], False, False))

    if len(tokens) <= 1 and (not tokens or (not tokens[0][1] and not tokens[0][2])):
        return [r_el]

    base_rPr = r_el.find(f"{W_NS}rPr")
    insert_idx = list(p_el).index(r_el)
    p_el.remove(r_el)

    new_runs = []
    for seg_txt, mk_bold, mk_hl in tokens:
        if not seg_txt:
            continue
        nr = ET.Element(f"{W_NS}r")
        nrPr = copy.deepcopy(base_rPr) if base_rPr is not None else ET.Element(f"{W_NS}rPr")
        if mk_bold and nrPr.find(f"{W_NS}b") is None:
            ET.SubElement(nrPr, f"{W_NS}b")
        if mk_hl and nrPr.find(f"{W_NS}highlight") is None:
            hl = ET.SubElement(nrPr, f"{W_NS}highlight")
            hl.set(f"{W_NS}val", "yellow")
        nr.append(nrPr)
        nt = ET.SubElement(nr, f"{W_NS}t")
        nt.text = seg_txt
        if seg_txt.startswith(" ") or seg_txt.endswith(" "):
            nt.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        p_el.insert(insert_idx, nr)
        insert_idx += 1
        new_runs.append(nr)

    return new_runs if new_runs else []


def _build_word_table_from_md(rows_cells: list[list[str]]) -> ET._Element:
    """Chuyển danh sách hàng ô từ bảng Markdown |...| sang <w:tbl> Word chuẩn A4 (9072 dxa)."""
    n_cols = max(len(r) for r in rows_cells)
    col_w = max(800, 9072 // max(1, n_cols))

    tbl = ET.Element(f"{W_NS}tbl")
    tblPr = ET.SubElement(tbl, f"{W_NS}tblPr")
    tblW = ET.SubElement(tblPr, f"{W_NS}tblW")
    tblW.set(f"{W_NS}w", "9072")
    tblW.set(f"{W_NS}type", "dxa")
    borders = ET.SubElement(tblPr, f"{W_NS}tblBorders")
    for bname in ("top", "left", "bottom", "right", "insideH", "insideV"):
        bel = ET.SubElement(borders, f"{W_NS}{bname}")
        bel.set(f"{W_NS}val", "single")
        bel.set(f"{W_NS}sz", "4")
        bel.set(f"{W_NS}space", "0")
        bel.set(f"{W_NS}color", "999999")

    tblGrid = ET.SubElement(tbl, f"{W_NS}tblGrid")
    for _ in range(n_cols):
        gc = ET.SubElement(tblGrid, f"{W_NS}gridCol")
        gc.set(f"{W_NS}w", str(col_w))

    for r_i, row in enumerate(rows_cells):
        tr = ET.SubElement(tbl, f"{W_NS}tr")
        for c_i in range(n_cols):
            val = row[c_i] if c_i < len(row) else ""
            val = RE_MD_BOLD_PAIR.sub(r"\1", val).strip()
            tc = ET.SubElement(tr, f"{W_NS}tc")
            tcPr = ET.SubElement(tc, f"{W_NS}tcPr")
            tcW = ET.SubElement(tcPr, f"{W_NS}tcW")
            tcW.set(f"{W_NS}w", str(col_w))
            tcW.set(f"{W_NS}type", "dxa")
            if r_i == 0:
                shd = ET.SubElement(tcPr, f"{W_NS}shd")
                shd.set(f"{W_NS}val", "clear")
                shd.set(f"{W_NS}color", "auto")
                shd.set(f"{W_NS}fill", "EEF3F8")
            p = ET.SubElement(tc, f"{W_NS}p")
            r = ET.SubElement(p, f"{W_NS}r")
            rPr = ET.SubElement(r, f"{W_NS}rPr")
            rf = ET.SubElement(rPr, f"{W_NS}rFonts")
            for attr in ("ascii", "hAnsi", "cs"):
                rf.set(f"{W_NS}{attr}", "Times New Roman")
            if r_i == 0:
                ET.SubElement(rPr, f"{W_NS}b")
            sz = ET.SubElement(rPr, f"{W_NS}sz")
            sz.set(f"{W_NS}val", "26")  # 13pt chuẩn bảng biểu
            szCs = ET.SubElement(rPr, f"{W_NS}szCs")
            szCs.set(f"{W_NS}val", "26")
            t = ET.SubElement(r, f"{W_NS}t")
            t.text = val
    return tbl


def _convert_markdown_tables_in_body(doc_root: ET._Element) -> int:
    """Tìm các cụm đoạn văn dạng |...|...| liên tiếp và dựng thành <w:tbl> thực sự."""
    body = doc_root.find(f"{W_NS}body")
    if body is None:
        return 0
    children = list(body)
    groups: list[list[ET._Element]] = []
    cur: list[ET._Element] = []

    for el in children:
        if el.tag == f"{W_NS}p":
            txt = "".join(t.text for t in el.xpath(".//w:t", namespaces=NS) if t.text).strip()
            has_media = bool(el.xpath(".//o:OLEObject | .//w:drawing | .//m:oMath", namespaces=NS))
            if not has_media and RE_MD_PIPE_LINE.match(txt):
                cur.append(el)
                continue
        if len(cur) >= 2:
            groups.append(cur)
        cur = []
    if len(cur) >= 2:
        groups.append(cur)

    converted = 0
    for grp in groups:
        rows_cells: list[list[str]] = []
        for p_el in grp:
            txt = "".join(t.text for t in p_el.xpath(".//w:t", namespaces=NS) if t.text).strip()
            if RE_MD_PIPE_SEP.match(txt):
                continue
            parts = [c.strip() for c in txt.strip("|").split("|")]
            if parts:
                rows_cells.append(parts)
        if len(rows_cells) >= 2:
            new_tbl = _build_word_table_from_md(rows_cells)
            idx_pos = list(body).index(grp[0])
            for p_old in grp:
                body.remove(p_old)
            body.insert(idx_pos, new_tbl)
            converted += 1
    return converted


def _strip_utm(url_or_text: str) -> str:
    cleaned = RE_UTM_PARAM.sub(lambda m: m.group(1) if url_or_text.endswith("&") else "", url_or_text)
    cleaned = re.sub(r"[?&]$", "", cleaned)
    cleaned = cleaned.replace("?&", "?")
    return cleaned


def _count_ole_objects(docx_path: str) -> int:
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
            return len(root.xpath("//o:OLEObject", namespaces=NS))
    except Exception:
        return 0


def _ensure_page_number_footer_xml(zf_in: zipfile.ZipFile, files_dict: dict[str, bytes]) -> str:
    """Chèn trường PAGE vào footer hiện có hoặc tạo mới footer chuẩn không ảnh hưởng OLE."""
    doc_root = ET.fromstring(files_dict["word/document.xml"])
    rels_path = "word/_rels/document.xml.rels"
    rels_root = ET.fromstring(files_dict[rels_path])

    # Kiểm tra xem đã có footerReference chưa
    existing_f_refs = doc_root.xpath("//w:sectPr/w:footerReference[@w:type='default']", namespaces=NS)
    footer_part_name = None
    if existing_f_refs:
        rid = existing_f_refs[0].get(f"{{{NS['r']}}}id", "")
        for rel in rels_root:
            if rel.get("Id") == rid:
                target = rel.get("Target", "").lstrip("/")
                footer_part_name = target if target.startswith("word/") else f"word/{target}"
                break

    page_p_xml = (
        f'<w:p xmlns:w="{NS["w"]}">'
        f'<w:pPr><w:jc w:val="center"/></w:pPr>'
        f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr>'
        f'<w:fldChar w:fldCharType="begin"/></w:r>'
        f'<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>'
        f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="24"/></w:rPr><w:t>1</w:t></w:r>'
        f'<w:r><w:fldChar w:fldCharType="end"/></w:r>'
        f'</w:p>'
    )

    if footer_part_name and footer_part_name in files_dict:
        f_root = ET.fromstring(files_dict[footer_part_name])
        instrs = " ".join(t.text for t in f_root.xpath(".//w:instrText", namespaces=NS) if t.text)
        if "PAGE" not in instrs.upper():
            f_root.append(ET.fromstring(page_p_xml))
            files_dict[footer_part_name] = ET.tostring(f_root, xml_declaration=True, encoding="UTF-8")
        return "Đã chèn số trang vào chân trang hiện có."

    # Tạo mới word/footer_skkn.xml
    new_ftr_name = "word/footer_skkn.xml"
    new_rid = f"rIdSkknFtr{len(rels_root) + 5}"
    ftr_xml = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="{NS["w"]}">{page_p_xml}</w:ftr>'
    files_dict[new_ftr_name] = ftr_xml.encode("utf-8")

    # Thêm Relationship
    rel_el = ET.SubElement(rels_root, f"{{{rels_root.nsmap[None]}}}Relationship")
    rel_el.set("Id", new_rid)
    rel_el.set("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer")
    rel_el.set("Target", "footer_skkn.xml")
    files_dict[rels_path] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8")

    # Thêm Content_Types Override
    ct_root = ET.fromstring(files_dict["[Content_Types].xml"])
    ov = ET.SubElement(ct_root, f"{{{ct_root.nsmap[None]}}}Override")
    ov.set("PartName", "/word/footer_skkn.xml")
    ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml")
    files_dict["[Content_Types].xml"] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8")

    # Gắn vào sectPr + bật titlePg (bỏ số trang bìa)
    for sect in doc_root.xpath("//w:sectPr", namespaces=NS):
        fref = ET.Element(f"{W_NS}footerReference")
        fref.set(f"{W_NS}type", "default")
        fref.set(f"{{{NS['r']}}}id", new_rid)
        sect.insert(0, fref)
        if sect.find(f"{W_NS}titlePg") is None:
            sect.append(ET.Element(f"{W_NS}titlePg"))

    files_dict["word/document.xml"] = ET.tostring(doc_root, xml_declaration=True, encoding="UTF-8")
    return "Đã khởi tạo chân trang đánh số trang tự động (bỏ qua trang bìa)."


def _try_convert_to_mathtype_ole(in_docx: str, out_docx: str) -> tuple[bool, str]:
    """Gọi standardize_word_mathtype (Ưu tiên Local Engine 100% Offline) từ hệ sinh thái."""
    candidate_dirs = [
        os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", "tao-de-toan-tuong-tu", "scripts")),
        os.path.join(os.environ.get("USERPROFILE", ""), ".gemini", "config", "skills", "tao-de-toan-tuong-tu", "scripts"),
    ]
    for cdir in candidate_dirs:
        std_script = os.path.join(cdir, "standardize_word_mathtype.py")
        if os.path.isfile(std_script):
            if cdir not in sys.path:
                sys.path.insert(0, cdir)
            local_eng = os.path.join(cdir, "local_engine")
            if os.path.isdir(local_eng) and local_eng not in sys.path:
                sys.path.insert(0, local_eng)
            try:
                import standardize_word_mathtype as swm
                res = swm.standardize_doc_to_mathtype(in_docx, out_docx, timeout=25)
                if res and res.get("success") and os.path.isfile(out_docx):
                    return True, f"Đã chuyển đổi chuẩn MathType OLE (Equation.DSMT4): hiện có {res.get('ole_count', 0)} công thức OLE."
            except Exception as exc:
                return False, f"Không thể gọi bộ chuyển đổi MathType OLE tự động ({exc})."
    return False, "Không tìm thấy module standardize_word_mathtype trong hệ thống."


def run_skkn_auto_fix(
    input_docx: str,
    output_docx: str,
    approved_keys: set[str],
    author_name_hint: str = "",
    school_name_hint: str = "",
) -> dict:
    """
    Thực thi các tác vụ Auto-Fix đã chọn trực tiếp ở tầng XML bảo toàn 100% MathType OLE.
    """
    ole_before = _count_ole_objects(input_docx)
    actions_log: list[str] = []

    with zipfile.ZipFile(input_docx, "r") as zf_in:
        files_dict: dict[str, bytes] = {name: zf_in.read(name) for name in zf_in.namelist()}

        doc_root = ET.fromstring(files_dict["word/document.xml"])

        # 1. Xóa Metadata Author/Company/Manager ẩn nếu bật ẩn danh chấm mù
        if "anonymize_blind" in approved_keys:
            if "docProps/core.xml" in files_dict:
                c_root = ET.fromstring(files_dict["docProps/core.xml"])
                for tag in ("dc:creator", "cp:lastModifiedBy", "cp:lastPrinted"):
                    el = c_root.find(tag, namespaces=NS)
                    if el is not None:
                        el.text = ""
                files_dict["docProps/core.xml"] = ET.tostring(c_root, xml_declaration=True, encoding="UTF-8")
            if "docProps/app.xml" in files_dict:
                a_root = ET.fromstring(files_dict["docProps/app.xml"])
                for tag in ("ep:Company", "ep:Manager"):
                    comp = a_root.find(tag, namespaces=NS)
                    if comp is not None:
                        comp.text = ""
                files_dict["docProps/app.xml"] = ET.tostring(a_root, xml_declaration=True, encoding="UTF-8")
            if "word/comments.xml" in files_dict:
                try:
                    cm_root = ET.fromstring(files_dict["word/comments.xml"])
                    for cm in cm_root.xpath("//w:comment", namespaces=NS):
                        cm.set(f"{W_NS}author", "Tác giả ẩn danh")
                        cm.set(f"{W_NS}initials", "TG")
                    files_dict["word/comments.xml"] = ET.tostring(cm_root, xml_declaration=True, encoding="UTF-8")
                except Exception:
                    pass
            actions_log.append("Đã xóa sạch thuộc tính Author / Company / Manager ẩn trong Metadata tài liệu.")

        # 1b. Chuyển bảng Markdown |...| thành bảng Word thật trước khi quét định dạng từng đoạn
        if "clean_ai_markdown" in approved_keys:
            n_md_tbl = _convert_markdown_tables_in_body(doc_root)
            if n_md_tbl:
                actions_log.append(f"Đã chuyển đổi {n_md_tbl} bảng Markdown |...| sang bảng Word chuẩn khung A4.")

        # 2. Dọn utm_source=chatgpt.com trong Hyperlinks rels
        if "clean_ai_citations" in approved_keys and "word/_rels/document.xml.rels" in files_dict:
            r_root = ET.fromstring(files_dict["word/_rels/document.xml.rels"])
            changed_rel = 0
            for rel in r_root:
                tgt = rel.get("Target", "")
                if "utm_" in tgt.lower():
                    rel.set("Target", _strip_utm(tgt))
                    changed_rel += 1
            if changed_rel:
                files_dict["word/_rels/document.xml.rels"] = ET.tostring(r_root, xml_declaration=True, encoding="UTF-8")
                actions_log.append(f"Đã gỡ tham số theo dõi AI (utm_source) khỏi {changed_rel} liên kết ẩn.")

        # 3. Chuẩn hóa Khổ giấy A4 & Căn lề chuẩn SKKN (Trái 3cm, Phải 2cm, Trên 2cm, Dưới 2cm)
        if "fix_page_margins" in approved_keys:
            # 1 cm = 567 dxa -> A4: w=11906, h=16838; Left=1701, Right=1134, Top=1134, Bottom=1134
            for sect in doc_root.xpath("//w:sectPr", namespaces=NS):
                pgSz = sect.find(f"{W_NS}pgSz")
                if pgSz is None:
                    pgSz = ET.SubElement(sect, f"{W_NS}pgSz")
                pgSz.set(f"{W_NS}w", "11906")
                pgSz.set(f"{W_NS}h", "16838")

                pgMar = sect.find(f"{W_NS}pgMar")
                if pgMar is None:
                    pgMar = ET.SubElement(sect, f"{W_NS}pgMar")
                pgMar.set(f"{W_NS}left", "1701")
                pgMar.set(f"{W_NS}right", "1134")
                pgMar.set(f"{W_NS}top", "1134")
                pgMar.set(f"{W_NS}bottom", "1134")
            actions_log.append("Đã chuẩn hóa khổ giấy A4 và định lề chuẩn (Trái 3.0cm, Phải 2.0cm, Trên/Dưới 2.0cm).")

        # 4. Co chiều rộng bảng tràn lề A4 (~16.0cm = 9072 dxa)
        if "autofit_tables" in approved_keys:
            max_tbl_dxa = 9072
            fixed_tbls = 0
            for tbl in doc_root.xpath("//w:tbl", namespaces=NS):
                gcols = tbl.xpath("./w:tblGrid/w:gridCol", namespaces=NS)
                tot_w = sum(int(gc.get(f"{W_NS}w", "0")) for gc in gcols if gc.get(f"{W_NS}w", "0").isdigit())
                if tot_w > max_tbl_dxa and tot_w > 0:
                    scale = max_tbl_dxa / float(tot_w)
                    for gc in gcols:
                        w_old = int(gc.get(f"{W_NS}w", "0"))
                        gc.set(f"{W_NS}w", str(max(280, int(w_old * scale))))
                    for tcW in tbl.xpath(".//w:tcPr/w:tcW[@w:type='dxa']", namespaces=NS):
                        if tcW.get(f"{W_NS}w", "0").isdigit():
                            tcW.set(f"{W_NS}w", str(max(280, int(int(tcW.get(f"{W_NS}w")) * scale))))
                    fixed_tbls += 1
            if fixed_tbls:
                actions_log.append(f"Đã co khít {fixed_tbls} bảng bị tràn vào đúng khung in chuẩn A4.")

        # 5. Quét và xử lý từng đoạn <w:p> và từng <w:r> (TUYỆT ĐỐI BỎ QUA <w:r> CHỨA <w:object> OLE!)
        paras_to_remove = []
        for p_el in doc_root.xpath("//w:body//w:p", namespaces=NS):
            p_texts = [t.text for t in p_el.xpath(".//w:t", namespaces=NS) if t.text]
            full_p_str = "".join(p_texts).strip()

            # Xóa dòng kẻ ngang Markdown '---' hoặc '***' đứng riêng lẻ (nếu không chứa OLE/ảnh)
            if "clean_ai_markdown" in approved_keys and full_p_str in ("---", "***", "___"):
                if not p_el.xpath(".//o:OLEObject | .//w:drawing", namespaces=NS):
                    paras_to_remove.append(p_el)
                    continue

            pPr = p_el.find(f"{W_NS}pPr")
            if pPr is None:
                pPr = ET.Element(f"{W_NS}pPr")
                p_el.insert(0, pPr)

            # Tẩy nền xám khung chat AI ở mức đoạn <w:pPr><w:shd>
            if "clean_ai_xml_paste" in approved_keys:
                for shd in pPr.findall(f"{W_NS}shd"):
                    fill_v = (shd.get(f"{W_NS}fill", "") or "").upper()
                    if fill_v in AI_WEB_BG_SHADINGS:
                        pPr.remove(shd)

            # Chuẩn hóa căn đều Justify & giãn dòng 1.3 (312 twentieths of a line) cho đoạn văn thường ngoài bảng
            is_in_table = p_el.getparent() is not None and p_el.getparent().tag.endswith("tc")
            if "standardize_typography" in approved_keys and not is_in_table and len(full_p_str) > 65:
                jc = pPr.find(f"{W_NS}jc")
                if jc is None:
                    jc = ET.SubElement(pPr, f"{W_NS}jc")
                    jc.set(f"{W_NS}val", "both")
                sp = pPr.find(f"{W_NS}spacing")
                if sp is None:
                    sp = ET.SubElement(pPr, f"{W_NS}spacing")
                sp.set(f"{W_NS}line", "312")
                sp.set(f"{W_NS}lineRule", "auto")
                sp.set(f"{W_NS}after", "120")

            is_md_heading = False
            if "clean_ai_markdown" in approved_keys and re.match(r"^\s*#{1,6}\s+", full_p_str):
                is_md_heading = True

            # Xử lý từng Run <w:r> (dùng danh sách snapshot vì bước tách bold **...** / highlight có thể thêm run con)
            do_md_clean = ("clean_ai_markdown" in approved_keys)
            do_hl_ph = ("highlight_placeholders" in approved_keys) or bool(approved_keys)
            snapshot_runs = list(p_el.findall(f"{W_NS}r"))
            for orig_r in snapshot_runs:
                # BẢO VỆ TUYỆT ĐỐI: Nếu run chứa <w:object> (MathType OLE), <w:drawing> hoặc OMML, KHÔNG CHẠM VÀO!
                if (
                    orig_r.find(f"{W_NS}object") is not None
                    or orig_r.xpath(".//o:OLEObject", namespaces=NS)
                    or orig_r.find(f"{W_NS}drawing") is not None
                    or orig_r.xpath(".//m:oMath", namespaces=NS)
                ):
                    continue

                split_runs = _split_run_for_md_and_placeholders(p_el, orig_r, do_md_clean, do_hl_ph)
                for r_el in split_runs:
                    rPr = r_el.find(f"{W_NS}rPr")
                    if rPr is None:
                        rPr = ET.Element(f"{W_NS}rPr")
                        r_el.insert(0, rPr)

                    # Tẩy màu chữ xám web AI & nền xám run & font UI web
                    if "clean_ai_xml_paste" in approved_keys:
                        for shd in rPr.findall(f"{W_NS}shd"):
                            if (shd.get(f"{W_NS}fill", "") or "").upper() in AI_WEB_BG_SHADINGS:
                                rPr.remove(shd)
                        col = rPr.find(f"{W_NS}color")
                        if col is not None and (col.get(f"{W_NS}val", "") or "").upper() in AI_WEB_TEXT_COLORS:
                            col.set(f"{W_NS}val", "000000")
                        rFonts = rPr.find(f"{W_NS}rFonts")
                        if rFonts is not None:
                            for attr in ("ascii", "hAnsi", "cs", "eastAsia"):
                                fv = rFonts.get(f"{W_NS}{attr}", "")
                                if fv and fv.lower() in AI_WEB_UI_FONTS:
                                    rFonts.set(f"{W_NS}{attr}", "Times New Roman")

                    if "standardize_typography" in approved_keys:
                        rFonts = rPr.find(f"{W_NS}rFonts")
                        if rFonts is None:
                            rFonts = ET.SubElement(rPr, f"{W_NS}rFonts")
                        cur_ascii = (rFonts.get(f"{W_NS}ascii", "") or "").lower()
                        if cur_ascii not in ("symbol", "mt extra", "wingdings"):
                            for attr in ("ascii", "hAnsi", "cs"):
                                rFonts.set(f"{W_NS}{attr}", "Times New Roman")
                        if not is_in_table and not is_md_heading:
                            for sz_tag in ("sz", "szCs"):
                                sz_el = rPr.find(f"{W_NS}{sz_tag}")
                                if sz_el is None:
                                    sz_el = ET.SubElement(rPr, f"{W_NS}{sz_tag}")
                                # Giữ nguyên chữ tiêu đề lớn ≥ 15pt (30 half-points), còn lại đưa về 14pt (28 half-points)
                                old_v = int(sz_el.get(f"{W_NS}val", "28")) if sz_el.get(f"{W_NS}val", "").isdigit() else 28
                                if old_v < 30:
                                    sz_el.set(f"{W_NS}val", "28")

                    if is_md_heading and rPr.find(f"{W_NS}b") is None:
                        ET.SubElement(rPr, f"{W_NS}b")

                    # Xử lý nội dung văn bản trong <w:t>
                    for t_el in r_el.findall(f"{W_NS}t"):
                        if not t_el.text:
                            continue
                        s = t_el.text

                        if "clean_ai_unicode_punct" in approved_keys:
                            s = RE_ZERO_WIDTH.sub("", s)
                            s = re.sub(r"([A-Za-zÀ-ỹ0-9])—([A-Za-zÀ-ỹ0-9])", r"\1 – \2", s)

                        if "clean_ai_emojis" in approved_keys:
                            s = RE_CHATBOT_EMOJI.sub("", s)

                        if "clean_ai_citations" in approved_keys:
                            s = RE_OPENAI_CITE.sub("", s)
                            if "utm_" in s.lower():
                                s = _strip_utm(s)

                        if do_md_clean:
                            s = re.sub(r"^\s*#{1,6}\s+", "", s)
                            if "**" in s:
                                s = s.replace("**", "")
                            s = s.replace("`", "")

                        if "anonymize_blind" in approved_keys:
                            s = _anonymize_text_snippet(s, author_name_hint, school_name_hint)

                        if "update_two_tier_gov" in approved_keys:
                            s = re.sub(
                                r"(?:PHÒNG\s+GIÁO\s+DỤC\s+VÀ\s+ĐÀO\s+TẠO|Phòng\s+Giáo\s+dục\s+và\s+Đào\s+tạo|Phòng\s+GD\s*&?\s*ĐT)(?:\s+(?:huyện|quận|thị\s+xã)\s+[A-ZÀ-Ỹ][A-Za-zÀ-ỹ\s]{2,25})?",
                                "UBND XÃ/PHƯỜNG (PHÒNG VĂN HÓA - XÃ HỘI)",
                                s,
                                flags=re.IGNORECASE,
                            )

                        if "update_expired_laws" in approved_keys:
                            for reg_law, _, _, short_repl in EXPIRED_LEGAL_MAP:
                                s = reg_law.sub(short_repl, s)

                        if "anonymize_student_pii" in approved_keys and is_in_table:
                            s = re.sub(r"\b0[35789]\d{8}\b", "09xxxxxxxx", s)
                            s = re.sub(r"\b(\d{1,2}/\d{1,2}/20\d{2})\b", "**/**/20xx", s)

                        if "clean_whitespace_punct" in approved_keys:
                            s = re.sub(r"[ \t]{2,}", " ", s)
                            s = re.sub(r"\s+([,.;:!?])", r"\1", s)

                        if "convert_mathtype_ole" in approved_keys:
                            # Bọc các ký hiệu hóa học / mũ thô thành $...$ để Local Engine chuyển thành MathType OLE
                            s = RE_RAW_CHEM.sub(r"$\1$", s)
                            s = RE_RAW_ALG.sub(r"$\1$", s)
                            s = s.replace("->", r" $\rightarrow$ ").replace("=>", r" $\Rightarrow$ ")

                        t_el.text = s
                        if s.startswith(" ") or s.endswith(" "):
                            t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")

        for p_rm in paras_to_remove:
            parent = p_rm.getparent()
            if parent is not None:
                parent.remove(p_rm)

        # Mã hóa họ tên học sinh trong các bảng có cột Họ tên học sinh theo Luật 91/2025/QH15
        if "anonymize_student_pii" in approved_keys:
            re_fn = re.compile(r"^([A-ZÀ-Ỹ][a-zà-ỹ]{1,8})((?:\s+[A-ZÀ-Ỹ][a-zà-ỹ]{1,10}){2,3})$")
            for tbl in doc_root.xpath("//w:tbl", namespaces=NS):
                trs = tbl.findall(f"./{{{NS['w']}}}tr")
                if len(trs) < 2:
                    continue
                hdr_txt = " ".join("".join(t.text or "" for t in tc.findall(f".//{{{NS['w']}}}t")) for tc in trs[0].findall(f"./{{{NS['w']}}}tc")).lower()
                if any(k in hdr_txt for k in ("họ và tên", "họ tên", "tên học sinh", "tên trẻ")) and "tác giả" not in hdr_txt:
                    for tr in trs[1:]:
                        for tc in tr.findall(f"./{{{NS['w']}}}tc"):
                            if tc.findall(f".//{{{NS['o']}}}OLEObject"):
                                continue
                            t_nodes = tc.findall(f".//{{{NS['w']}}}t")
                            full_c = "".join(t.text or "" for t in t_nodes).strip()
                            m_fn = re_fn.match(full_c)
                            if m_fn and len(t_nodes) >= 1:
                                initials = " ".join(w[0].upper() + "." for w in m_fn.group(2).split())
                                masked = f"{m_fn.group(1)} {initials}"
                                t_nodes[0].text = masked
                                for extra_t in t_nodes[1:]:
                                    extra_t.text = ""
            actions_log.append("Đã mã hóa họ tên, ngày sinh và SĐT học sinh trong bảng danh sách theo Luật 91/2025/QH15.")

        files_dict["word/document.xml"] = ET.tostring(doc_root, xml_declaration=True, encoding="UTF-8")

        # Ẩn danh trong Header/Footer nếu bật chế độ Chấm mù (dùng chung helper với thân bài)
        if "anonymize_blind" in approved_keys:
            for hf_name in list(files_dict.keys()):
                if re.match(r"word/(header|footer)\d*\.xml$", hf_name):
                    try:
                        hf_root = ET.fromstring(files_dict[hf_name])
                        for t_el in hf_root.findall(f".//{{{NS['w']}}}t"):
                            if not t_el.text:
                                continue
                            t_el.text = _anonymize_text_snippet(t_el.text, author_name_hint, school_name_hint)
                        files_dict[hf_name] = ET.tostring(hf_root, xml_declaration=True, encoding="UTF-8")
                    except Exception:
                        pass

        if "update_two_tier_gov" in approved_keys:
            actions_log.append("Đã cập nhật tên cơ quan hành chính giáo dục theo mô hình Chính quyền 2 cấp.")
        if "update_expired_laws" in approved_keys:
            actions_log.append("Đã tự động cập nhật số hiệu Luật/Nghị định/Thông tư hết hiệu lực sang văn bản 2026 hiện hành.")
        if any(k in approved_keys for k in ("clean_ai_xml_paste", "clean_ai_markdown", "clean_ai_emojis", "clean_ai_unicode_punct")):
            actions_log.append("Đã tẩy sạch dấu vết XML Web AI, tách run **in đậm** chuẩn xác, dọn Emoji và tô vàng nhắc nhở các [Placeholder] chưa điền.")
        if "standardize_typography" in approved_keys:
            actions_log.append("Đã đồng bộ phông chữ Times New Roman 14pt, căn đều hai bên và giãn dòng chuẩn.")

        # 6. Chèn đánh số trang nếu được chọn
        if "add_page_numbers" in approved_keys:
            msg_pg = _ensure_page_number_footer_xml(zf_in, files_dict)
            actions_log.append(msg_pg)

    # Ghi ra file tạm / đầu ra
    os.makedirs(os.path.dirname(os.path.abspath(output_docx)), exist_ok=True)
    tmp_out = output_docx + ".tmp_xml.docx"
    with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zf_out:
        for name, content in files_dict.items():
            zf_out.writestr(name, content)

    # 7. Nếu chọn chuyển đổi LaTeX / OMML -> MathType OLE (Equation.DSMT4), gọi Local Engine
    if "convert_mathtype_ole" in approved_keys:
        ok_ole, msg_ole = _try_convert_to_mathtype_ole(tmp_out, output_docx)
        actions_log.append(msg_ole)
        if not ok_ole:
            shutil.copy2(tmp_out, output_docx)
        try:
            os.remove(tmp_out)
        except Exception:
            pass
    else:
        shutil.move(tmp_out, output_docx)

    ole_after = _count_ole_objects(output_docx)
    return {
        "output_docx": output_docx,
        "ole_before": ole_before,
        "ole_after": ole_after,
        "preserved_ole": (ole_after >= ole_before),
        "actions_log": actions_log,
    }
