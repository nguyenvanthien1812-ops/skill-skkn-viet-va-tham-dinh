# -*- coding: utf-8 -*-
"""
word_annotator.py
─────────────────
Chèn trực tiếp các Bong bóng Nhận xét (Word Comments <w:comment>) vào đúng đoạn văn bản
và ô đầu bảng bị lỗi trên bản sao `*_CHU_THICH_COMMENT.docx`.
Thao tác thuần tầng XML, TUYỆT ĐỐI KHÔNG đụng vào các run <w:object><o:OLEObject ProgID="Equation.DSMT4"/></w:object>
để bảo toàn 100% công thức MathType OLE của giáo viên.
"""
from __future__ import annotations

import os
import re
import sys
import zipfile
from datetime import datetime, timezone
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

from .skkn_extractor import SKKNData
from .skkn_validator import SKKNValidationReport

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "o": "urn:schemas-microsoft-com:office:office",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
W_NS = f"{{{NS['w']}}}"


def _count_ole(docx_path: str) -> int:
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
            return len(root.xpath("//o:OLEObject", namespaces=NS))
    except Exception:
        return 0


def _append_comment_xml(comments_root: ET._Element, cid: int, message: str, author: str = "Hội đồng Thẩm định SKKN"):
    cm = ET.SubElement(comments_root, f"{W_NS}comment")
    cm.set(f"{W_NS}id", str(cid))
    cm.set(f"{W_NS}author", author)
    cm.set(f"{W_NS}date", datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"))
    cm.set(f"{W_NS}initials", "SKKN")

    for line in (message or "").splitlines():
        p = ET.SubElement(cm, f"{W_NS}p")
        r = ET.SubElement(p, f"{W_NS}r")
        rPr = ET.SubElement(r, f"{W_NS}rPr")
        rf = ET.SubElement(rPr, f"{W_NS}rFonts")
        for attr in ("ascii", "hAnsi", "cs"):
            rf.set(f"{W_NS}{attr}", "Times New Roman")
        sz = ET.SubElement(rPr, f"{W_NS}sz")
        sz.set(f"{W_NS}val", "20")  # 10pt cho khung comment
        t = ET.SubElement(r, f"{W_NS}t")
        t.text = line
        if line.startswith(" ") or line.endswith(" "):
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")


def _wrap_paragraph_with_comment(p_el: ET._Element, cid: int):
    """Bọc toàn đoạn <w:p> bằng commentRangeStart / commentRangeEnd + commentReference mà không đụng tới bất kỳ run OLE nào."""
    crs = ET.Element(f"{W_NS}commentRangeStart")
    crs.set(f"{W_NS}id", str(cid))

    pPr = p_el.find(f"{W_NS}pPr")
    if pPr is not None:
        insert_pos = list(p_el).index(pPr) + 1
        p_el.insert(insert_pos, crs)
    else:
        p_el.insert(0, crs)

    cre = ET.Element(f"{W_NS}commentRangeEnd")
    cre.set(f"{W_NS}id", str(cid))
    p_el.append(cre)

    ref_run = ET.Element(f"{W_NS}r")
    cref = ET.SubElement(ref_run, f"{W_NS}commentReference")
    cref.set(f"{W_NS}id", str(cid))
    p_el.append(ref_run)


def _collect_targeted_comments(rpt: SKKNValidationReport) -> tuple[dict[int, list[str]], dict[int, list[str]], list[str]]:
    """Gom các phát hiện cụ thể theo paragraph_idx (0-based), table_idx (0-based) và ghi chú tổng hợp."""
    para_notes: dict[int, list[str]] = {}
    table_notes: dict[int, list[str]] = {}
    global_notes: list[str] = []

    def _add_p(idx0: int, msg: str):
        if idx0 >= 0:
            lst = para_notes.setdefault(idx0, [])
            if msg not in lst and len(lst) < 5:
                lst.append(msg)

    def _add_t(tbl_idx0: int, msg: str):
        if tbl_idx0 >= 0:
            lst = table_notes.setdefault(tbl_idx0, [])
            if msg not in lst and len(lst) < 5:
                lst.append(msg)

    # 1. Dấu hiệu AI (G01 - G10)
    g07_shown = 0
    g09_shown = 0
    for hit in rpt.ai_report.hits:
        p0 = hit.paragraph_idx - 1
        if hit.code == "G07":
            g07_shown += 1
            if g07_shown > 3:
                continue
        elif hit.code == "G09":
            g09_shown += 1
            if g09_shown > 4:
                continue
        if hit.code == "G08":
            global_notes.append(f"[{hit.code}] {hit.detail}")
            continue
        _add_p(p0, f"[{hit.code} – {hit.category}] {hit.detail}")

    if rpt.ai_report.counts_by_code.get("G07", 0) > 3:
        global_notes.append(
            f"[G07] Có tổng cộng {rpt.ai_report.counts_by_code['G07']} đoạn dính định dạng XML Web AI (#0D0D0D/#F7F7F8/Segoe UI). Nên chạy Auto-Fix."
        )

    # 2. Lỗi kiểm toán bảng số liệu & văn bản pháp lý
    dr = rpt.data_report
    for iss in dr.table_issues:
        _add_t(iss.table_index - 1, f"[{iss.issue_code}] {iss.description}")

    for p_num, old_d, new_d in dr.expired_legal_docs[:6]:
        _add_p(p_num - 1, f"[E03 – Hết hiệu lực] Dẫn '{old_d}' đã hết hiệu lực. Cập nhật sang: {new_d}.")

    for p_num, term in dr.outdated_eval_terms[:5]:
        if p_num > 0:
            _add_p(p_num - 1, f"[E01] Dùng nhãn xếp loại cũ '{term}'. Đổi sang Tốt – Khá – Đạt – Chưa đạt (TT 22/2021) hoặc TT 27/2020.")
        elif p_num < 0:
            _add_t(abs(p_num) - 1, f"[E01] {term}")

    for p_num, term in dr.outdated_gdpt2006_terms[:4]:
        _add_p(p_num - 1, f"[E02] Thuật ngữ cũ '{term}' (CT 2006). Đổi sang 'Yêu cầu cần đạt' / 'Kế hoạch bài dạy' (GDPT 2018).")

    for loc, term in dr.defunct_agency_mentions[:5]:
        m_p = re.match(r"Đoạn\s+(\d+)", loc)
        m_t = re.match(r"Bảng\s+(\d+)", loc)
        msg = f"[E07 – Chính quyền 2 cấp] Nhắc cơ quan đã giải thể '{term}'. Đổi sang UBND xã/phường hoặc Sở GD&ĐT."
        if m_p:
            _add_p(int(m_p.group(1)) - 1, msg)
        elif m_t:
            _add_t(int(m_t.group(1)) - 1, msg)

    for warn_msg in (dr.chemical_or_notation_warnings + dr.activity_overtime_warnings + dr.citation_hallucinations)[:6]:
        m_p = re.match(r"Đoạn\s+(\d+)", warn_msg)
        if m_p:
            _add_p(int(m_p.group(1)) - 1, warn_msg)
        else:
            global_notes.append(warn_msg)

    for v_msg in (dr.visual_blind_leaks + dr.visual_pii_leaks)[:4]:
        global_notes.append(v_msg)

    # 3. Tóm tắt kết quả chung + Điểm liệt + Gợi ý nâng Loại A gắn ở đoạn đầu tiên
    header_summary = [f"TỔNG HỢP THẨM ĐỊNH ({rpt.profile_name}): {rpt.total_score}/100 điểm — {rpt.grade_label}"]
    if rpt.veto_reasons:
        header_summary.append("⛔ ĐIỂM LIỆT / PHỦ QUYẾT:")
        header_summary.extend(f" - {v}" for v in rpt.veto_reasons[:3])
    top_fails = [f for f in rpt.findings if f.status in ("FAIL", "WARN")][:4]
    if top_fails:
        header_summary.append("📌 ƯU TIÊN SỬA ĐỂ LÊN LOẠI A:")
        header_summary.extend(f" - [{f.code}] {f.suggestion or f.result}" for f in top_fails)
    header_summary.extend(f" - {g}" for g in global_notes[:4])

    return para_notes, table_notes, header_summary


def generate_annotated_docx(
    input_docx: str,
    output_docx: str,
    rpt: SKKNValidationReport,
    data: SKKNData,
) -> dict:
    """Xuất bản sao .docx kèm Comment nhận xét trực tiếp tại vị trí lỗi, bảo toàn 100% MathType OLE."""
    ole_before = _count_ole(input_docx)
    para_notes, table_notes, header_summary = _collect_targeted_comments(rpt)

    with zipfile.ZipFile(input_docx, "r") as zf_in:
        files_dict: dict[str, bytes] = {name: zf_in.read(name) for name in zf_in.namelist()}

    doc_root = ET.fromstring(files_dict["word/document.xml"])
    body_el = doc_root.find(f"{W_NS}body")
    if body_el is None:
        return {"output_docx": "", "comments_added": 0, "ole_before": ole_before, "ole_after": ole_before}

    body_paras = body_el.findall(f"./{W_NS}p")
    body_tables = body_el.findall(f"./{W_NS}tbl")

    if "word/comments.xml" in files_dict:
        comments_root = ET.fromstring(files_dict["word/comments.xml"])
        existing_ids = [
            int(c.get(f"{W_NS}id", "0"))
            for c in comments_root.findall(f"{W_NS}comment")
            if (c.get(f"{W_NS}id", "0") or "").isdigit()
        ]
        next_cid = (max(existing_ids) + 1) if existing_ids else 1
    else:
        comments_root = ET.Element(f"{W_NS}comments", nsmap={"w": NS["w"]})
        next_cid = 1

    added = 0
    if header_summary and body_paras:
        _append_comment_xml(comments_root, next_cid, "\n".join(header_summary))
        _wrap_paragraph_with_comment(body_paras[0], next_cid)
        next_cid += 1
        added += 1

    for p_idx0, notes in sorted(para_notes.items()):
        if 0 <= p_idx0 < len(body_paras):
            _append_comment_xml(comments_root, next_cid, "\n".join(notes))
            _wrap_paragraph_with_comment(body_paras[p_idx0], next_cid)
            next_cid += 1
            added += 1

    for t_idx0, notes in sorted(table_notes.items()):
        target_p = None
        if 0 <= t_idx0 < len(body_tables):
            t_paras = body_tables[t_idx0].findall(f".//{W_NS}p")
            if t_paras:
                target_p = t_paras[0]
        if target_p is None and t_idx0 < len(data.tables):
            prec = data.tables[t_idx0].preceding_para_index
            if 0 <= prec < len(body_paras):
                target_p = body_paras[prec]
        if target_p is not None:
            _append_comment_xml(comments_root, next_cid, "\n".join(notes))
            _wrap_paragraph_with_comment(target_p, next_cid)
            next_cid += 1
            added += 1

    files_dict["word/comments.xml"] = ET.tostring(comments_root, xml_declaration=True, encoding="UTF-8")
    files_dict["word/document.xml"] = ET.tostring(doc_root, xml_declaration=True, encoding="UTF-8")

    # Đảm bảo Relationship cho word/comments.xml
    rels_path = "word/_rels/document.xml.rels"
    if rels_path in files_dict:
        rels_root = ET.fromstring(files_dict[rels_path])
        c_rel_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
        has_rel = any(rel.get("Type") == c_rel_type for rel in rels_root)
        if not has_rel:
            used_ids = {rel.get("Id", "") for rel in rels_root}
            rid_num = len(rels_root) + 10
            while f"rId{rid_num}" in used_ids:
                rid_num += 1
            rel_el = ET.SubElement(rels_root, f"{{{rels_root.nsmap[None]}}}Relationship")
            rel_el.set("Id", f"rId{rid_num}")
            rel_el.set("Type", c_rel_type)
            rel_el.set("Target", "comments.xml")
            files_dict[rels_path] = ET.tostring(rels_root, xml_declaration=True, encoding="UTF-8")

    # Đảm bảo Content_Types cho /word/comments.xml
    ct_path = "[Content_Types].xml"
    if ct_path in files_dict:
        ct_root = ET.fromstring(files_dict[ct_path])
        has_ct = any(ov.get("PartName") == "/word/comments.xml" for ov in ct_root)
        if not has_ct:
            ov = ET.SubElement(ct_root, f"{{{ct_root.nsmap[None]}}}Override")
            ov.set("PartName", "/word/comments.xml")
            ov.set("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml")
            files_dict[ct_path] = ET.tostring(ct_root, xml_declaration=True, encoding="UTF-8")

    os.makedirs(os.path.dirname(os.path.abspath(output_docx)), exist_ok=True)
    with zipfile.ZipFile(output_docx, "w", zipfile.ZIP_DEFLATED) as zf_out:
        for name, content in files_dict.items():
            zf_out.writestr(name, content)

    ole_after = _count_ole(output_docx)
    return {
        "output_docx": output_docx,
        "comments_added": added,
        "ole_before": ole_before,
        "ole_after": ole_after,
        "preserved_ole": (ole_after >= ole_before),
    }
