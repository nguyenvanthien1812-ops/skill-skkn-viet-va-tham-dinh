# -*- coding: utf-8 -*-
"""
online_ref_verifier.py
──────────────────────
Kiểm tra trực tuyến tính có thật của DOI và Tài liệu tham khảo học thuật/bài báo quốc tế
trong mục Tài liệu tham khảo qua Crossref API & OpenAlex API (dùng khi bật --verify-refs-online).
Tự động bỏ qua các văn bản pháp quy & SGK Việt Nam (đã kiểm tra ở EXPIRED_LEGAL_MAP).
"""
from __future__ import annotations

import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from dataclasses import dataclass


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

RE_DOI = re.compile(r"\b(10\.\d{4,9}/[-._;()/:A-Za-z0-9]+)\b")
SKIP_DOMESTIC_KEYWORDS = (
    "thông tư", "nghị định", "luật ", "quyết định", "công văn", "chỉ thị",
    "bộ giáo dục và đào tạo", "chương trình giáo dục phổ thông", "sách giáo khoa",
    "nhà xuất bản giáo dục", "nxb giáo dục", "kết nối tri thức", "cánh diều", "chân trời sáng tạo",
)
ACADEMIC_SIGNAL_KEYWORDS = (
    "journal", "proceedings", "conference", "review", "international", "springer",
    "elsevier", "ieee", "acm", "wiley", "taylor", "sage", "routledge", "et al.",
    "tạp chí khoa học", "doi:", "vol.", "pp.", "issn",
)


@dataclass
class RefOnlineCheckResult:
    entry: str
    status: str    # VERIFIED / SUSPECT_FAKE / UNCHECKED
    detail: str


def _http_get_json(url: str, timeout: float = 4.0) -> tuple[int, dict]:
    req = urllib.request.Request(
        url,
        headers={"User-Agent": "SKKNAuditor/4.0 (mailto:research-verify@example.edu.vn)"},
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            code = resp.getcode() or 200
            raw = resp.read().decode("utf-8", errors="ignore")
            return code, json.loads(raw) if raw else {}
    except urllib.error.HTTPError as he:
        return he.code, {}
    except Exception:
        return 0, {}


def _meaningful_tokens(txt: str) -> set[str]:
    stop = {"the", "and", "for", "with", "from", "into", "using", "based", "study", "journal", "education", "learning", "teaching"}
    toks = {t for t in re.findall(r"[a-zà-ỹ]{4,}", txt.lower()) if t not in stop}
    return toks


def _is_academic_candidate(entry: str) -> bool:
    low = entry.lower()
    if RE_DOI.search(entry):
        return True
    if any(sk in low for sk in SKIP_DOMESTIC_KEYWORDS):
        return False
    if any(ac in low for ac in ACADEMIC_SIGNAL_KEYWORDS):
        return True
    # Nhận diện bài viết tiếng Anh có >= 5 từ ASCII kèm năm xuất bản (20xx/19xx)
    ascii_words = re.findall(r"\b[A-Za-z]{3,}\b", entry)
    has_year = bool(re.search(r"\b(?:19|20)\d{2}\b", entry))
    return len(ascii_words) >= 5 and has_year


def _verify_single_entry(entry: str, timeout: float = 4.0) -> RefOnlineCheckResult:
    # 1. Nếu có DOI, kiểm tra trực tiếp trên Crossref /works/{doi}
    m_doi = RE_DOI.search(entry)
    if m_doi:
        doi = m_doi.group(1).rstrip(".,;)")
        code, data = _http_get_json(f"https://api.crossref.org/works/{urllib.parse.quote(doi)}", timeout=timeout)
        if code == 200 and data.get("message"):
            titles = data["message"].get("title") or []
            t_str = titles[0] if titles else doi
            return RefOnlineCheckResult(entry=entry, status="VERIFIED", detail=f"DOI hợp lệ trên Crossref ('{t_str[:65]}').")
        if code == 404:
            return RefOnlineCheckResult(entry=entry, status="SUSPECT_FAKE", detail=f"DOI '{doi}' không tồn tại trên hệ thống Crossref (HTTP 404 — nghi vấn DOI bịa).")
        return RefOnlineCheckResult(entry=entry, status="UNCHECKED", detail="Không kết nối được Crossref để kiểm tra DOI.")

    # 2. Tìm kiếm tên tài liệu trên Crossref + OpenAlex
    clean_q = re.sub(r"^\s*[\[\(]?\d{1,2}[\]\.\)]\s*", "", entry).strip()
    q_enc = urllib.parse.quote(clean_q[:220])
    src_tokens = _meaningful_tokens(clean_q)
    cited_year = re.search(r"\b((?:19|20)\d{2})\b", clean_q)
    yr_val = int(cited_year.group(1)) if cited_year else None

    cr_code, cr_data = _http_get_json(f"https://api.crossref.org/works?query.bibliographic={q_enc}&rows=3", timeout=timeout)
    if cr_code == 200:
        for item in cr_data.get("message", {}).get("items", []):
            cand_title = " ".join(item.get("title") or [])
            cand_auth = " ".join((a.get("family", "") + " " + a.get("given", "")) for a in (item.get("author") or []))
            overlap = len(src_tokens & _meaningful_tokens(cand_title + " " + cand_auth))
            if overlap >= 3:
                return RefOnlineCheckResult(entry=entry, status="VERIFIED", detail=f"Khớp tài liệu có thật trên Crossref ('{cand_title[:60]}').")

    oa_code, oa_data = _http_get_json(f"https://api.openalex.org/works?search={q_enc}&per-page=3", timeout=timeout)
    if oa_code == 200:
        for item in oa_data.get("results", []):
            cand_title = item.get("title") or ""
            pub_yr = item.get("publication_year")
            overlap = len(src_tokens & _meaningful_tokens(cand_title))
            yr_ok = (yr_val is None or pub_yr is None or abs(int(pub_yr) - yr_val) <= 2)
            if overlap >= 3 and yr_ok:
                return RefOnlineCheckResult(entry=entry, status="VERIFIED", detail=f"Khớp tài liệu có thật trên OpenAlex ('{cand_title[:60]}').")

    if cr_code == 200 or oa_code == 200:
        return RefOnlineCheckResult(
            entry=entry,
            status="SUSPECT_FAKE",
            detail="Không tìm thấy công trình/tạp chí tương ứng trên Crossref & OpenAlex (nghi vấn AI tự tạo TLTK giả).",
        )
    return RefOnlineCheckResult(entry=entry, status="UNCHECKED", detail="Không kết nối được cơ sở dữ liệu Crossref/OpenAlex.")


def verify_references_online(data: SKKNData, max_refs: int = 8, timeout: float = 4.0) -> list[RefOnlineCheckResult]:
    """Kiểm tra trực tuyến các tài liệu tham khảo học thuật/DOI trong SKKN."""
    ref_paras = [p.text.strip() for p in data.paragraphs if p.section_role == "references" and p.text.strip()]
    entries = [
        t for t in ref_paras
        if not re.match(r"^(?:[ivx0-9\.]+\s*)?(?:danh mục\s+)?tài liệu tham khảo\s*$", t, re.IGNORECASE)
    ]
    results: list[RefOnlineCheckResult] = []
    checked = 0
    for ent in entries:
        if checked >= max_refs:
            break
        if _is_academic_candidate(ent):
            results.append(_verify_single_entry(ent, timeout=timeout))
            checked += 1
    return results
