#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Script Tự Động Cập Nhật Bộ Skill Viết & Thẩm Định SKKN từ GitHub Public
- Kiểm tra phiên bản mới nhất trên GitHub (skill-skkn-viet-va-tham-dinh)
- Tải ZIP và cập nhật đồng bộ cả 2 skill + Cẩm nang hướng dẫn + File .bat
- BẢO VỆ TUYỆT ĐỐI license.key, khóa riêng tư và cấu hình cá nhân
- Tự động đồng bộ vào Google Antigravity Global (.gemini/config/skills & .gemini/antigravity/skills)
"""

import argparse
import base64
import importlib
import json
import os
import shutil
import sys
import tempfile
import urllib.error
import urllib.request
import zipfile
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

SCRIPT_DIR = Path(__file__).resolve().parent
SKILL_DIR = SCRIPT_DIR.parent
ROOT_DIR = (
    SKILL_DIR.parent.parent.parent
    if SKILL_DIR.parent.name == "skills" and SKILL_DIR.parent.parent.name == ".agents"
    else None
)

GITHUB_USER = "nguyenvanthien1812-ops"
GITHUB_REPO = "skill-skkn-viet-va-tham-dinh"

PROTECTED_FILES = {
    "config.json",
    "license.key",
    "machine_id.txt",
    "MA_MAY_CUA_BAN.txt",
    "github_config.json",
    "private_key.pem",
    "public_key.pem",
    "danh_sach_license_da_cap.json",
}

SKKN_SKILL_NAMES = ("viet-sang-kien-kinh-nghiem", "tham-dinh-sang-kien-kinh-nghiem")


def get_github_urls():
    raw_base = f"https://raw.githubusercontent.com/{GITHUB_USER}/{GITHUB_REPO}/main"
    zip_url = f"https://github.com/{GITHUB_USER}/{GITHUB_REPO}/archive/refs/heads/main.zip"
    version_url = f"{raw_base}/version.json"
    return raw_base, zip_url, version_url


def fetch_json(url: str, timeout: int = 12) -> dict:
    req = urllib.request.Request(url, headers={"User-Agent": "skkn-updater/4.1"})
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8"))


def read_local_version() -> tuple[str, dict]:
    candidates = [SKILL_DIR / "version.json"]
    if ROOT_DIR:
        candidates.insert(0, ROOT_DIR / "version.json")
    for p in candidates:
        if p.exists():
            try:
                data = json.loads(p.read_text(encoding="utf-8"))
                return data.get("version", "0.0.0"), data
            except Exception:
                pass
    return "0.0.0", {}


def compare_versions(v1: str, v2: str) -> bool:
    def _parse(v: str):
        out = []
        for part in str(v).split("."):
            try:
                out.append(int(part))
            except ValueError:
                out.append(0)
        return tuple(out)

    return _parse(v2) > _parse(v1)


def _sync_both_skills_to_global():
    try:
        import license_manager
        token = license_manager.get_license_token()
    except Exception:
        token = ""

    base_skills_dir = SKILL_DIR.parent
    for sname in SKKN_SKILL_NAMES:
        src_dir = base_skills_dir / sname
        if not src_dir.exists():
            continue
        for target_root in (
            Path.home() / ".gemini" / "config" / "skills",
            Path.home() / ".gemini" / "antigravity" / "skills",
        ):
            dst_dir = target_root / sname
            try:
                if src_dir.resolve() == dst_dir.resolve():
                    continue
                dst_dir.mkdir(parents=True, exist_ok=True)
                for item in src_dir.iterdir():
                    if item.name.startswith(".") or item.name in {"__pycache__", "dist"}:
                        continue
                    dest_item = dst_dir / item.name
                    if item.is_dir():
                        shutil.copytree(item, dest_item, dirs_exist_ok=True)
                    elif item.name not in PROTECTED_FILES:
                        shutil.copy2(item, dest_item)
                if token:
                    (dst_dir / "license.key").write_text(token.strip(), encoding="utf-8")
            except Exception:
                pass

    if token:
        try:
            usr_lic = Path.home() / ".gemini" / "license.key"
            usr_lic.parent.mkdir(parents=True, exist_ok=True)
            usr_lic.write_text(token.strip(), encoding="utf-8")
        except Exception:
            pass


def download_zip_and_update(zip_url: str) -> tuple[list[str], list[str]]:
    print("[*] Đang tải gói cập nhật SKKN mới nhất từ GitHub...")
    tmp_zip = tempfile.mktemp(suffix=".zip")
    try:
        req = urllib.request.Request(zip_url, headers={"User-Agent": "skkn-updater/4.1"})
        with urllib.request.urlopen(req, timeout=60) as resp, open(tmp_zip, "wb") as f:
            f.write(resp.read())
        print("[*] Tải về thành công! Đang giải nén và cập nhật an toàn...")

        updated: list[str] = []
        skipped: list[str] = []
        with zipfile.ZipFile(tmp_zip, "r") as z:
            namelist = z.namelist()
            prefix = ""
            for n in namelist:
                if n.endswith("/") and n.count("/") == 1:
                    prefix = n
                    break

            for member in namelist:
                if member == prefix:
                    continue
                rel_path = member[len(prefix):] if prefix and member.startswith(prefix) else member
                if not rel_path:
                    continue
                basename = os.path.basename(rel_path)
                if basename in PROTECTED_FILES or basename.endswith(".pem"):
                    skipped.append(rel_path)
                    continue

                # Ánh xạ đích cập nhật thông minh:
                # - Nếu có ROOT_DIR (.agents/skills/...): cập nhật toàn bộ gói gốc + cả 2 skill
                # - Nếu chạy độc lập trong Global/1 thư mục skill: cập nhật phần .agents/skills/<name>/...
                target: Path | None = None
                if ROOT_DIR is not None:
                    target = ROOT_DIR / rel_path
                else:
                    for sname in SKKN_SKILL_NAMES:
                        marker = f".agents/skills/{sname}/"
                        if rel_path.startswith(marker):
                            sub_rel = rel_path[len(marker):]
                            if sub_rel:
                                target = SKILL_DIR.parent / sname / sub_rel
                            break
                        elif rel_path == "version.json":
                            target = SKILL_DIR / "version.json"

                if target is None or member.endswith("/"):
                    continue

                target.parent.mkdir(parents=True, exist_ok=True)
                with z.open(member) as src, open(target, "wb") as dst:
                    dst.write(src.read())
                updated.append(rel_path)

        return updated, skipped
    finally:
        if os.path.exists(tmp_zip):
            try:
                os.remove(tmp_zip)
            except Exception:
                pass


def main():
    parser = argparse.ArgumentParser(description="Cập nhật Bộ Skill Viết & Thẩm định SKKN từ GitHub")
    parser.add_argument("--check-only", action="store_true", help="Chỉ kiểm tra phiên bản, không cập nhật")
    parser.add_argument("--yes", "-y", action="store_true", help="Tự động đồng ý cập nhật khi có phiên bản mới (không chờ nhập bàn phím)")
    parser.add_argument("--force", action="store_true", help="Buộc cập nhật lại dù đang là bản mới nhất")
    args = parser.parse_args()

    print("=" * 68)
    print("  HỆ THỐNG CẬP NHẬT TỰ ĐỘNG – SKILL VIẾT & THẨM ĐỊNH SKKN (2026)")
    print("=" * 68)

    local_ver, _ = read_local_version()
    print(f"\n[i] Phiên bản máy tính đang dùng : v{local_ver}")

    _, zip_url, version_url = get_github_urls()
    try:
        print(f"[*] Đang kết nối GitHub ({GITHUB_USER}/{GITHUB_REPO})...")
        remote_data = fetch_json(version_url, timeout=12)
        remote_ver = remote_data.get("version", "0.0.0")
        print(f"[i] Phiên bản mới nhất trên GitHub: v{remote_ver}")
    except (urllib.error.URLError, Exception) as exc:
        print(f"\n[OFFLINE] Không thể kết nối tới GitHub: {exc}")
        print("          • Kiểm tra lại kết nối Internet hoặc trạng thái kho Public trên GitHub.")
        print("          • Bộ skill hiện tại trên máy vẫn hoạt động bình thường.")
        return

    is_newer = compare_versions(local_ver, remote_ver)
    if not is_newer and not args.force:
        print(f"\n[✓] Thầy/Cô đang sử dụng PHIÊN BẢN MỚI NHẤT (v{local_ver}).")
        return

    if args.check_only:
        print(f"\n[!] Có bản cập nhật mới v{remote_ver} (hiện tại v{local_ver}).")
        for item in remote_data.get("changelog", {}).get(remote_ver, []):
            print(f"    • {item}")
        return

    print("\n" + "=" * 68)
    print(f"  PHÁT HIỆN BẢN NÂNG CẤP MỚI: v{local_ver}  -->  v{remote_ver}")
    print("=" * 68)
    for item in remote_data.get("changelog", {}).get(remote_ver, []):
        print(f"    + {item}")

    if not (args.force or args.yes) and sys.stdin.isatty():
        confirm = input("\n  Cập nhật ngay bây giờ? [Y/n] (Nhấn Enter để đồng ý): ").strip().upper()
        if confirm and confirm not in ("Y", "YES"):
            print("  Đã hủy tiến trình cập nhật.")
            return

    updated_files, skipped_files = download_zip_and_update(zip_url)
    print(f"\n[✓] Đã cập nhật {len(updated_files)} tệp mã nguồn và tài liệu.")

    # Kiểm tra & tự động kích hoạt bản quyền bằng license_manager vừa cập nhật
    try:
        if str(SCRIPT_DIR) not in sys.path:
            sys.path.insert(0, str(SCRIPT_DIR))
        if "license_manager" in sys.modules:
            importlib.reload(sys.modules["license_manager"])
        import license_manager as _lm
        for _lp in _lm.get_all_license_paths():
            try:
                if not _lp.exists():
                    continue
                _raw = _lp.read_text(encoding="utf-8").strip()
                _parts = _raw.split(".")
                if len(_parts) == 2:
                    _payload = json.loads(base64.urlsafe_b64decode(_parts[0] + "==").decode("utf-8"))
                    _lid = _payload.get("license_id", "")
                    if _lid and _lid in _lm.HARDCODED_REVOKED_IDS:
                        print("\n*** BAN QUYEN NAY DA BI TAC GIA THU HOI VINH VIEN ***")
                        _lp.unlink(missing_ok=True)
            except Exception:
                continue

        is_valid, payload, lic_err = _lm.check_current_license()
        _sync_both_skills_to_global()
        if is_valid:
            print("  [✓] TỰ ĐỘNG KIỂM TRA & KÍCH HOẠT BẢN QUYỀN THÀNH CÔNG!")
            print(f"      • Chủ sở hữu : {payload.get('name', '')} ({payload.get('email', '')})")
            print(f"      • Hết hạn    : {'VĨNH VIỄN' if _lm.is_lifetime_payload(payload) else payload.get('expiry', '')}")
        else:
            print("  [!] Đã cập nhật mã nguồn mới nhất, nhưng chưa có bản quyền hợp lệ trên máy:")
            print(f"      {lic_err}")
            print(f"      Machine ID hiện tại: {_lm.get_machine_id()}")
    except (SystemExit, KeyboardInterrupt):
        raise
    except Exception as _e:
        _sync_both_skills_to_global()
        print(f"  [!] Cảnh báo kiểm tra bản quyền sau cập nhật: {_e}")

    if skipped_files:
        print(f"[i] Đã bảo toàn {len(skipped_files)} tệp bảo mật/cá nhân.")

    print("\n" + "=" * 68)
    print(f"  [HOÀN TẤT] ĐÃ CẬP NHẬT LÊN PHIÊN BẢN v{remote_ver} THÀNH CÔNG!")
    print("=" * 68)


if __name__ == "__main__":
    main()
