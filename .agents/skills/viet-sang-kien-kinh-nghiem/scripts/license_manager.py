#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
🔐 License Manager – Kiểm Tra & Kích Hoạt License Key
Tích hợp vào viet-sang-kien-kinh-nghiem

Cách dùng (giáo viên):
  python scripts/license_manager.py --machine-id     → Lấy Machine ID để gửi tác giả
  python scripts/license_manager.py --activate <KEY> → Kích hoạt license
  python scripts/license_manager.py --check          → Kiểm tra trạng thái license
"""

import sys, os, re, json, base64, hashlib, socket, platform, uuid, subprocess
from datetime import datetime, timezone
from pathlib import Path

try:
    sys.stdout.reconfigure(encoding='utf-8')
except Exception:
    pass


def _import_cryptography():
    """Import cryptography, tự động thử site-packages của Python gốc nếu đang trong .venv."""
    global padding, hashes, serialization, default_backend
    try:
        from cryptography.hazmat.primitives.asymmetric import padding as _p
        from cryptography.hazmat.primitives import hashes as _h, serialization as _s
        from cryptography.hazmat.backends import default_backend as _db
        padding, hashes, serialization, default_backend = _p, _h, _s, _db
        return True, ""
    except ImportError as first_err:
        # Nếu đang chạy trong virtualenv/venv thiếu cryptography, thử mượn từ Python gốc (cùng phiên bản ABI)
        try:
            if sys.prefix != sys.base_prefix:
                base = Path(sys.base_prefix)
                candidates = [
                    base / "Lib" / "site-packages",
                    base / "lib" / f"python{sys.version_info.major}.{sys.version_info.minor}" / "site-packages",
                ]
                for sp in candidates:
                    if sp.exists() and str(sp) not in sys.path:
                        sys.path.append(str(sp))
                from cryptography.hazmat.primitives.asymmetric import padding as _p
                from cryptography.hazmat.primitives import hashes as _h, serialization as _s
                from cryptography.hazmat.backends import default_backend as _db
                padding, hashes, serialization, default_backend = _p, _h, _s, _db
                return True, ""
        except Exception:
            pass

        # Thử cài tự động nếu có mạng
        try:
            print("[*] Đang tự động cài đặt thư viện bảo mật cryptography...")
            subprocess.run([sys.executable, "-m", "pip", "install", "cryptography", "-q"], check=True)
            from cryptography.hazmat.primitives.asymmetric import padding as _p
            from cryptography.hazmat.primitives import hashes as _h, serialization as _s
            from cryptography.hazmat.backends import default_backend as _db
            padding, hashes, serialization, default_backend = _p, _h, _s, _db
            print("[OK] Đã cài đặt xong cryptography!")
            return True, ""
        except Exception as e2:
            return False, f"Thiếu thư viện cryptography trong Python ({sys.executable}): {first_err} / {e2}"


HAS_CRYPTO, CRYPTO_ERROR = _import_cryptography()

# ─── CẤU HÌNH ────────────────────────────────────────────────────────────────
SKILL_DIR    = Path(__file__).resolve().parent.parent
SKILL_NAME   = "viet-sang-kien-kinh-nghiem"
ALLOWED_SKILLS = {SKILL_NAME, "tham-dinh-sang-kien-kinh-nghiem", "ALL", "tao-de-toan-tuong-tu"}
ENFORCE_COMMERCIAL_LICENSE = True
ACTIVATION_TITLE = "KÍCH HOẠT BẢN QUYỀN VIẾT SÁNG KIẾN KINH NGHIỆM"

FEATURE_CATALOG = {
    "tham_dinh_60_tieu_chi": {
        "index": "1",
        "name": "Thẩm định 65 Tiêu chí Vàng SKKN & Báo cáo Biện pháp GVDG (v3.0)",
        "short": "Thẩm định 65 tiêu chí",
        "desc": "Chấm thang 100 điểm chuẩn NĐ 13/2012, TT 18/2013, NĐ 368/2026, TT 67/2026 & TT 22/2019"
    },
    "phap_y_ai_7_lop": {
        "index": "2",
        "name": "Quét Pháp y 7 Nhóm Ký hiệu AI, Mã nền XML & Văn phong LLM",
        "short": "Pháp y AI 7 lớp",
        "desc": "Phát hiện Markdown, LaTeX thô, Emoji, trích dẫn AI, nền xám XML và độ biến thiên Burstiness"
    },
    "kiem_toan_grim": {
        "index": "3",
        "name": "Kiểm toán Toán học Bảng Thực nghiệm & Kiểm định GRIM",
        "short": "Kiểm toán số liệu GRIM",
        "desc": "Kiểm tra tổng %, khớp sĩ số N xuyên suốt và phát hiện tỷ lệ % ngụy tạo"
    },
    "auto_fix_ole": {
        "index": "4",
        "name": "Làm sạch Tự động & Chuẩn hóa Công thức MathType OLE (Equation.DSMT4)",
        "short": "Auto-Fix & MathType OLE",
        "desc": "Tẩy dấu vết AI, ẩn danh chấm mù, chuẩn thể thức A4 bảo toàn 100% MathType OLE"
    }
}

ALL_SKILL_NAMES = (
    "tao-de-toan-tuong-tu",
    "soan-giao-an-tich-hop-nls",
    "tao-slide-va-video-khoi-dong",
    "tham-dinh-sang-kien-kinh-nghiem",
    "viet-ke-hoach-bai-day-stem",
    "viet-sang-kien-kinh-nghiem",
)


def is_lifetime_payload(payload: dict) -> bool:
    """Kiểm tra xem payload có phải bản quyền vĩnh viễn (trọn đời) hay không."""
    if not payload:
        return False
    if payload.get("license_type") == "lifetime":
        return True
    exp = str(payload.get("expiry", "")).strip().upper()
    return exp in ("2099-12-31", "PERMANENT", "LIFETIME")


def get_unlocked_features(payload: dict) -> list[str]:
    """Lấy danh sách các mã tiện ích được mở khóa trong payload (Tương thích ngược: mặc định ['ALL'])."""
    if not payload:
        return []
    feats = payload.get("features")
    if not feats:
        return ["ALL"]
    if isinstance(feats, str):
        feats = [f.strip() for f in feats.split(",") if f.strip()]
    if "ALL" in feats or "*" in feats:
        return ["ALL"]
    return list(feats)


def has_feature_permission(payload: dict, required_feature: str | list[str] | None = None) -> bool:
    """Kiểm tra xem payload bản quyền có quyền sử dụng tiện ích required_feature hay không."""
    if not payload:
        return False
    if not required_feature:
        return True
    unlocked = get_unlocked_features(payload)
    if "ALL" in unlocked:
        return True
    if isinstance(required_feature, str):
        return required_feature in unlocked
    if isinstance(required_feature, (list, tuple, set)):
        return any(f in unlocked for f in required_feature)
    return False


def format_features_summary(payload: dict) -> str:
    """Trả về chuỗi mô tả gói tiện ích đã mở khóa."""
    unlocked = get_unlocked_features(payload)
    if "ALL" in unlocked:
        return "🌟 TRỌN BỘ TẤT CẢ TIỆN ÍCH (FULL VIP)"
    names = []
    for code in unlocked:
        info = FEATURE_CATALOG.get(code)
        if info:
            names.append(f"[{info['index']}] {info['name']}")
        else:
            names.append(code)
    return ", ".join(names) if names else "Chưa có tiện ích nào"


def get_all_license_paths(include_cwd: bool = True) -> list[Path]:
    """
    Trả về danh sách các vị trí lưu hoặc kiểm tra license.key:
    - include_cwd=False: chỉ trả về các vị trí cố định để GHI/ĐỒNG BỘ.
    - include_cwd=True : bao gồm thêm thư mục skill anh em và thư mục làm việc (cwd) để ĐỌC.
    """
    paths = [SKILL_DIR / "license.key"]

    try:
        user_home = Path.home()
        paths.append(user_home / ".gemini" / "config" / "skills" / SKILL_NAME / "license.key")
        paths.append(user_home / ".gemini" / "antigravity" / "skills" / SKILL_NAME / "license.key")
        paths.append(user_home / ".gemini" / "license.key")
        if include_cwd:
            paths.append(user_home / ".gemini" / "config" / "license.key")
            paths.append(user_home / ".gemini" / "config" / "skills" / "license.key")
            paths.append(user_home / ".gemini" / "config" / "skills" / "tao-slide-bai-giang" / "license.key")
            for sname in ALL_SKILL_NAMES:
                if sname != SKILL_NAME:
                    paths.append(user_home / ".gemini" / "config" / "skills" / sname / "license.key")
                    paths.append(user_home / ".gemini" / "antigravity" / "skills" / sname / "license.key")
    except Exception:
        pass

    if include_cwd:
        try:
            parent = SKILL_DIR.parent
            for sname in ALL_SKILL_NAMES:
                paths.append(parent / sname / "license.key")
            paths.append(parent / "license.key")
            if parent.parent and parent.parent != parent:
                paths.append(parent.parent / "license.key")
        except Exception:
            pass

        try:
            cwd = Path.cwd().resolve()
            paths.append(cwd / "license.key")
            paths.append(cwd / SKILL_NAME / "license.key")
            paths.append(cwd / ".agents" / "skills" / SKILL_NAME / "license.key")
            paths.append(cwd / ".agents" / "license.key")
            for sname in ALL_SKILL_NAMES:
                paths.append(cwd / ".agents" / "skills" / sname / "license.key")
            if cwd != cwd.parent:
                paths.append(cwd.parent / "license.key")
                paths.append(cwd.parent / SKILL_NAME / "license.key")
        except Exception:
            pass

    unique_paths = []
    seen = set()
    for p in paths:
        try:
            resolved = p.resolve()
            if resolved not in seen:
                seen.add(resolved)
                unique_paths.append(p)
        except Exception:
            if p not in unique_paths:
                unique_paths.append(p)
    return unique_paths


LICENSE_FILE = SKILL_DIR / "license.key"

PUBLIC_KEY_PEM = """-----BEGIN PUBLIC KEY-----
MIIBIjANBgkqhkiG9w0BAQEFAAOCAQ8AMIIBCgKCAQEAsykVJf8gHugg+wgotDfK
zUlDcpW09tl/medCzkzfI/1l19nwEqbiJoNBgbroCtu2fU38Jw+saRMusXbMys3a
aCPrHKkg0ui/59jTQx82T5a3VX+fPLe+aiMwe13b/oLGur/pPU6dqr2eoYeNUt3T
9hw+jl2XHYdDgytPeRmGUE8fN/q0VQLaCuKZcXgxugc9JnGZrkZyvoiz2cmNp2mt
Sq+mLFWvPxhbx9gTlHxX7AZCIRjTSJeq9bOL7sHiuSNClRXHAQiYUppoWiumPOV7
fjegRJweRxtBVRmC/zxxL+xz6/Hgazwivog1pRE6tr4gE0xyqjGFgyOca+dW+33H
EQIDAQAB
-----END PUBLIC KEY-----"""

REVOCATION_URLS = (
    "https://raw.githubusercontent.com/nguyenvanthien1812-ops/skill-tao-de-tuong-tu/main/revoked.json",
    "https://raw.githubusercontent.com/nguyenvanthien1812-ops/skill-skkn-viet-va-tham-dinh/main/revoked.json",
)
REVOCATION_URL = REVOCATION_URLS[0]


# ─── ĐỊNH DANH PHẦN CỨNG ỔN ĐỊNH & TƯƠNG THÍCH NGƯỢC ──────────────────────────

def _read_windows_registry_ids() -> tuple[str, str, str, str]:
    """Đọc nhanh các mã định danh phần cứng ổn định từ Windows Registry (< 5ms)."""
    guid = ""
    hw_uuid = ""
    sys_mfg = ""
    sys_prod = ""
    try:
        import winreg
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Cryptography") as k:
                guid, _ = winreg.QueryValueEx(k, "MachineGuid")
        except Exception:
            pass
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"SYSTEM\HardwareConfig") as k:
                raw_cfg, _ = winreg.QueryValueEx(k, "LastConfig")
                hw_uuid = str(raw_cfg).strip().strip("{}").lower()
        except Exception:
            pass
        try:
            with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, r"HARDWARE\DESCRIPTION\System\BIOS") as k:
                sys_mfg = str(winreg.QueryValueEx(k, "SystemManufacturer")[0]).strip()
                sys_prod = str(winreg.QueryValueEx(k, "SystemProductName")[0]).strip()
        except Exception:
            pass
    except Exception:
        pass
    return str(guid).strip(), hw_uuid, sys_mfg, sys_prod


def get_machine_id() -> str:
    """
    Tạo Machine ID ổn định vĩnh viễn cho máy tính (KHÔNG phụ thuộc card Wi-Fi/LAN/VPN).
    Sử dụng Hardware UUID (LastConfig/SMBIOS) + Windows MachineGuid.
    """
    guid, hw_uuid, sys_mfg, sys_prod = _read_windows_registry_ids()
    if guid and hw_uuid:
        raw = f"HWID|{hw_uuid}|{guid}"
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]
    if guid and (sys_mfg or sys_prod):
        raw = f"HWID|{sys_mfg}|{sys_prod}|{guid}"
        return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]

    # Fallback Linux/macOS hoặc môi trường không có Registry
    linux_mid = ""
    for p_str in ("/etc/machine-id", "/var/lib/dbus/machine-id"):
        try:
            p = Path(p_str)
            if p.exists():
                linux_mid = p.read_text(encoding="utf-8").strip()
                if linux_mid:
                    break
        except Exception:
            pass
    if linux_mid:
        return hashlib.sha256(f"HWID|{linux_mid}|{platform.machine()}".encode("utf-8")).hexdigest()[:32]

    mac = uuid.UUID(int=uuid.getnode()).hex[-12:]
    raw = "|".join([mac, socket.gethostname().lower(), guid or platform.node()])
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]


def _collect_all_macs() -> set[str]:
    """Thu thập mọi địa chỉ MAC (kể cả adapter đang ngắt kết nối) để tương thích ngược với key cũ."""
    macs = set()
    try:
        macs.add(uuid.UUID(int=uuid.getnode()).hex[-12:].lower())
    except Exception:
        pass

    # 1. ipconfig /all (liệt kê cả adapter đang Disconnected/Wi-Fi/Ethernet/Bluetooth/VPN)
    try:
        out = subprocess.check_output(["ipconfig", "/all"], stderr=subprocess.DEVNULL, timeout=3).decode("utf-8", errors="ignore")
        for m in re.findall(r"\b[0-9A-Fa-f]{2}(?:[:-][0-9A-Fa-f]{2}){5}\b", out):
            mc = m.replace("-", "").replace(":", "").lower()
            if len(mc) == 12 and mc not in ("000000000000", "ffffffffffff"):
                macs.add(mc)
    except Exception:
        pass

    # 2. getmac (dự phòng)
    try:
        out = subprocess.check_output(["getmac", "/fo", "csv", "/nh"], stderr=subprocess.DEVNULL, timeout=3).decode("utf-8", errors="ignore")
        for line in out.strip().splitlines():
            parts_line = [p.strip().strip('"') for p in line.split(",")]
            if parts_line and parts_line[0]:
                mc = parts_line[0].replace("-", "").replace(":", "").lower()
                if len(mc) == 12 and mc not in ("000000000000", "ffffffffffff"):
                    macs.add(mc)
    except Exception:
        pass

    # 3. Registry NetworkAddress (nếu adapter bị ẩn hoặc đổi MAC thủ công)
    try:
        import winreg
        net_class = r"SYSTEM\CurrentControlSet\Control\Class\{4d36e972-e325-11ce-bfc1-08002be10318}"
        with winreg.OpenKey(winreg.HKEY_LOCAL_MACHINE, net_class) as root_k:
            i = 0
            while True:
                try:
                    sub_name = winreg.EnumKey(root_k, i)
                    i += 1
                    if not sub_name.isdigit():
                        continue
                    with winreg.OpenKey(root_k, sub_name) as sub_k:
                        val, _ = winreg.QueryValueEx(sub_k, "NetworkAddress")
                        mc = re.sub(r"[^0-9a-fA-F]", "", str(val)).lower()
                        if len(mc) == 12 and mc not in ("000000000000", "ffffffffffff"):
                            macs.add(mc)
                except OSError:
                    break
                except Exception:
                    continue
    except Exception:
        pass

    return macs


def get_candidate_machine_ids() -> list[str]:
    """
    Trả về danh sách tất cả Machine ID hợp lệ của máy này:
    - Hardware ID ổn định mới (không phụ thuộc MAC)
    - Tất cả Machine ID theo chuẩn cũ (MAC + Hostname + MachineGuid) cho mọi card mạng để giữ nguyên 100% key 1 năm đã cấp.
    """
    mids = [get_machine_id()]
    guid, _, _, _ = _read_windows_registry_ids()
    hosts = []
    for h in (socket.gethostname().lower(), platform.node().lower()):
        if h and h not in hosts:
            hosts.append(h)
    tail_anchors = [guid] if guid else [platform.node()]
    macs = _collect_all_macs()

    for mc in macs:
        for h in hosts:
            for tail in tail_anchors:
                raw = "|".join([mc, h, tail])
                digest = hashlib.sha256(raw.encode("utf-8")).hexdigest()[:32]
                if digest not in mids:
                    mids.append(digest)
    return mids


# ─── XÁC MINH LICENSE ────────────────────────────────────────────────────────

HARDCODED_REVOKED_IDS = {
    "master-author-vip-key",  # Thu hồi key thử nghiệm 2036 bị lọt cho giáo viên
}


_REVOCATION_MEM_CACHE: dict[str, bool] = {}
_VERIFIED_LICENSE_MEM: dict | None = None


def check_revocation(license_id: str) -> bool:
    """Kiểm tra online xem license có bị thu hồi không (kiểm tra trên cả kho tạo đề & kho SKKN). Bỏ qua nếu offline."""
    if not license_id:
        return False
    if license_id in HARDCODED_REVOKED_IDS:
        return True
    if license_id in _REVOCATION_MEM_CACHE:
        return _REVOKATION_MEM_CACHE[license_id]
    import urllib.request
    import time
    for base_u in REVOCATION_URLS:
        try:
            url = base_u + f"?t={int(time.time())}"
            req = urllib.request.Request(url, headers={"User-Agent": "license-checker/3.1"})
            with urllib.request.urlopen(req, timeout=2.0) as resp:
                revoked_list = json.loads(resp.read().decode("utf-8"))
            if isinstance(revoked_list, list) and license_id in revoked_list:
                _REVOCATION_MEM_CACHE[license_id] = True
                return True
        except Exception:
            continue
    _REVOCATION_MEM_CACHE[license_id] = False
    return False


def verify_license_key(license_key: str) -> tuple[bool, dict, str]:
    """
    Xác minh license key bằng RSA Public Key.
    Trả về (is_valid, payload_dict, error_message)
    """
    if not HAS_CRYPTO:
        return False, {}, f"Thiếu thư viện cryptography: {CRYPTO_ERROR or 'pip install cryptography'}"

    if "PASTE_PUBLIC_KEY_HERE" in PUBLIC_KEY_PEM:
        return False, {}, "Public key chưa được cấu hình trong license_manager.py"

    try:
        parts = license_key.strip().split(".")
        if len(parts) != 2:
            return False, {}, "Định dạng license key không hợp lệ"

        payload_bytes = base64.urlsafe_b64decode(parts[0] + "==")
        signature     = base64.urlsafe_b64decode(parts[1] + "==")
        payload       = json.loads(payload_bytes.decode("utf-8"))

        # Xác minh chữ ký RSA
        public_key = serialization.load_pem_public_key(
            PUBLIC_KEY_PEM.strip().encode(), backend=default_backend()
        )
        public_key.verify(
            signature, payload_bytes,
            padding.PSS(mgf=padding.MGF1(hashes.SHA256()), salt_length=padding.PSS.MAX_LENGTH),
            hashes.SHA256()
        )

        # Kiểm tra license_id bị thu hồi cứng
        lid = payload.get("license_id", "")
        if lid in HARDCODED_REVOKED_IDS:
            return False, payload, "License key này đã bị Tác giả thu hồi vĩnh viễn!"

        # Kiểm tra skill đúng
        if payload.get("skill") not in ALLOWED_SKILLS:
            return False, payload, "License key không dành cho skill này"

        # Kiểm tra machine_id (hỗ trợ cả Hardware ID mới lẫn toàn bộ MAC cũ)
        machine_id = payload.get("machine_id", "ANY")
        if machine_id != "ANY":
            candidate_mids = get_candidate_machine_ids()
            if machine_id not in candidate_mids:
                current_mid = candidate_mids[0]
                return False, payload, (
                    f"License key này được cấp cho máy khác!\n"
                    f"  Machine ID hiện tại : {current_mid}\n"
                    f"  Machine ID trong key: {machine_id}\n"
                    f"  → Liên hệ tác giả để được cấp key mới cho máy này."
                )

        # Kiểm tra hạn sử dụng (bỏ qua nếu là bản quyền vĩnh viễn)
        if not is_lifetime_payload(payload):
            expiry = datetime.strptime(payload["expiry"], "%Y-%m-%d").replace(tzinfo=timezone.utc)
            if datetime.now(timezone.utc) > expiry:
                days_overdue = (datetime.now(timezone.utc) - expiry).days
                return False, payload, (
                    f"License key đã hết hạn {days_overdue} ngày (hết hạn: {payload['expiry']}).\n"
                    f"  → Liên hệ tác giả để gia hạn hoặc nâng cấp vĩnh viễn."
                )

        return True, payload, ""

    except Exception as e:
        return False, {}, f"Lỗi xác minh: {e}"


def get_license_token() -> str:
    """Lấy chuỗi license key HỢP LỆ TỐT NHẤT trên máy (không trả về key sai máy / hết hạn / thu hồi)."""
    valid_tokens = []
    for p in get_all_license_paths(include_cwd=True):
        if not p.exists():
            continue
        try:
            t = p.read_text(encoding="utf-8").strip()
            if not t:
                continue
            ok, payload, _ = verify_license_key(t)
            if ok and payload.get("license_id", "") not in HARDCODED_REVOKED_IDS:
                valid_tokens.append((_score_valid_payload(payload), t))
        except Exception:
            continue
    if valid_tokens:
        return max(valid_tokens, key=lambda x: x[0])[1]
    return ""


def sync_skill_to_antigravity(license_content: str = None):
    """Tự động đồng bộ toàn bộ file skill & license.key (nếu hợp lệ) vào cả config và antigravity global skills."""
    try:
        import shutil
        targets = [
            Path.home() / ".gemini" / "config" / "skills" / SKILL_NAME,
            Path.home() / ".gemini" / "antigravity" / "skills" / SKILL_NAME,
        ]
        for target_dir in targets:
            target_dir.mkdir(parents=True, exist_ok=True)
            if SKILL_DIR.resolve() != target_dir.resolve():
                for item in SKILL_DIR.iterdir():
                    if item.name.startswith(".") or item.name in {"__pycache__", "test_output_figures", "dist", "license.key"}:
                        continue
                    dest = target_dir / item.name
                    try:
                        if item.is_dir():
                            shutil.copytree(item, dest, dirs_exist_ok=True)
                        else:
                            shutil.copy2(item, dest)
                    except Exception:
                        pass

            if license_content:
                try:
                    (target_dir / "license.key").write_text(license_content.strip(), encoding="utf-8")
                except Exception:
                    pass

        if license_content:
            try:
                usr_lic = Path.home() / ".gemini" / "license.key"
                usr_lic.parent.mkdir(parents=True, exist_ok=True)
                usr_lic.write_text(license_content.strip(), encoding="utf-8")
            except Exception:
                pass
    except Exception:
        pass


# ─── KÍCH HOẠT LICENSE ───────────────────────────────────────────────────────

def activate(license_key: str) -> bool:
    """Xác minh và lưu license key vào máy ở tất cả các vị trí cố định."""
    print("[*] Đang xác minh license key ...")
    is_valid, payload, error = verify_license_key(license_key)

    if not is_valid:
        print(f"[✗] License key KHÔNG HỢP LỆ:\n    {error}")
        return False

    lid = payload.get("license_id", "")
    if lid and check_revocation(lid):
        print("[✗] License key đã bị TÁC GIẢ THU HỒI.\n    → Liên hệ tác giả để được hỗ trợ.")
        return False

    clean_key = license_key.strip()

    for p in get_all_license_paths(include_cwd=False):
        try:
            p.parent.mkdir(parents=True, exist_ok=True)
            p.write_text(clean_key, encoding="utf-8")
        except Exception:
            pass

    sync_skill_to_antigravity(clean_key)

    print("\n[✓] KÍCH HOẠT THÀNH CÔNG!")
    print(f"    Chào mừng   : {payload.get('name', '')} ({payload.get('email', '')})")
    if is_lifetime_payload(payload):
        print("    Hạn sử dụng : ♾️  VĨNH VIỄN (TRỌN ĐỜI - Không giới hạn thời gian)")
    else:
        days_left = (datetime.strptime(payload["expiry"], "%Y-%m-%d").replace(tzinfo=timezone.utc)
                     - datetime.now(timezone.utc)).days
        print(f"    Hạn sử dụng : {payload['expiry']} (còn {days_left} ngày)")
    print(f"    Gói mở khóa : {format_features_summary(payload)}")
    print("    Đã tự động nạp và đồng bộ vào Google Antigravity!")
    print("    Skill đã sẵn sàng sử dụng!")
    return True


def _score_valid_payload(payload: dict) -> tuple:
    """Chấm điểm ưu tiên khi máy có nhiều file license.key hợp lệ (chọn key tốt nhất / hạn xa nhất)."""
    life_flag = 1 if is_lifetime_payload(payload) else 0
    unlocked = get_unlocked_features(payload)
    feat_score = 999 if "ALL" in unlocked else len(unlocked)
    exp = str(payload.get("expiry", "0000-00-00"))
    iss = str(payload.get("issued", "0000-00-00"))
    return (life_flag, feat_score, exp, iss)


def check_current_license() -> tuple[bool, dict, str]:
    """
    Quét TẤT CẢ vị trí license.key trên máy:
    - Chọn key hợp lệ TỐT NHẤT (ưu tiên Vĩnh viễn -> FULL ALL -> Hạn xa nhất).
    - Chỉ xóa file chứa key bị thu hồi đích danh, tuyệt đối không xóa nhầm key hợp lệ khác.
    - Nếu thất bại khi đã có file key, trả về đúng nguyên nhân lỗi (thiếu cryptography, sai máy, hết hạn...).
    """
    if not HAS_CRYPTO:
        return False, {}, f"Thiếu thư viện cryptography trên Python hiện tại ({sys.executable}). Hãy chạy cai_dat_tu_dong.bat hoặc cài: pip install cryptography"

    valid_candidates = []
    errors_seen = []
    revocation_cache: dict[str, bool] = {}

    for p in get_all_license_paths(include_cwd=True):
        if not p.exists():
            continue
        try:
            content = p.read_text(encoding="utf-8").strip()
        except Exception:
            continue
        if not content:
            continue

        is_valid, payload, err = verify_license_key(content)
        lid = payload.get("license_id", "") if isinstance(payload, dict) else ""

        # Kiểm tra thu hồi chỉ khi key giải mã được payload (hoặc nằm trong HARDCODED)
        is_revoked = False
        if lid:
            if lid not in revocation_cache:
                revocation_cache[lid] = (lid in HARDCODED_REVOKED_IDS) or check_revocation(lid)
            is_revoked = revocation_cache[lid]

        if is_revoked:
            try:
                p.unlink(missing_ok=True)
            except Exception:
                pass
            errors_seen.append((100, payload, "License key này đã bị Tác giả thu hồi vĩnh viễn! Vui lòng liên hệ Tác giả để được cấp bản quyền mới."))
            continue

        if is_valid:
            valid_candidates.append((_score_valid_payload(payload), content, payload, p))
        else:
            prio = 10
            if "hết hạn" in err.lower():
                prio = 60
            elif "máy khác" in err.lower():
                prio = 70
            elif "không dành cho skill" in err.lower():
                prio = 20
            errors_seen.append((prio, payload, err))

    if valid_candidates:
        best_score, found_key, found_payload, _ = max(valid_candidates, key=lambda x: x[0])
        # Tự động đồng bộ key tốt nhất vào các vị trí cố định + thư mục skill trong workspace hiện tại (nếu có)
        sync_targets = list(get_all_license_paths(include_cwd=False))
        try:
            cwd_skill_dir = Path.cwd().resolve() / ".agents" / "skills" / SKILL_NAME
            if cwd_skill_dir.exists():
                sync_targets.append(cwd_skill_dir / "license.key")
        except Exception:
            pass
        for p in sync_targets:
            try:
                if not p.exists() or p.read_text(encoding="utf-8").strip() != found_key:
                    p.parent.mkdir(parents=True, exist_ok=True)
                    p.write_text(found_key, encoding="utf-8")
            except Exception:
                pass
        return True, found_payload, ""

    if not ENFORCE_COMMERCIAL_LICENSE:
        return True, {
            "name": "Chế độ Tác giả / Mở tự do",
            "email": "",
            "expiry": "2099-12-31",
            "license_type": "lifetime",
            "machine_id": "ANY",
            "features": ["ALL"],
        }, ""

    if errors_seen:
        _, err_payload, err_msg = max(errors_seen, key=lambda x: x[0])
        return False, err_payload, err_msg

    return False, {}, "Chưa kích hoạt license. Vui lòng chạy KICH_HOAT_BAN_QUYEN.bat hoặc dán mã bản quyền."


def require_valid_license(required_feature: str | list[str] | None = None) -> dict:
    """
    Hàm gọi từ các script khác để bắt buộc có license hợp lệ (và đúng tiện ích đã mua).
    """
    global _VERIFIED_LICENSE_MEM
    if _VERIFIED_LICENSE_MEM is not None:
        payload = _VERIFIED_LICENSE_MEM
    else:
        is_valid, payload, error = check_current_license()
        if not is_valid:
            print("=" * 65)
            print("  ⛔  CẦN KÍCH HOẠT LICENSE ĐỂ SỬ DỤNG SKILL NÀY")
            print("=" * 65)
            print(f"\n  {error}")
            print()
            print("  📋 Để được cấp license, liên hệ tác giả:")
            print("     1. Chạy lệnh để lấy Machine ID của máy bạn:")
            print("        python scripts/license_manager.py --machine-id")
            print("     2. Gửi Machine ID cho tác giả để nhận license key.")
            print("     3. Kích hoạt: python scripts/license_manager.py --activate <KEY>")
            print("=" * 65)
            sys.exit(1)
        _VERIFIED_LICENSE_MEM = payload

    if required_feature and not has_feature_permission(payload, required_feature):
        req_codes = [required_feature] if isinstance(required_feature, str) else list(required_feature)
        req_names = [
            f"[{FEATURE_CATALOG[c]['index']}] {FEATURE_CATALOG[c]['name']}"
            if c in FEATURE_CATALOG else c
            for c in req_codes
        ]
        print("=" * 68)
        print("  🔒  TIỆN ÍCH NÀY CHƯA NẰM TRONG GÓI BẢN QUYỀN CỦA THẦY/CÔ")
        print("=" * 68)
        print(f"  • Tiện ích yêu cầu : {' / '.join(req_names)}")
        print(f"  • Gói hiện tại mở  : {format_features_summary(payload)}")
        print("-" * 68)
        print("  💡 Để mở khóa thêm tiện ích này (hoặc nâng cấp gói Trọn bộ 8 tiện ích):")
        print("     1. Liên hệ Tác giả để nhận Mã License Key nâng cấp.")
        print("     2. Dán mã mới vào KICH_HOAT_BAN_QUYEN.bat (không cần cài lại phần mềm!).")
        print("=" * 68)
        sys.exit(2)

    return payload


def copy_to_clipboard(text: str):
    """Copy text vào Clipboard trên Windows."""
    try:
        subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             'Set-Clipboard -Value ([Console]::In.ReadToEnd().TrimEnd("`r", "`n"))'],
            input=text, text=True, encoding="utf-8", check=True, capture_output=True
        )
        return True
    except Exception:
        try:
            p = subprocess.Popen(["clip"], stdin=subprocess.PIPE, shell=True)
            p.communicate(text.encode("utf-8"))
            return True
        except Exception:
            return False


# ─── MAIN (CLI) ───────────────────────────────────────────────────────────────

def main():
    import argparse
    p = argparse.ArgumentParser(description=f"License Manager – {SKILL_NAME}")
    g = p.add_mutually_exclusive_group(required=False)
    g.add_argument("--machine-id", action="store_true", help="Lấy Machine ID của máy này")
    g.add_argument("--activate",   nargs="?", const="PROMPT", metavar="LICENSE_KEY", help="Kích hoạt license key")
    g.add_argument("--check",      action="store_true",   help="Kiểm tra trạng thái license")
    g.add_argument("--silent-check", action="store_true", help="Kiểm tra license âm thầm (exit 0/1)")
    p.add_argument("--feature",    metavar="FEATURE_CODE", help="Kiểm tra quyền sử dụng một tiện ích cụ thể")
    args = p.parse_args()

    if args.silent_check:
        is_valid, payload, error = check_current_license()
        if is_valid and args.feature:
            is_valid = has_feature_permission(payload, args.feature)
        sys.exit(0 if is_valid else 1)

    if not (args.machine_id or args.activate or args.check):
        args.check = True

    if args.machine_id:
        mid = get_machine_id()
        copied = copy_to_clipboard(mid)
        print("=" * 60)
        print("         MÃ ĐỊNH DANH MÁY TÍNH (MACHINE ID)")
        print("=" * 60)
        print(f"\n   Mã máy của bạn:  {mid}\n")
        print("-" * 60)
        if copied:
            print("📋 [ĐÃ TỰ ĐỘNG COPY VÀO BỘ NHỚ TẠM / CLIPBOARD!]")
            print("👉 Bạn chỉ cần mở tin nhắn Zalo gửi cho Tác giả và bấm Ctrl + V.")
        else:
            print("👉 Vui lòng bôi đen dòng mã máy ở trên rồi bấm Ctrl + C để gửi.")
        print("=" * 60)

    elif args.activate:
        key = args.activate
        if key == "PROMPT":
            print("=" * 60)
            print(f"           {ACTIVATION_TITLE}")
            print("=" * 60)
            key = input("\n👉 Dán mã License Key bạn nhận được (Ctrl + V hoặc nhấp chuột phải) rồi Enter:\n\n> ").strip()

        if not key:
            print("[!] Mã License Key không được để trống!")
            sys.exit(1)

        ok = activate(key)
        sys.exit(0 if ok else 1)

    elif args.check:
        is_valid, payload, error = check_current_license()
        print("\n" + "=" * 65)
        if is_valid:
            is_life = is_lifetime_payload(payload)
            if is_life:
                status = "✅ HỢP LỆ (VĨNH VIỄN)"
                expiry_line = "♾️  VĨNH VIỄN (Trọn đời - Không giới hạn)"
            else:
                days_left = (datetime.strptime(payload["expiry"], "%Y-%m-%d").replace(tzinfo=timezone.utc)
                             - datetime.now(timezone.utc)).days
                status = "✅ HỢP LỆ" if days_left > 7 else f"⚠️  CÒN {days_left} NGÀY"
                expiry_line = f"{payload['expiry']} (còn {days_left} ngày)"

            unlocked = get_unlocked_features(payload)
            print(f"  Trạng thái  : {status}")
            print(f"  Tên         : {payload.get('name', '')}")
            print(f"  Email/SĐT   : {payload.get('email', '')}")
            print(f"  Hết hạn     : {expiry_line}")
            print(f"  Khóa máy    : {'Khóa theo máy này' if payload.get('machine_id') != 'ANY' else 'Không giới hạn máy'}")
            print(f"  Gói mở khóa : {format_features_summary(payload)}")
            print(f"  UNLOCKED_FEATURES : {','.join(unlocked)}")
            if "ALL" not in unlocked and FEATURE_CATALOG:
                locked = [k for k in FEATURE_CATALOG.keys() if k not in unlocked]
                locked_names = [f"[{FEATURE_CATALOG[k]['index']}] {FEATURE_CATALOG[k]['name']}" for k in locked]
                print(f"  LOCKED_FEATURES   : {','.join(locked)}")
                print(f"  Tiện ích đang khóa: {', '.join(locked_names)}")
            print("=" * 65)

            if args.feature:
                if has_feature_permission(payload, args.feature):
                    f_info = FEATURE_CATALOG.get(args.feature, {})
                    f_name = f_info.get("name", args.feature)
                    print(f"  [✓] ĐƯỢC PHÉP SỬ DỤNG TIỆN ÍCH: {f_name} ({args.feature})")
                    sys.exit(0)
                else:
                    require_valid_license(args.feature)
            sys.exit(0)
        else:
            print("  Trạng thái  : ❌ CHƯA HỢP LỆ")
            print(f"  Chi tiết    : {error}")
            print("=" * 65)
            sys.exit(1)


if __name__ == "__main__":
    main()
