import tkinter as tk
from tkinter import ttk, messagebox, filedialog, Toplevel, Label, Button, StringVar
from datetime import datetime, timedelta
import sqlite3
import tkcalendar
from tkcalendar import DateEntry
import win32print
import shutil
import sys
from reportlab.lib.pagesizes import letter
from reportlab.pdfgen import canvas
import hashlib
import hmac
import uuid
import time
import json, os
import functools
import traceback
import base64
import platform
from cryptography.fernet import Fernet
from cryptography.hazmat.primitives.asymmetric import rsa as _rsa_module, padding as _rsa_padding
from cryptography.hazmat.primitives import serialization as _rsa_serial, hashes as _rsa_hashes
 
# ═══════════════════════════════════════════════════════════════
#  IMPORT EXCEL_DB3 FUNCTIONS (All Excel operations are here)
# ═══════════════════════════════════════════════════════════════
from excel_db3 import (
    save_inventory_excel,
    load_inventory_excel,
    append_sale_to_excel,
    rebuild_sales_month,
    rebuild_sales_month_full,
    INVENTORY_FILE,
    SALES_FILE,
    LICENSE_FILE,
    _HIDDEN_DIR,
    _managed_file_access,
    initialize_hidden_storage,
    ensure_license,
)
 
# ═══════════════════════════════════════════════════════════════
#  HIDDEN DIRECTORY SETUP
# ═══════════════════════════════════════════════════════════════
def _get_app_base_path():
    try:
        if getattr(sys, 'frozen', False):
            return os.path.dirname(sys.executable)
        else:
            return os.path.dirname(os.path.abspath(__file__))
    except Exception:
        return os.getcwd()
 
_APP_HIDDEN_DIR = os.path.join(_get_app_base_path(), ".KRISCBilldata")
 
def _set_hidden(path: str):
    try:
        import ctypes
        FILE_ATTRIBUTE_HIDDEN = 0x02
        FILE_ATTRIBUTE_SYSTEM = 0x04
        FILE_ATTRIBUTE_NORMAL = 0x80
        attrs = ctypes.windll.kernel32.GetFileAttributesW(path)
        if attrs == -1:
            attrs = 0
        if os.path.isdir(path):
            new_attrs = attrs | FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM
        else:
            new_attrs = (attrs | FILE_ATTRIBUTE_HIDDEN) & ~FILE_ATTRIBUTE_SYSTEM
        if new_attrs == 0:
            new_attrs = FILE_ATTRIBUTE_NORMAL
        ctypes.windll.kernel32.SetFileAttributesW(path, new_attrs)
    except Exception as e:
        print(f"[Hidden] Could not set hidden attribute on '{path}': {e}")
 
def _unhide_file(path: str):
    try:
        import ctypes
        FILE_ATTRIBUTE_HIDDEN = 0x02
        FILE_ATTRIBUTE_SYSTEM = 0x04
        FILE_ATTRIBUTE_NORMAL = 0x80
        if not os.path.exists(path):
            return
        attrs = ctypes.windll.kernel32.GetFileAttributesW(path)
        if attrs == -1:
            attrs = 0
        new_attrs = attrs & ~(FILE_ATTRIBUTE_HIDDEN | FILE_ATTRIBUTE_SYSTEM)
        if new_attrs == 0:
            new_attrs = FILE_ATTRIBUTE_NORMAL
        ctypes.windll.kernel32.SetFileAttributesW(path, new_attrs)
    except Exception as e:
        print(f"[Unhide] Could not unhide '{path}': {e}")
 
def _ensure_hidden_dir(path: str = None) -> str:
    if path is None:
        path = _APP_HIDDEN_DIR
    if not os.path.exists(path):
        os.makedirs(path, exist_ok=True)
    _set_hidden(path)
    return path
 
def _hidden_path(filename: str) -> str:
    _ensure_hidden_dir()
    return os.path.join(_APP_HIDDEN_DIR, filename)
 
def _hidden_file(filename: str) -> str:
    return _hidden_path(filename)
 
# ═══════════════════════════════════════════════════════════════
#  ALL AUTO-CREATED FILE PATHS
# ═══════════════════════════════════════════════════════════════
CONFIG_FILE          = _hidden_path("printer_config.json")
SESSION_FILE         = _hidden_path("billing_sessions.json")
DB_FILE              = _hidden_path("BillSoft_retaildata.db")
AUTH_DB_FILE         = _hidden_path("users.db")
EXCEL_REPORT_FILE    = _hidden_path("sales_report.xlsx")
TAX_CONFIG_FILE      = _hidden_path("tax_config.json")
DAILY_DISCOUNT_FILE  = _hidden_path("daily_discount.json")
 
 
def get_absolute_license_path():
    license_path = os.path.join(_APP_HIDDEN_DIR, "license.dat")
    return license_path
 
LICENSE_FILE = get_absolute_license_path()
 
WINDOWS_PRINT_AVAILABLE = True
 
ESC_INIT          = b"\x1b@"
ESC_CUT           = b"\x1dV\x00"
ESC_BOLD_ON       = b"\x1bE\x01"
ESC_BOLD_OFF      = b"\x1bE\x00"
ESC_ALIGN_CENTER  = b"\x1ba\x01"
ESC_ALIGN_LEFT    = b"\x1ba\x00"
ESC_ALIGN_RIGHT   = b"\x1ba\x02"
ESC_DOUBLE_HEIGHT = b"\x1b!\x10"
ESC_DOUBLE_WIDTH  = b"\x1b!\x20"
ESC_NORMAL_SIZE   = b"\x1b!\x00"
ESC_UNDERLINE_ON  = b"\x1b-\x01"
ESC_UNDERLINE_OFF = b"\x1b-\x00"
ESC_FEED_LINES    = lambda n: bytes([0x1b, 0x64, n])
 
LOW_STOCK_THRESHOLD = 15
 
 
# ═══════════════════════════════════════════════════════════════
#  TAX CONFIGURATION MANAGER
# ═══════════════════════════════════════════════════════════════
DEFAULT_TAX_CONFIG = {
    "gst_enabled":          True,
    "gst_rate":             18.0,
    "split_cgst_sgst":      True,
    "tax_inclusive":        False,
    "service_tax_enabled":  False,
    "service_tax_rate":     0.0,
}
 
def load_tax_config() -> dict:
    if not os.path.exists(TAX_CONFIG_FILE):
        return DEFAULT_TAX_CONFIG.copy()
    try:
        _unhide_file(TAX_CONFIG_FILE)
        with open(TAX_CONFIG_FILE, "r") as f:
            cfg = json.load(f)
        for k, v in DEFAULT_TAX_CONFIG.items():
            cfg.setdefault(k, v)
        return cfg
    except Exception:
        return DEFAULT_TAX_CONFIG.copy()
 
def save_tax_config(cfg: dict):
    _ensure_hidden_dir()
    _unhide_file(TAX_CONFIG_FILE)
    with open(TAX_CONFIG_FILE, "w") as f:
        json.dump(cfg, f, indent=4)
 
 
# ═══════════════════════════════════════════════════════════════
#  DAILY DISCOUNT MANAGER
# ═══════════════════════════════════════════════════════════════
_DEFAULT_DAILY_DISCOUNT = {"type": "none", "value": 0.0, "date": ""}
 
def load_daily_discount() -> dict:
    today = datetime.now().strftime("%Y-%m-%d")
    if not os.path.exists(DAILY_DISCOUNT_FILE):
        return _DEFAULT_DAILY_DISCOUNT.copy()
    try:
        _unhide_file(DAILY_DISCOUNT_FILE)
        with open(DAILY_DISCOUNT_FILE, "r") as f:
            data = json.load(f)
        if data.get("date", "") != today:
            return _DEFAULT_DAILY_DISCOUNT.copy()
        return data
    except Exception:
        return _DEFAULT_DAILY_DISCOUNT.copy()
 
def save_daily_discount(disc: dict):
    _ensure_hidden_dir()
    _unhide_file(DAILY_DISCOUNT_FILE)
    disc["date"] = datetime.now().strftime("%Y-%m-%d")
    with open(DAILY_DISCOUNT_FILE, "w") as f:
        json.dump(disc, f, indent=4)
 
def clear_daily_discount():
    save_daily_discount(_DEFAULT_DAILY_DISCOUNT.copy())
 
 
def compute_tax(subtotal_after_discount: float, tax_cfg: dict) -> dict:
    rate      = tax_cfg.get("gst_rate", 0.0)    if tax_cfg.get("gst_enabled", False) else 0.0
    inclusive = tax_cfg.get("tax_inclusive", False) and tax_cfg.get("gst_enabled", False)
 
    if not tax_cfg.get("gst_enabled", False):
        taxable_value = subtotal_after_discount
        total_gst     = 0.0
        cgst = sgst   = 0.0
    elif inclusive:
        taxable_value = subtotal_after_discount / (1 + rate / 100)
        total_gst     = subtotal_after_discount - taxable_value
    else:
        taxable_value = subtotal_after_discount
        total_gst     = subtotal_after_discount * rate / 100
 
    split = tax_cfg.get("split_cgst_sgst", True)
    if tax_cfg.get("gst_enabled", False):
        half = total_gst / 2
        cgst = round(half, 2) if split else 0.0
        sgst = round(half, 2) if split else 0.0
 
    svc_rate = tax_cfg.get("service_tax_rate", 0.0) if tax_cfg.get("service_tax_enabled", False) else 0.0
    service_tax = round(subtotal_after_discount * svc_rate / 100, 2)
 
    total_tax   = round(total_gst + service_tax, 2)
 
    if inclusive:
        grand_total = round(subtotal_after_discount + service_tax, 2)
    else:
        grand_total = round(subtotal_after_discount + total_tax, 2)
 
    return {
        "taxable_value": round(taxable_value, 2),
        "cgst":          cgst if tax_cfg.get("gst_enabled", False) else 0.0,
        "sgst":          sgst if tax_cfg.get("gst_enabled", False) else 0.0,
        "total_gst":     round(total_gst, 2),
        "service_tax":   service_tax,
        "total_tax":     total_tax,
        "grand_total":   grand_total,
        "inclusive":     inclusive,
    }
 
 
# ═══════════════════════════════════════════════════════════════
#  LICENSE SYSTEM
# ═══════════════════════════════════════════════════════════════
def _get_machine_id() -> str:
    raw = str(uuid.getnode())
    return hashlib.sha256(raw.encode()).hexdigest()[:24].upper()
 
 
_KF1 = "Zn9kfm4dA3YWfBBiYx0UBhFrGQwKbnJrHHI4fXt/HRElEwUQLjgyNy1YGAtHAnQeCQoUChMGEAIOfnASe3lwdTgTDBMaFwgnexd/d2dxQEo="
_KF2 = "agVsCSYtDAMcDXJYGCEZXWExBRoNMzp3CwMMEDExMil9aCQ3Ayh3EDMRYhMKJXMEM3p0KXMbbjEwDRcaOXAEKAFuW14IJzoaKhkP"
_KF3 = "aUMaYzYLBTlpAgEBHgQycGEqA3U1Hh0gZgsxdipwKhQbSnYfeQAACzUxD3MTKG1mcDByIC0WNRY5di0UDG43bzQrSUkHDA=="
_KF4 = "AnF3E2EjamcJORRhKzNpXmMDHQl9CTEyPiAsGCIAJWUbdSsBFQEFFQoWPQMJGT4cXV0NLi8rDCEhDhoOH0sBNhhnWwY4IwAAIxw2JQYxGwQ2Okh0AA=="
_KF5 = "Mj0ZIHAyBCw9AzQ4Vw0RJTtwGzUzFictKwQJPg16TDMzNAx3HCMdFXBHAQ4zPgFTNAoXDB0YHSk6CDVlAiQHfW84HzALBwMB"
_KF6 = "fAMZNDcoDy8RFhE4FgwAfE43KzVtBBQZK2ciL24CLR5bQVkvNBwWBA4HEEtqcn5kdXV4F2UTABAJFgVyCgIGfmR1HRtZ"
 
_DK1 = "Ea20XB0Xy8Y5yvi4fISPCwFuK1P6dSzrLcNT8fZGxhRz+tHeEfEBHdQU/VGrR1k2ITSWCcv0iPQ8Y3qn"
_DK2 = "5PzM3pCURO9OW0munJi4bNbyLPyZjhc6KvOkqSzvXKpPgX5C+sG0R/ADFm4apXF6nEkgR14t+9P8g6Xs"
_DK3 = "k7+dvzVU7MNXbFUqVYGqmEiGnBoDBqdYRaI5a5pGbFhI/So9jw/7A0ChemM0ngHvYYNrVkDvr4UDKmQ0"
_DK4 = "SplfV7FR/z9n8KBY+eQijpRlpualfr/H8XamtThIitQHx+yEmL4+T/YOUjis1sE1MJFkpB1kPUAjho4n"
 
_KS = [
    b'KRISC_F1_2026_XOR',
    b'ABU_DHABI_FRAG_02',
    b'BILLSOFT_KEY_SEC3',
    b'LICENSE_GUARD_004',
    b'ANTI_TAMPER_05_KS',
    b'SECURE_FRAG_SIX06',
]
_KO = [2, 0, 4, 1, 5, 3]
_KI = "0DFF0AC1CBB2F0F6FC1163A66F78D438254A21958F1A1C6BE7A2CFFECEC702E3"
_KB = [_KF1, _KF2, _KF3, _KF4, _KF5, _KF6]
 
 
def bill() -> bytes:
    import hashlib as _hl
    raw = []
    for o in _KO:
        xored = base64.b64decode(_KB[o])
        salt  = _KS[o]
        orig  = bytes(xored[j] ^ salt[j % len(salt)] for j in range(len(xored)))
        raw.append((o, orig))
    raw.sort(key=lambda x: x[0])
    pem = b''.join(p for _, p in raw)
    if _hl.sha256(pem).hexdigest().upper() != _KI:
        raise RuntimeError(
            "Security: License key integrity check failed. "
            "The application cannot start."
        )
    return pem
 
 
def Bill_load():
    pub_pem = bill()
    return _rsa_serial.load_pem_public_key(pub_pem)
 
def verify_renewal_key(serial, machine_id, expiry_date, renewal_key):
    try:
        payload   = f"{serial.upper()}|{machine_id.upper()}|{expiry_date}".encode("utf-8")
        signature = base64.b64decode(renewal_key.strip())
        pub_key   = Bill_load()
        pub_key.verify(
            signature, payload,
            _rsa_padding.PSS(mgf=_rsa_padding.MGF1(_rsa_hashes.SHA256()),
                             salt_length=_rsa_padding.PSS.MAX_LENGTH),
            _rsa_hashes.SHA256()
        )
        return True
    except Exception:
        return False
 
def parse_activation_key(activation_key):
    activation_key = activation_key.strip()
    if ":" not in activation_key:
        raise ValueError("Invalid activation key format.")
    expiry_date, _, sig_b64 = activation_key.partition(":")
    expiry_date = expiry_date.strip()
    sig_b64     = sig_b64.strip()
    try:
        datetime.strptime(expiry_date, "%Y-%m-%d")
    except ValueError:
        raise ValueError("Activation key contains invalid date.")
    return expiry_date, sig_b64
 
 
def verify_activation_key(machine_id, activation_key):
    try:
        expiry_date, sig_b64 = parse_activation_key(activation_key)
        payload   = f"{machine_id.upper()}|{expiry_date}".encode("utf-8")
        signature = base64.b64decode(sig_b64)
        pub_key   = Bill_load()
        pub_key.verify(
            signature, payload,
            _rsa_padding.PSS(mgf=_rsa_padding.MGF1(_rsa_hashes.SHA256()),
                             salt_length=_rsa_padding.PSS.MAX_LENGTH),
            _rsa_hashes.SHA256()
        )
        return True, expiry_date
    except Exception:
        return False, ""
 
def _build_preact_secret_key() -> str:
    machine_id = _get_machine_id()
    salt   = b"KRISC_ACT_2026"
    raw    = machine_id.encode("utf-8")
    salted = bytes(raw[i] ^ salt[i % len(salt)] for i in range(len(raw)))
    return base64.b64encode(salted).decode()
 
def _decode_preact_secret_key(secret_key: str) -> str:
    try:
        salt   = b"KRISC_ACT_2026"
        salted = base64.b64decode(secret_key.strip())
        raw    = bytes(salted[i] ^ salt[i % len(salt)] for i in range(len(salted)))
        return raw.decode("utf-8")
    except Exception:
        raise ValueError("Invalid Secret Key.")
 
 
def _derive_fernet_key():
    machine_id = _get_machine_id()
    raw = hashlib.sha256(f"KRISC_BILL_FERNET::{machine_id}".encode()).digest()
    return base64.urlsafe_b64encode(raw)
 
_REG_PATH = r"Software\KriscSystems\BillSoft"
 
def _compute_expiry_seal(serial: str, machine_id: str, expiry_date: str) -> str:
    fernet_key = _derive_fernet_key()
    hmac_key   = hashlib.sha256(fernet_key).digest()
    payload    = f"{serial.upper()}|{machine_id.upper()}|{expiry_date}".encode("utf-8")
    seal       = hmac.new(hmac_key, payload, hashlib.sha256).hexdigest().upper()
    return seal
 
def _verify_expiry_seal(data: dict) -> bool:
    seal_stored = data.get("expiry_seal", "")
    if not seal_stored:
        return False
    serial      = data.get("serial", "")
    machine_id  = data.get("machine_id", "")
    expiry_date = data.get("expiry_date", "")
    expected    = _compute_expiry_seal(serial, machine_id, expiry_date)
    if seal_stored.upper() != expected.upper():
        return False
    return True
 
def _reg_write(name: str, value: str):
    try:
        import winreg
        fernet    = Fernet(_derive_fernet_key())
        encrypted = fernet.encrypt(value.encode()).decode()
        key = winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, _REG_PATH, 0,
                                  winreg.KEY_SET_VALUE)
        winreg.SetValueEx(key, name, 0, winreg.REG_SZ, encrypted)
        winreg.CloseKey(key)
    except Exception as e:
        print(f"[RegVault] write error: {e}")
 
def _reg_read(name: str):
    try:
        import winreg
        fernet    = Fernet(_derive_fernet_key())
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _REG_PATH, 0,
                              winreg.KEY_READ)
        encrypted, _ = winreg.QueryValueEx(key, name)
        winreg.CloseKey(key)
        return fernet.decrypt(encrypted.encode()).decode()
    except Exception:
        return None
 
def _reg_delete(name: str):
    try:
        import winreg
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, _REG_PATH, 0,
                              winreg.KEY_SET_VALUE)
        winreg.DeleteValue(key, name)
        winreg.CloseKey(key)
    except Exception:
        pass
 
def _compute_file_hash(file_path: str) -> str:
    try:
        file_path = os.path.abspath(file_path)
        with open(file_path, "rb") as f:
            return hashlib.sha256(f.read()).hexdigest()
    except Exception:
        return ""
 
def _save_file_hash(file_path: str):
    file_path = os.path.abspath(file_path)
    h = _compute_file_hash(file_path)
    if h:
        _reg_write("license_hash", h)
 
def _verify_file_hash(file_path: str) -> bool:
    stored_hash = _reg_read("license_hash")
    if stored_hash is None:
        return True
    if not os.path.exists(file_path):
        return True
    current_hash = _compute_file_hash(file_path)
    if current_hash != stored_hash:
        return False
    return True
 
 
class LicenseDB:
    def __init__(self, file_path=None):
        if file_path is None:
            self.file_path = get_absolute_license_path()
        else:
            self.file_path = file_path
        self._fernet = Fernet(_derive_fernet_key())
        dir_path = os.path.dirname(self.file_path)
        if dir_path and not os.path.exists(dir_path):
            try:
                os.makedirs(dir_path, exist_ok=True)
                _set_hidden(dir_path)
            except Exception as e:
                print(f"[LicenseDB] Warning: Could not create directory: {e}")
 
    def save(self, data):
        with _managed_file_access():
            clean = {k: v for k, v in data.items() if k != "id"}
            try:
                encrypted = self._fernet.encrypt(json.dumps(clean).encode("utf-8"))
                dir_path = os.path.dirname(self.file_path)
                if dir_path and not os.path.exists(dir_path):
                    os.makedirs(dir_path, exist_ok=True)
                    _set_hidden(dir_path)
                with open(self.file_path, "wb") as f:
                    f.write(encrypted)
                _set_hidden(self.file_path)
                _save_file_hash(self.file_path)
                _reg_write("serial",      clean.get("serial", ""))
                _reg_write("machine_id",  clean.get("machine_id", ""))
                _reg_write("expiry_date", clean.get("expiry_date", ""))
                _reg_write("expiry_seal", clean.get("expiry_seal", ""))
                _reg_write("first_login", clean.get("first_login", ""))
                _reg_write("status",      clean.get("status", ""))
            except Exception as e:
                print(f"[LicenseDB] save error: {e}")
                traceback.print_exc()
                raise
 
    def load(self):
        if not os.path.exists(self.file_path):
            return None
        try:
            with open(self.file_path, "rb") as f:
                encrypted = f.read()
            decrypted = self._fernet.decrypt(encrypted)
            return json.loads(decrypted.decode("utf-8"))
        except Exception as e:
            print(f"[LicenseDB] load error (tampered?): {e}")
            return None
 
 
class LicenseManager:
    def __init__(self):
        self._db = LicenseDB()
 
    def _vault_serial(self):
        return _reg_read("serial")
 
    def _vault_expiry(self):
        return _reg_read("expiry_date")
 
    def _vault_activated(self):
        registry_has_data = _reg_read("serial") is not None
        file_exists       = os.path.exists(self._db.file_path)
 
        if not registry_has_data:
            return False
 
        if not file_exists:
            return "blocked"
 
        expiry_str = _reg_read("expiry_date")
        if expiry_str:
            try:
                expiry = datetime.fromisoformat(expiry_str)
                if datetime.now() > expiry:
                    return "expired"
            except Exception:
                pass
 
        stored_hash = _reg_read("license_hash")
        if stored_hash is not None:
            current_hash = _compute_file_hash(self._db.file_path)
            if current_hash != stored_hash:
                return "blocked"
 
        reg_serial      = _reg_read("serial")
        reg_machine_id  = _reg_read("machine_id")
        reg_expiry_date = _reg_read("expiry_date")
        reg_expiry_seal = _reg_read("expiry_seal")
        if all([reg_serial, reg_machine_id, reg_expiry_date, reg_expiry_seal]):
            expected_seal = _compute_expiry_seal(reg_serial, reg_machine_id, reg_expiry_date)
            if reg_expiry_seal.upper() != expected_seal.upper():
                return "blocked"
 
        return True
 
    def _vault_restore(self):
        serial      = _reg_read("serial")
        machine_id  = _reg_read("machine_id")
        expiry_date = _reg_read("expiry_date")
        expiry_seal = _reg_read("expiry_seal")
        first_login = _reg_read("first_login")
        last_seen   = _reg_read("last_seen")
        status      = _reg_read("status")
        if not all([serial, machine_id, expiry_date, first_login]):
            return None
        return {
            "serial":      serial,
            "machine_id":  machine_id,
            "expiry_date": expiry_date,
            "expiry_seal": expiry_seal or "",
            "first_login": first_login,
            "last_seen":   last_seen or datetime.now().isoformat(),
            "status":      status or "active",
            "private_key": "",
        }
 
    def get_serial(self):
        data = self._db.load()
        if data: return data["serial"]
        vault = self._vault_restore()
        if vault: return vault["serial"]
        return ""
 
    def get_machine_id(self):
        return _get_machine_id()
 
    def get_expiry_date(self):
        data = self._db.load()
        if data: return data["expiry_date"]
        vault = self._vault_restore()
        if vault: return vault["expiry_date"]
        return ""
 
    def get_secret_key(self):
        serial     = self.get_serial()
        machine_id = self.get_machine_id()
        if not serial:
            combined = f"{machine_id}:{machine_id}"
        else:
            combined = f"{serial}:{machine_id}"
        return base64.b64encode(combined.encode()).decode()
 
    @staticmethod
    def decode_secret_key(secret_key):
        try:
            decoded = base64.b64decode(secret_key.strip()).decode()
            parts   = decoded.split(":")
            if len(parts) != 2:
                raise ValueError("Invalid format")
            return parts[0], parts[1]
        except Exception:
            raise ValueError("Invalid Secret Key.")
 
    def get_first_login_date(self):
        data = self._db.load()
        if data:
            try:
                return datetime.fromisoformat(data["first_login"])
            except Exception:
                pass
        return None
 
    def is_activated(self):
        if _reg_read("serial") is None:
            return False
        if not os.path.exists(self._db.file_path):
            return False
        data = self._db.load()
        return data is not None
 
    def activate_license(self, activation_key):
        machine_id = _get_machine_id()
        is_valid, expiry_date = verify_activation_key(machine_id, activation_key)
        if not is_valid:
            return False, "Invalid activation key."
        today  = datetime.now()
        serial = uuid.uuid4().hex[:16].upper()
        private_key = hashlib.sha256(
            f"{serial}{machine_id}{today.isoformat()}".encode()
        ).hexdigest().upper()
        expiry_seal = _compute_expiry_seal(serial, machine_id, expiry_date)
        record = {
            "serial":      serial,
            "machine_id":  machine_id,
            "private_key": private_key,
            "first_login": today.isoformat(),
            "expiry_date": expiry_date,
            "expiry_seal": expiry_seal,
            "last_seen":   today.isoformat(),
            "status":      "active",
        }
        try:
            self._db.save(record)
            _reg_write("last_seen", today.isoformat())
            return True, f"License activated successfully!\nExpiry: {expiry_date}"
        except Exception as e:
            return False, f"Activation failed: {e}"
 
    def check_license(self):
        today = datetime.now()
        reg_last_seen = _reg_read("last_seen")
        if reg_last_seen:
            try:
                last_seen_dt = datetime.fromisoformat(reg_last_seen)
                if today < last_seen_dt:
                    return "tampered", 0
            except Exception:
                pass
        _reg_write("last_seen", today.isoformat())
        vault_status = self._vault_activated()
        if vault_status == "blocked":
            return "blocked", 0
        if vault_status == "expired":
            return "expired", 0
        if vault_status is False:
            return "not_activated", 0
        data = self._db.load()
        if data is None:
            return "blocked", 0
        file_last_seen = data.get("last_seen", "")
        if file_last_seen:
            try:
                file_last_seen_dt = datetime.fromisoformat(file_last_seen)
                if today < file_last_seen_dt:
                    return "tampered", 0
            except Exception:
                pass
        reg_serial = _reg_read("serial")
        if reg_serial and data.get("serial", "").upper() != reg_serial.upper():
            return "blocked", 0
        if data.get("machine_id", "") != _get_machine_id():
            return "blocked", 0
        if not _verify_expiry_seal(data):
            return "blocked", 0
        try:
            expiry    = datetime.fromisoformat(data["expiry_date"])
            remaining = (expiry - today).days
            data["last_seen"] = today.isoformat()
            self._db.save(data)
            if remaining <= 0:
                return "expired", 0
            elif remaining <= 7:
                return "warning", remaining
            else:
                return "ok", remaining
        except Exception:
            return "expired", 0
 
    def _fallback_save(self, record):
        clean     = {k: v for k, v in record.items() if k != "id"}
        encrypted = self._db._fernet.encrypt(json.dumps(clean).encode("utf-8"))
        dir_path  = os.path.dirname(self._db.file_path)
        if dir_path and not os.path.exists(dir_path):
            os.makedirs(dir_path, exist_ok=True)
            _set_hidden(dir_path)
        with open(self._db.file_path, "wb") as f:
            f.write(encrypted)
        _set_hidden(self._db.file_path)
        _save_file_hash(self._db.file_path)
        _reg_write("serial",      clean.get("serial", ""))
        _reg_write("machine_id",  clean.get("machine_id", ""))
        _reg_write("expiry_date", clean.get("expiry_date", ""))
        _reg_write("expiry_seal", clean.get("expiry_seal", ""))
        _reg_write("first_login", clean.get("first_login", ""))
        _reg_write("status",      clean.get("status", ""))
 
    def renew_license(self, renewal_key):
        data = self._db.load()
        if not data:
            data = self._vault_restore()
            if not data:
                return False, "License record not found. Cannot renew."
        serial     = data["serial"]
        machine_id = data["machine_id"]
        new_expiry = (datetime.now() + timedelta(days=365)).strftime("%Y-%m-%d")
        if not verify_renewal_key(serial, machine_id, new_expiry, renewal_key):
            return False, (
                "Invalid renewal key.\n"
                f"Serial    : {serial}\n"
                f"Machine ID: {machine_id}"
            )
        today = datetime.now()
        data["first_login"] = today.isoformat()
        data["expiry_date"] = new_expiry
        data["expiry_seal"] = _compute_expiry_seal(
            data["serial"], data["machine_id"], new_expiry)
        data["last_seen"]   = today.isoformat()
        data["status"]      = "active"
        self._db.save(data)
        _reg_write("last_seen", today.isoformat())
        return True, f"License renewed successfully!\nNew expiry: {new_expiry}"
 
 
# ═══════════════════════════════════════════════════════════════
#  ACTIVATION DIALOG
# ═══════════════════════════════════════════════════════════════
def show_activation_dialog(parent=None):
    lm     = LicenseManager()
    result = {"activated": False}
 
    win = tk.Toplevel(parent) if parent else tk.Tk()
    win.title("Product Activation")
    win.resizable(False, False)
    win.configure(bg="#080808")
    W, H = 520, 510
    win.geometry(f"{W}x{H}")
    win.update_idletasks()
    x = (win.winfo_screenwidth()  - W) // 2
    y = (win.winfo_screenheight() - H) // 2
    win.geometry(f"{W}x{H}+{x}+{y}")
    win.lift(); win.focus_force()
    if parent:
        win.after(50, win.grab_set)
 
    header = tk.Frame(win, bg="#1565C0", pady=18)
    header.pack(fill="x")
    tk.Label(header, text="🔑  Product Activation",
             font=("Segoe UI", 16, "bold"), bg="#1565C0", fg="#ffffff").pack()
    tk.Label(header,
             text="Enter your Activation Key to continue.",
             font=("Segoe UI", 10), bg="#1565C0", fg="#BBDEFB",
             justify="center").pack(pady=(4, 0))
 
    body = tk.Frame(win, bg="#0d1117", padx=30, pady=20)
    body.pack(fill="both", expand=True)
 
    secret_key = _build_preact_secret_key()
 
    tk.Label(body, text="Your Secret Key",
            font=("Segoe UI", 10, "bold"), bg="#0d1117", fg="#e6edf3").pack(anchor="w", pady=(0, 2))
    tk.Label(body, text="Send this to the developer to receive your Activation Key.",
            font=("Segoe UI", 9), bg="#0d1117", fg="#8b949e").pack(anchor="w", pady=(0, 6))
 
    sk_row = tk.Frame(body, bg="#0d1117")
    sk_row.pack(fill="x", pady=(0, 18))
    sk_var = tk.StringVar(value=secret_key)
    tk.Entry(sk_row, textvariable=sk_var, font=("Courier", 10),
             bg="#21262d", fg="#e6edf3", insertbackground="#e6edf3",
             bd=1, relief="solid", state="readonly", readonlybackground="#21262d"
    ).pack(side=tk.LEFT, ipady=8, fill="x", expand=True, padx=(0, 6))
 
    def copy_sk():
        win.clipboard_clear(); win.clipboard_append(secret_key)
        copy_sk_btn.config(text="✓ Copied", bg="#2ea043")
        win.after(1500, lambda: copy_sk_btn.config(text="Copy", bg="#2383E2"))
 
    copy_sk_btn = tk.Button(sk_row, text="Copy", command=copy_sk,
        bg="#2383E2", fg="#ffffff", font=("Segoe UI", 9, "bold"),
        bd=0, padx=12, pady=6, cursor="hand2")
    copy_sk_btn.pack(side=tk.LEFT)
 
    tk.Label(body, text="Activation Key",
            font=("Segoe UI", 10, "bold"), bg="#0d1117", fg="#e6edf3").pack(anchor="w", pady=(0, 2))
    tk.Label(body, text="Paste the Activation Key provided by the developer.",
            font=("Segoe UI", 9), bg="#0d1117", fg="#8b949e").pack(anchor="w", pady=(0, 6))
 
    key_var   = tk.StringVar()
    key_entry = tk.Entry(body, textvariable=key_var, font=("Courier", 11),
        bg="#21262d", fg="#e6edf3", insertbackground="#e6edf3",
        bd=1, relief="solid", justify="center")
    key_entry.pack(fill="x", ipady=10, pady=(0, 4))
    key_entry.focus_set()
 
    expiry_info = tk.Label(body, text="", font=("Segoe UI", 9, "italic"),
        bg="#0d1117", fg="#58a6ff")
    expiry_info.pack(anchor="w", pady=(0, 6))
 
    contact_frame = tk.Frame(body, bg="#161b22")
    contact_frame.pack(fill="x", pady=(0, 16))
    tk.Label(contact_frame,
        text="📞 (+91) 75 98 70 90 83   |   💬 WhatsApp: (+91) 75 98 70 90 83",
        font=("Segoe UI", 9), bg="#161b22", fg="#8b949e").pack(pady=8)
 
    def on_key_change(*_):
        val = key_var.get().strip()
        if ":" in val:
            try:
                expiry_date, _ = parse_activation_key(val)
                expiry_info.config(text=f"  📅  Expiry date: {expiry_date}", fg="#1565C0")
            except Exception:
                expiry_info.config(text="  ⚠  Key format not recognised", fg="#E65100")
        else:
            expiry_info.config(text="")
 
    key_var.trace("w", on_key_change)
 
    msg_label = tk.Label(body, text="", font=("Segoe UI", 10),
                         bg="#131212", fg="#C62828", wraplength=440)
    msg_label.pack(pady=(0, 8))
 
    def attempt_activate(event=None):
        key = key_var.get().strip()
        if not key:
            msg_label.config(text="⚠  Please paste the activation key.", fg="#E65100"); return
        success, message = lm.activate_license(key)
        if success:
            result["activated"] = True
            try: messagebox.showinfo("✅  Activated", message, parent=win)
            except Exception: pass
            try: win.destroy()
            except Exception: pass
        else:
            msg_label.config(text="✗  " + message.split("\n")[0], fg="#C62828")
            key_var.set(""); expiry_info.config(text=""); key_entry.focus_set()
 
    key_entry.bind("<Return>", attempt_activate)
 
    btn_row = tk.Frame(body, bg="#101010"); btn_row.pack(fill="x", pady=(4, 0))
    tk.Button(btn_row, text="Activate", command=attempt_activate,
              bg="#1565C0", fg="#ffffff", font=("Segoe UI", 12, "bold"),
              bd=0, padx=24, pady=10, cursor="hand2", relief="flat",
              activebackground="#0D47A1", activeforeground="#ffffff").pack(
        side=tk.LEFT, expand=True, fill=tk.X, padx=(0, 6))
    tk.Button(btn_row, text="Exit App", command=lambda: [win.destroy()],
              bg="#E53935", fg="#ffffff", font=("Segoe UI", 12, "bold"),
              bd=0, padx=24, pady=10, cursor="hand2", relief="flat",
              activebackground="#B71C1C", activeforeground="#ffffff").pack(
        side=tk.LEFT, expand=True, fill=tk.X)
 
    tk.Label(win, text="Krisc_soft Pvt Ltd  —  📞 (+91) 75 98 70 90 83",
             font=("Segoe UI", 8), bg="#F5F5F5", fg="#757575").pack(
        side="bottom", fill="x", pady=6)
 
    if parent is None: win.mainloop()
    else: win.wait_window()
    return result["activated"]
 
 
def show_renewal_dialog(parent=None):
    lm         = LicenseManager()
    secret_key = lm.get_secret_key()
    expiry     = lm.get_expiry_date()
    win = tk.Toplevel(parent) if parent else tk.Tk()
    win.title("License Renewal")
    win.resizable(False, False)
    win.configure(bg="#1a1a2e")
    W, H = 500, 400
    win.geometry(f"{W}x{H}")
    win.update_idletasks()
    x = (win.winfo_screenwidth()  - W) // 2
    y = (win.winfo_screenheight() - H) // 2
    win.geometry(f"{W}x{H}+{x}+{y}")
    win.lift(); win.focus_force()
    if parent: win.after(50, win.grab_set)
    tk.Label(win, text="License Renewal", font=("Segoe UI", 15, "bold"),
             bg="#1a1a2e", fg="#00d4ff").pack(pady=(22, 4))
    tk.Label(win, text="Send your Secret Key to the developer to receive a Renewal Key.",
             font=("Segoe UI", 10), bg="#1a1a2e", fg="#aaaaaa",
             wraplength=440, justify="center").pack(pady=(0, 14))
    sk_frame = tk.Frame(win, bg="#1a1a2e")
    sk_frame.pack(pady=(0, 6), padx=30, fill="x")
    tk.Label(sk_frame, text="Your Secret Key:", font=("Segoe UI", 10, "bold"),
             bg="#1a1a2e", fg="#ffcc00").pack(anchor="w", pady=(0, 4))
    sk_var   = tk.StringVar(value=secret_key)
    sk_entry = tk.Entry(sk_frame, textvariable=sk_var, font=("Courier", 11, "bold"),
                        bg="#0d1117", fg="#00ff99", bd=0, justify="left",
                        state="readonly", readonlybackground="#0d1117")
    sk_entry.pack(side=tk.LEFT, ipady=8, fill="x", expand=True, padx=(0, 6))
    def copy_sk():
        win.clipboard_clear(); win.clipboard_append(secret_key)
        copy_btn.config(text="✓ Copied")
        win.after(1500, lambda: copy_btn.config(text="Copy"))
    copy_btn = tk.Button(sk_frame, text="Copy", command=copy_sk,
                         bg="#333355", fg="#fff", font=("Segoe UI", 9),
                         bd=0, padx=10, pady=4, cursor="hand2")
    copy_btn.pack(side=tk.LEFT)
    tk.Label(win, text="Enter Renewal Key:", font=("Segoe UI", 10, "bold"),
             bg="#1a1a2e", fg="#aaaaaa").pack(pady=(16, 4))
    key_var   = tk.StringVar()
    key_entry = tk.Entry(win, textvariable=key_var, font=("Courier", 11),
                         width=44, bg="#16213e", fg="#00ff99",
                         insertbackground="#00ff99", bd=0, justify="center")
    key_entry.pack(ipady=10, padx=20, fill="x")
    key_entry.focus_set()
    msg_label = tk.Label(win, text="", font=("Segoe UI", 10),
                         bg="#1a1a2e", fg="#ff4444", wraplength=440)
    msg_label.pack(pady=6)
    def attempt_renew(event=None):
        key = key_var.get().strip()
        if not key:
            msg_label.config(text="Please enter the renewal key.", fg="#ff8800"); return
        success, message = lm.renew_license(key)
        if success:
            try: messagebox.showinfo("Renewed", message, parent=win)
            except Exception: pass
            try: win.destroy()
            except Exception: pass
        else:
            msg_label.config(text=message.split("\n")[0], fg="#ff4444"); key_var.set("")
    key_entry.bind("<Return>", attempt_renew)
    btn_frame = tk.Frame(win, bg="#1a1a2e"); btn_frame.pack(pady=6)
    tk.Button(btn_frame, text="Activate", command=attempt_renew,
              bg="#00d4ff", fg="#000", font=("Segoe UI", 11, "bold"),
              bd=0, padx=20, pady=8, cursor="hand2").pack(side=tk.LEFT, padx=8)
    tk.Button(btn_frame, text="Cancel", command=win.destroy,
              bg="#333355", fg="#fff", font=("Segoe UI", 11),
              bd=0, padx=20, pady=8, cursor="hand2").pack(side=tk.LEFT, padx=8)
    if parent is None: win.mainloop()
    return win
 
 
# ═══════════════════════════════════════════════════════════════
#  SESSION TRACKER
# ═══════════════════════════════════════════════════════════════
class SessionTracker:
    def __init__(self, session_file=None):
        self.session_file    = session_file if session_file else SESSION_FILE
        self.current_session = {
            "start_time": datetime.now().isoformat(),
            "functions":  {}, "status": "in_progress", "user": None
        }
 
    def get_success_stats(self):
        sessions   = self._load_sessions()
        successful = [s for s in sessions if s.get("status") == "successful"]
        if not successful: return 0, None
        return len(successful), successful[-1].get("end_time")
 
    def set_user(self, username): self.current_session["user"] = username
 
    def track_function(self, function_name, success=True, error_msg=None, details=None):
        self.current_session["functions"][function_name] = {
            "success":   success,
            "timestamp": datetime.now().isoformat(),
            "error":     error_msg,
            "details":   details
        }
 
    def is_session_successful(self):
        if not self.current_session["functions"]: return True
        return all(f["success"] for f in self.current_session["functions"].values())
 
    def end_session(self):
        self.current_session["end_time"] = datetime.now().isoformat()
        self.current_session["status"]   = "successful" if self.is_session_successful() else "failed"
        start = datetime.fromisoformat(self.current_session["start_time"])
        end   = datetime.fromisoformat(self.current_session["end_time"])
        self.current_session["duration_seconds"] = (end - start).total_seconds()
        self._save_session()
        return self.current_session["status"] == "successful"
 
    def _save_session(self):
        sessions = self._load_sessions()
        sessions.append(self.current_session)
        if len(sessions) > 1000: sessions = sessions[-1000:]
        try:
            _ensure_hidden_dir()
            _unhide_file(self.session_file)
            with open(self.session_file, 'w') as f:
                json.dump(sessions, f, indent=2)
        except Exception as e:
            print(f"Error saving session: {e}")
 
    def _load_sessions(self):
        if not os.path.exists(self.session_file): return []
        try:
            _unhide_file(self.session_file)
            with open(self.session_file, 'r') as f: return json.load(f)
        except Exception: return []
 
    def get_last_session(self):
        sessions = self._load_sessions()
        return sessions[-1] if sessions else None
 
 
# ═══════════════════════════════════════════════════════════════
#  LOW STOCK WARNING DIALOG
# ═══════════════════════════════════════════════════════════════
def show_low_stock_warning(parent, low_stock_items):
    if not low_stock_items:
        return
    win = tk.Toplevel(parent)
    win.title("⚠ Low Stock Warning")
    win.resizable(False, False)
    win.configure(bg="#ffffff")
    W, H = 480, min(120 + len(low_stock_items) * 28 + 100, 520)
    win.geometry(f"{W}x{H}")
    win.update_idletasks()
    x = (win.winfo_screenwidth()  - W) // 2
    y = (win.winfo_screenheight() - H) // 2
    win.geometry(f"{W}x{H}+{x}+{y}")
    win.lift(); win.focus_force()
    win.after(50, win.grab_set)
    hdr = tk.Frame(win, bg="#E65100", pady=14)
    hdr.pack(fill="x")
    tk.Label(hdr, text="⚠  Low Stock Alert",
             font=("Segoe UI", 14, "bold"), bg="#E65100", fg="#ffffff").pack()
    tk.Label(hdr, text=f"The following items are below {LOW_STOCK_THRESHOLD} units.",
             font=("Segoe UI", 9), bg="#E65100", fg="#FFE0B2").pack(pady=(2, 0))
    list_frame = tk.Frame(win, bg="#ffffff")
    list_frame.pack(fill="both", expand=True, padx=20, pady=12)
    scrollbar = tk.Scrollbar(list_frame)
    scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
    listbox = tk.Listbox(list_frame, font=("Consolas", 11), bg="#FFF8E1",
                         fg="#212121", selectbackground="#FFE0B2",
                         yscrollcommand=scrollbar.set, bd=1, relief="solid",
                         highlightthickness=0)
    listbox.pack(fill="both", expand=True)
    scrollbar.config(command=listbox.yview)
    for name, stock in sorted(low_stock_items, key=lambda x: x[1]):
        status = f"{stock} left"
        icon = '⛔' if stock == 0 else '⚠'
        listbox.insert(tk.END, f"  {icon}  {name:<35}  {status}")
    for i, (name, stock) in enumerate(sorted(low_stock_items, key=lambda x: x[1])):
        if stock == 0:
            listbox.itemconfig(i, bg="#FFCDD2", fg="#B71C1C")
        elif stock <= 5:
            listbox.itemconfig(i, bg="#FFE0B2", fg="#BF360C")
    foot = tk.Frame(win, bg="#F5F5F5")
    foot.pack(fill="x", pady=(0, 0))
    tk.Label(foot, text=f"Total items low on stock: {len(low_stock_items)}",
             font=("Segoe UI", 9), bg="#F5F5F5", fg="#757575").pack(side=tk.LEFT, padx=16, pady=10)
    tk.Button(foot, text="OK", command=win.destroy,
              bg="#1565C0", fg="#ffffff", font=("Segoe UI", 10, "bold"),
              bd=0, padx=30, pady=6, cursor="hand2", relief="flat").pack(side=tk.RIGHT, padx=16, pady=8)
    win.wait_window()
 
 
# ═══════════════════════════════════════════════════════════════
#  SPLASH
# ═══════════════════════════════════════════════════════════════
def show_splash():
    _ensure_hidden_dir()
    initialize_hidden_storage()
    tracker = SessionTracker()
    splash  = tk.Tk()
    splash.overrideredirect(True)
    sw = splash.winfo_screenwidth()
    sh = splash.winfo_screenheight()
    splash.geometry(f"{sw}x{sh}+0+0")
    splash.configure(bg="#2C3E50")
    frame = tk.Frame(splash, bg="#2C3E50")
    frame.place(relx=0.5, rely=0.5, anchor="center")
    tk.Label(frame, text="Bill Soft", font=("Yu Gothic UI semibold", 180, "bold"),
             fg="#1ABC9C", bg="#2C3E50").pack(pady=10)
    tk.Label(frame, text="Ver 2.0", font=("Yu Gothic UI semibold", 80, "bold"),
             fg="#1ABC9C", bg="#2C3E50").pack(pady=12)
    loading_lbl = tk.Label(frame, text="Loading...", font=("Arial", 24), fg="white", bg="#2C3E50")
    loading_lbl.pack(pady=10)
    style = ttk.Style()
    style.theme_use('clam')
    style.configure("custom.Horizontal.TProgressbar", troughcolor="#34495E",
                    bordercolor="#34495E", background="#1ABC9C", thickness=30)
    progress = ttk.Progressbar(frame, style="custom.Horizontal.TProgressbar",
                               orient='horizontal', length=sw // 2, mode='determinate')
    progress.pack(pady=20)
    pct_lbl = tk.Label(frame, text="0%", font=("Arial", 24), fg="white", bg="#2C3E50")
    pct_lbl.pack()
    for i in range(101):
        progress['value'] = i
        pct_lbl.config(text=f"{i}%")
        r = int(44 + (26 - 44) * i / 100)
        g = int(62 + (188 - 62) * i / 100)
        b = int(80 + (156 - 80) * i / 100)
        color = f"#{r:02x}{g:02x}{b:02x}"
        for w in [splash, frame, loading_lbl, pct_lbl]:
            w.configure(bg=color)
        for w in frame.winfo_children():
            try: w.configure(bg=color)
            except Exception: pass
        splash.update()
        time.sleep(0.02)
    splash.destroy()
    LoginWindow()
 
 
# ═══════════════════════════════════════════════════════════════
#  DATABASE MANAGER
# ═══════════════════════════════════════════════════════════════
class DatabaseManager:
    def __init__(self, db_name=None):
        if db_name is None:
            db_name = DB_FILE
        _ensure_hidden_dir()
        _unhide_file(db_name)
        self.conn = sqlite3.connect(db_name)
        self.create_tables()
        self.last_receipt_table()
 
    def create_tables(self):
        c = self.conn.cursor()
        c.execute("""CREATE TABLE IF NOT EXISTS inventory (
            id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT UNIQUE,
            price REAL, stock INTEGER, barcode TEXT UNIQUE);""")
        c.execute("""CREATE TABLE IF NOT EXISTS sales (
            id INTEGER PRIMARY KEY AUTOINCREMENT, item_name TEXT,
            quantity INTEGER, price REAL, total REAL, date_time TEXT,
            billing_type TEXT DEFAULT 'REGULAR',
            discount_pct REAL DEFAULT 0.0,
            item_discount_pct REAL DEFAULT 0.0);""")
        try:
            c.execute("ALTER TABLE sales ADD COLUMN discount_pct REAL DEFAULT 0.0")
        except Exception:
            pass
        try:
            c.execute("ALTER TABLE sales ADD COLUMN item_discount_pct REAL DEFAULT 0.0")
        except Exception:
            pass
        self.conn.commit()
 
    def last_receipt_table(self):
        self.conn.cursor().execute("""CREATE TABLE IF NOT EXISTS last_receipt (
            id INTEGER PRIMARY KEY, cart_data TEXT, total REAL, timestamp TEXT,
            tax_info TEXT);""")
        try:
            self.conn.cursor().execute("ALTER TABLE last_receipt ADD COLUMN tax_info TEXT")
        except Exception:
            pass
        self.conn.commit()
 
    def add_inventory_item(self, name, price, stock, barcode):
        self.conn.cursor().execute(
            "INSERT INTO inventory (name, price, stock, barcode) VALUES (?, ?, ?, ?)",
            (name, price, stock, barcode))
        self.conn.commit()
 
    def update_inventory_item(self, name, price, stock):
        self.conn.cursor().execute(
            "UPDATE inventory SET price=?, stock=? WHERE name=?", (price, stock, name))
        self.conn.commit()
 
    def delete_inventory_item(self, name):
        self.conn.cursor().execute("DELETE FROM inventory WHERE name=?", (name,))
        self.conn.commit()
 
    def fetch_inventory(self):
        c = self.conn.cursor()
        c.execute("SELECT name, price, stock, barcode FROM inventory")
        return c.fetchall()
 
    def add_sale(self, item_name, quantity, price, billing_type='REGULAR',
                 item_discount_pct=0.0):
        discounted_price = price * (1 - item_discount_pct / 100)
        total = quantity * discounted_price
        dt    = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        self.conn.cursor().execute(
            "INSERT INTO sales (item_name, quantity, price, total, date_time, billing_type, "
            "item_discount_pct) VALUES (?, ?, ?, ?, ?, ?, ?)",
            (item_name, quantity, price, total, dt, billing_type, item_discount_pct))
        self.conn.commit()
        try:
            append_sale_to_excel(item_name, quantity, price, total, billing_type)
        except Exception as e:
            print(f"[ExcelDB] sales append error: {e}")
 
    def update_stock(self, item_name, new_stock):
        self.conn.cursor().execute(
            "UPDATE inventory SET stock=? WHERE name=?", (new_stock, item_name))
        self.conn.commit()
 
    def save_last_receipt(self, cart_data, total, tax_info=None):
        c         = self.conn.cursor()
        timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        c.execute("DELETE FROM last_receipt")
        c.execute("INSERT INTO last_receipt (id, cart_data, total, timestamp, tax_info) VALUES (1, ?, ?, ?, ?)",
                  (json.dumps(cart_data), total, timestamp, json.dumps(tax_info or {})))
        self.conn.commit()
 
    def get_last_receipt(self):
        c = self.conn.cursor()
        c.execute("SELECT cart_data, total, timestamp, tax_info FROM last_receipt WHERE id=1")
        row = c.fetchone()
        if row:
            tax_info = {}
            try:
                tax_info = json.loads(row[3]) if row[3] else {}
            except Exception:
                pass
            return json.loads(row[0]), row[1], row[2], tax_info
        return None, None, None, {}
 
    def backup_database(self):
        if not os.path.exists(DB_FILE):
            messagebox.showerror("Error", "Database file not found!"); return
        path = filedialog.asksaveasfilename(
            defaultextension=".db", filetypes=[("Database Backup", "*.db")],
            title="Save Backup As")
        if not path: return
        try:
            _unhide_file(DB_FILE)
            shutil.copy(DB_FILE, path)
            messagebox.showinfo("Backup Successful", f"Backup saved:\n{path}")
        except Exception as e:
            messagebox.showerror("Backup Failed", str(e))
 
    def restore_database(self, on_success=None):
        path = filedialog.askopenfilename(
            filetypes=[("Database Backup", "*.db")], title="Select Backup File")
        if not path: return
        if not messagebox.askyesno("Confirm Restore",
                                "Restoring will OVERWRITE current data.\n\nContinue?"):
            return
        try:
            try:
                self.conn.close()
            except Exception:
                pass
            _ensure_hidden_dir()
            _unhide_file(DB_FILE)
            shutil.copy(path, DB_FILE)
            _set_hidden(DB_FILE)
            _unhide_file(DB_FILE)
            self.conn = sqlite3.connect(DB_FILE)
            self.create_tables()
            self.last_receipt_table()
        except Exception as e:
            messagebox.showerror("Restore Failed", f"Could not restore database:\n{e}")
            try:
                _unhide_file(DB_FILE)
                self.conn = sqlite3.connect(DB_FILE)
                self.create_tables()
                self.last_receipt_table()
            except Exception:
                pass
            return
        messagebox.showinfo("Restore Successful",
                            "Database restored successfully. Inventory has been reloaded.")
        if on_success:
            on_success()
 
 
# ═══════════════════════════════════════════════════════════════
#  AUTH DB
# ═══════════════════════════════════════════════════════════════
class AuthDB:
    def __init__(self, db_name=None):
        if db_name is None:
            db_name = AUTH_DB_FILE
        _ensure_hidden_dir()
        _unhide_file(db_name)
        self.conn = sqlite3.connect(db_name)
        self.conn.cursor().execute("""CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT UNIQUE, password TEXT)""")
        self.conn.commit()
 
    def hash_password(self, password):
        return hashlib.sha256(password.encode()).hexdigest()
 
    def signup(self, username, password):
        try:
            self.conn.cursor().execute(
                "INSERT INTO users (username, password) VALUES (?, ?)",
                (username, self.hash_password(password)))
            self.conn.commit(); return True
        except sqlite3.IntegrityError:
            return False
 
    def login(self, username, password):
        c = self.conn.cursor()
        c.execute("SELECT * FROM users WHERE username=? AND password=?",
                  (username, self.hash_password(password)))
        return c.fetchone()
 
# ═══════════════════════════════════════════════════════════════
#  UPI PAYMENT MONITOR (ADB - Notification + SMS)
# ═══════════════════════════════════════════════════════════════
import re
import subprocess
import threading

class UPISMSMonitor:
    def __init__(self, on_payment_detected):
        self.on_payment_detected = on_payment_detected
        self._running    = False
        self._thread     = None
        self._last_seen  = set()
        self._last_notif = set()

    def start(self):
        self._running = True
        self._thread  = threading.Thread(target=self._monitor_loop, daemon=True)
        self._thread.start()

    def stop(self):
        self._running = False

    def _get_adb_path(self):
        import shutil
        adb = shutil.which("adb")
        if adb:
            return adb
        local = os.path.join(_get_app_base_path(), "adb.exe")
        if os.path.exists(local):
            return local
        return None

    def _monitor_loop(self):
        adb = self._get_adb_path()
        if not adb:
            print("[UPI] adb not found. USB monitoring disabled.")
            return
        print("[UPI] ADB monitor started.")

        # Enable notification listener via ADB once
        self._enable_notification_access(adb)

        while self._running:
            try:
                # Method 1: Read GPay notifications
                amount = self._check_notifications(adb)
                if amount is not None:
                    self.on_payment_detected(amount)
                    time.sleep(5); continue

                # Method 2: Fallback — read SMS
                amount = self._check_sms(adb)
                if amount is not None:
                    self.on_payment_detected(amount)

            except Exception as e:
                print(f"[UPI] Monitor error: {e}")
            time.sleep(3)

    def _enable_notification_access(self, adb):
        try:
            # Dump notification via logcat — no special permission needed
            subprocess.run(
                [adb, "shell", "logcat", "-c"],
                capture_output=True, timeout=5)
        except Exception:
            pass

    def _check_notifications(self, adb):
        """Read GPay/PhonePe payment notifications via logcat"""
        try:
            result = subprocess.run(
                [adb, "shell", "dumpsys", "notification", "--noredact"],
                capture_output=True, text=True, timeout=10
            )
            if result.returncode != 0:
                return None

            lines = result.stdout.splitlines()
            for i, line in enumerate(lines):
                line_lower = line.lower()

                # GPay notification patterns
                # "You received Rs.500 from John"
                # "₹500 received"
                # "Payment of Rs.500 received"

                if any(keyword in line_lower for keyword in [
                    "you received", "received rs", "payment received",
                    "money received", "₹", "inr", "credited"
                ]):
                    amount = self._parse_notification_amount(line)
                    if amount is not None:
                        # Create unique key to avoid re-triggering
                        key = f"{line.strip()[:50]}"
                        if key not in self._last_notif:
                            self._last_notif.add(key)
                            print(f"[UPI] Notification payment: Rs:{amount}")
                            return amount

            # Also check next few lines for amount context
            for i, line in enumerate(lines):
                line_lower = line.lower()
                if "gpay" in line_lower or "google pay" in line_lower or \
                   "phonepe" in line_lower or "paytm" in line_lower:
                    # Look at surrounding lines for amount
                    context = " ".join(lines[max(0,i-2):min(len(lines),i+5)])
                    amount  = self._parse_notification_amount(context)
                    if amount is not None:
                        key = context.strip()[:50]
                        if key not in self._last_notif:
                            self._last_notif.add(key)
                            return amount

        except Exception as e:
            print(f"[UPI] Notification check error: {e}")
        return None

    def _check_sms(self, adb):
        """Fallback: Read SMS inbox for credit messages"""
        try:
            result = subprocess.run(
                [adb, "shell", "content", "query",
                 "--uri", "content://sms/inbox",
                 "--projection", "_id:address:body:date"],
                capture_output=True, text=True, timeout=10
            )
            if result.returncode != 0:
                return None

            for line in result.stdout.splitlines():
                id_match   = re.search(r'_id=(\d+)',  line)
                body_match = re.search(r'body=(.*?)(?:,\s*date=|$)', line)
                if not id_match or not body_match:
                    continue
                sms_id = id_match.group(1)
                body   = body_match.group(1).strip()
                if sms_id in self._last_seen:
                    continue
                self._last_seen.add(sms_id)
                amount = self._parse_upi_amount(body)
                if amount is not None:
                    print(f"[UPI] SMS payment detected: Rs:{amount}")
                    return amount

        except Exception as e:
            print(f"[UPI] SMS check error: {e}")
        return None

    def _parse_notification_amount(self, text: str):
        """
        Parse amount from GPay notification text.
        Handles:
        - "You received Rs.500 from John"
        - "₹500 received"
        - "Payment of Rs.500 received"
        - "INR 500.00"
        """
        text = text.strip()

        # Pattern: ₹500 or ₹ 500
        match = re.search(r'₹\s*([\d,]+(?:\.\d{1,2})?)', text)
        if match:
            raw = match.group(1).replace(",", "")
            try: return float(raw)
            except ValueError: pass

        # Pattern: Rs.500 or Rs 500
        match = re.search(r'rs[.\s]*([\d,]+(?:\.\d{1,2})?)', text, re.IGNORECASE)
        if match:
            raw = match.group(1).replace(",", "")
            try: return float(raw)
            except ValueError: pass

        # Pattern: INR 500.00
        match = re.search(r'inr\s*([\d,]+(?:\.\d{1,2})?)', text, re.IGNORECASE)
        if match:
            raw = match.group(1).replace(",", "")
            try: return float(raw)
            except ValueError: pass

        return None

    def _parse_upi_amount(self, sms_body: str):
        """
        Parses SBI/UPI credit SMS formats:
        1. "Your A/C XXXX Credited INR 500.00 on ..."
        2. "Dear SBI user, your A/c xxxx-credited by Rs.500 on ..."
        """
        body = sms_body.lower()
        if "credited" not in body:
            return None

        # Format 1: "Credited INR 500.00"
        match = re.search(r'credited\s+inr\s*([\d,]+(?:\.\d{1,2})?)', body)
        if match:
            raw = match.group(1).replace(",", "")
            try: return float(raw)
            except ValueError: pass

        # Format 2: "credited by Rs.500"
        match = re.search(r'credited\s+by\s+rs[.\s]*([\d,]+(?:\.\d{1,2})?)', body)
        if match:
            raw = match.group(1).replace(",", "")
            try: return float(raw)
            except ValueError: pass

        return None
# ═══════════════════════════════════════════════════════════════
#  MAIN APP
# ═══════════════════════════════════════════════════════════════
class ClothingShopApp:
    def __init__(self, root):
        self.root = root
        self.root.title("BILLSOFT")
        self.root.state('zoomed')
        self.root.overrideredirect(True)
        self.db              = DatabaseManager()
        self.session_tracker = SessionTracker()
        self._excel_info_lbl = None
 
        self.tax_cfg = load_tax_config()
        self.daily_discount = load_daily_discount()
        self._schedule_midnight_reset()
 
        self.root.protocol("WM_DELETE_WINDOW", self.on_closing)
        self.root.bind("<Control-Shift-R>", lambda e: show_renewal_dialog(self.root))
 
        self.inventory = {}
        try:
            for name, price, stock, barcode in self.db.fetch_inventory():
                self.inventory[name] = {"price": price, "stock": stock, "barcode": barcode}
        except Exception as e:
            messagebox.showerror("Database Error", f"Failed to load inventory: {e}")
 
        try:
            save_inventory_excel(self.inventory)
        except Exception as e:
            print(f"[ExcelDB] startup inventory sync error: {e}")
 
        self.cart        = []
        self.manual_qty  = tk.IntVar(value=1)
        self.create_navigation()
        self.create_shop_page()
        self.create_inventory_page()
        self.show_frame("shop")
        self.last_report_rows = []
        self.last_report_date = ""
 
        self.root.after(800, self._check_low_stock_on_startup)
 
    def _get_low_stock_items(self):
        return [
            (name, data["stock"])
            for name, data in self.inventory.items()
            if data["stock"] < LOW_STOCK_THRESHOLD
        ]
 
    def _check_low_stock_on_startup(self):
        low = self._get_low_stock_items()
        if low:
            show_low_stock_warning(self.root, low)
 
    def get_company_name(self) -> str:
        cfg  = self.get_printing_config()
        name = cfg.get("company_name", "").strip()
        return name if name else "COMPANY NAME"
 
    def _compute_cart_totals(self, cart):
        subtotal = 0.0
        for entry in cart:
            item_disc = entry.get("item_discount_pct", 0.0)
            price_after_item_disc = entry["price"] * (1 - item_disc / 100)
            subtotal += entry["qty"] * price_after_item_disc
        subtotal = round(subtotal, 2)
 
        dd = self.daily_discount
        disc_type  = dd.get("type", "none")
        disc_value = dd.get("value", 0.0)
 
        if disc_type == "pct" and disc_value > 0:
            disc_amt   = round(subtotal * disc_value / 100, 2)
            disc_label = f"{disc_value:g}%"
        elif disc_type == "flat" and disc_value > 0:
            disc_amt   = round(min(disc_value, subtotal), 2)
            disc_label = f"Rs:{disc_value:g}"
        else:
            disc_amt   = 0.0
            disc_label = ""
 
        subtotal_after_disc = round(subtotal - disc_amt, 2)
        tax_result = compute_tax(subtotal_after_disc, self.tax_cfg)
 
        return {
            "subtotal":       subtotal,
            "discount_amt":   disc_amt,
            "discount_label": disc_label,
            "taxable_value":  tax_result["taxable_value"],
            "cgst":           tax_result["cgst"],
            "sgst":           tax_result["sgst"],
            "total_gst":      tax_result["total_gst"],
            "service_tax":    tax_result["service_tax"],
            "total_tax":      tax_result["total_tax"],
            "grand_total":    tax_result["grand_total"],
            "inclusive":      tax_result["inclusive"],
        }
 
    def _receipt_tax_lines(self, ti: dict, width: int = 42) -> list:
        lines = []
        gst_rate = self.tax_cfg.get("gst_rate", 0)
        svc_rate = self.tax_cfg.get("service_tax_rate", 0.0)
 
        exclusive_amt = ti.get("taxable_value", ti.get("subtotal", 0.0))
        lines.append(f"{'EXCLUSIVE AMOUNT:':<30} {exclusive_amt:>10.2f}")
 
        if ti.get("discount_label") and ti.get("discount_amt", 0) > 0:
            lines.append(
                f"{'DISCOUNT (' + ti['discount_label'] + '):':<30} -{ti['discount_amt']:>9.2f}"
            )
 
        if self.tax_cfg.get("gst_enabled", False) and gst_rate > 0 and ti.get("total_gst", 0) > 0:
            if self.tax_cfg.get("split_cgst_sgst", True):
                half = gst_rate / 2
                lines.append(f"{'CGST (' + str(half) + '%):':<30} {ti['cgst']:>10.2f}")
                lines.append(f"{'SGST (' + str(half) + '%):':<30} {ti['sgst']:>10.2f}")
            else:
                lines.append(f"{'GST (' + str(gst_rate) + '%):':<30} {ti['total_gst']:>10.2f}")
        else:
            lines.append(f"{'GST (0%):':<30} {'0.00':>10}")
 
        if self.tax_cfg.get("service_tax_enabled", False) and svc_rate > 0 and ti.get("service_tax", 0) > 0:
            lines.append(
                f"{'SERVICE TAX (' + str(svc_rate) + '%):':<30} {ti['service_tax']:>10.2f}"
            )
        else:
            lines.append(f"{'SERVICE TAX (0%):':<30} {'0.00':>10}")
 
        return lines
 
    def format_enhanced_receipt(self, cart, total, receipt_width=42, tax_info=None):
        lines        = []
        company_name = self.get_company_name()
        lines.append("=" * receipt_width)
        lines.append(company_name.center(receipt_width))
        lines.append("=" * receipt_width)
        lines.append(datetime.now().strftime("%Y-%m-%d %H:%M:%S").center(receipt_width))
        lines.append("-" * receipt_width)
        lines.append("")
        lines.append(f"{'ITEM':<20} {'QTY':>4} {'PRICE':>7} {'TOTAL':>8}")
        lines.append("-" * receipt_width)
 
        for entry in cart:
            item_name  = entry['item'][:20]
            qty        = entry['qty']
            price      = entry['price']
            item_disc  = entry.get("item_discount_pct", 0.0)
            disc_price = price * (1 - item_disc / 100)
            item_total = qty * disc_price
            disc_str   = f" (-{item_disc:.0f}%)" if item_disc > 0 else ""
            lines.append(
                f"{item_name:<20} {qty:>4} {disc_price:>7.2f} {item_total:>8.2f}{disc_str}"
            )
        lines.append("-" * receipt_width)
 
        if tax_info and tax_info.get("grand_total") is not None:
            ti = tax_info
        else:
            ti = self._compute_cart_totals(cart)
 
        lines.append("")
        lines.extend(self._receipt_tax_lines(ti, receipt_width))
        lines.append("=" * receipt_width)
        lines.append(f"{'TOTAL:':<30} {ti['grand_total']:>9.2f}")
        lines.append("=" * receipt_width)
        lines.append("")
        # after the TOTAL line and before "Thank you"
        payment_method = tax_info.get("payment_method", "") if tax_info else ""
        if payment_method:
            lines.append(f"{'Paid by: ' + payment_method}".center(receipt_width))
        lines.append("")
        lines.append("Thank you for shopping with us!".center(receipt_width))
        lines.append("Visit us again soon!".center(receipt_width))
        lines.append("")
        lines.append("-" * receipt_width)
        lines.append("")
        return lines
 
    def resource_path(self, relative_path):
        try: base_path = sys._MEIPASS
        except Exception: base_path = os.path.abspath(".")
        return os.path.join(base_path, relative_path)
 
    def _get_scale_factor(self):
        """Returns a scale factor based on screen DPI / resolution."""
        sw = self.root.winfo_screenwidth()
        # Base design was for 1920px wide screens; scale accordingly
        return max(0.7, min(1.4, sw / 1920))
 
    def _rounded_popup(self, width, height, bg_color="#1e1e1e", radius=12,
                       border_color="#FFD700", border_width=2):
        from PIL import Image, ImageDraw, ImageTk
        popup = tk.Toplevel(self.root)
        popup.overrideredirect(True)
        popup.attributes("-transparentcolor", "#010101")
        popup.configure(bg="#010101")
        image = Image.new("RGB", (width, height), "#010101")
        draw  = ImageDraw.Draw(image)
        draw.rounded_rectangle([0, 0, width-1, height-1], radius=radius, fill=border_color)
        draw.rounded_rectangle(
            [border_width, border_width, width-1-border_width, height-1-border_width],
            radius=radius-border_width, fill=bg_color)
        photo = ImageTk.PhotoImage(image)
        canvas_w = tk.Canvas(popup, width=width, height=height,
                             bg="#010101", highlightthickness=0)
        canvas_w.pack(fill="both", expand=True)
        canvas_w.create_image(0, 0, anchor="nw", image=photo)
        canvas_w.image = photo
        def start_drag(event):
            popup._drag_x = event.x; popup._drag_y = event.y
        def do_drag(event):
            dx = event.x - popup._drag_x; dy = event.y - popup._drag_y
            popup.geometry(f"+{popup.winfo_x()+dx}+{popup.winfo_y()+dy}")
        canvas_w.bind("<ButtonPress-1>", start_drag)
        canvas_w.bind("<B1-Motion>",     do_drag)
        frame = tk.Frame(canvas_w, bg=bg_color)
        canvas_w.create_window(width//2, height//2, window=frame,
                               width=width-40, height=height-40)
        x = (popup.winfo_screenwidth()  - width)  // 2
        y = (popup.winfo_screenheight() - height) // 2
        popup.geometry(f"{width}x{height}+{x}+{y}")
        popup.lift(); popup.focus_force(); popup.grab_set()
        def close_popup():
            popup.destroy(); self.root.focus_force(); self.root.lift()
        popup.protocol("WM_DELETE_WINDOW", close_popup)
        return popup, frame, close_popup
 
    def create_navigation(self):
        nav_frame = tk.Frame(self.root, bg="#212121", height=60)
        nav_frame.pack(side=tk.TOP, fill=tk.X)
        nav_frame.pack_propagate(False)
        tk.Label(nav_frame, text="BILL_SOFT", font=("Times New Roman", 25, "bold"),
                 bg="#212121", fg="#00d4ff").pack(side=tk.LEFT, padx=20)
        btn_frame = tk.Frame(nav_frame, bg="#212121")
        btn_frame.pack(side=tk.RIGHT, padx=20)
        self.Daily_sales = tk.Button(btn_frame, text="Daily Sales Report",
                                     command=self.show_sales_report,
                                     bg="#424242", fg="white",
                                     font=("Arial", 11, "bold"), padx=20, pady=10, relief=tk.FLAT)
        self.Daily_sales.pack(side=tk.LEFT, padx=5)
        self.shop_btn = tk.Button(btn_frame, text="Shopping",
                                  command=lambda: self.show_frame("shop"),
                                  bg="#4CAF50", fg="white",
                                  font=("Arial", 11, "bold"), padx=20, pady=10, relief=tk.FLAT)
        self.shop_btn.pack(side=tk.LEFT, padx=5)
        self.inv_btn = tk.Button(btn_frame, text="Inventory",
                                 command=lambda: self.show_frame("inventory"),
                                 bg="#424242", fg="white",
                                 font=("Arial", 11, "bold"), padx=20, pady=10, relief=tk.FLAT)
        self.inv_btn.pack(side=tk.LEFT, padx=5)
        self.Helper = tk.Button(btn_frame, text="\u2753", command=self.open_help_popup,
                                bg="#424242", fg="white",
                                font=("Arial", 11, "bold"), padx=20, pady=10, relief=tk.FLAT)
        self.Helper.pack(side=tk.LEFT, padx=5)
 
        self.tax_btn = tk.Button(btn_frame, text="🧾 Tax/GST",
                                 command=self.open_tax_settings,
                                 bg="#424242", fg="white",
                                 font=("Arial", 11, "bold"), padx=14, pady=10, relief=tk.FLAT)
        self.tax_btn.pack(side=tk.LEFT, padx=5)
 
        self.container = tk.Frame(self.root, bg="#1e1e1e")
        self.container.pack(fill=tk.BOTH, expand=True)
        self.frames = {}
        from PIL import Image, ImageTk
        try:
            settings_img = Image.open(self.resource_path("settings.webp")).resize((30, 30))
            self.settings_icon = ImageTk.PhotoImage(settings_img)
            self.settings_text = ""
        except Exception:
            self.settings_icon = None; self.settings_text = "\u2699"
        tk.Button(btn_frame, image=self.settings_icon, compound="left",
                  text=self.settings_text, command=self.select_printer_gui,
                  bg="#212121", fg="white", font=("Arial", 11, "bold"),
                  padx=10, pady=5, relief=tk.FLAT, cursor="hand2").pack(side=tk.LEFT, padx=5)
        try:
            backup_img = Image.open(self.resource_path("Backup.png")).resize((40, 35))
            self.backup_icon = ImageTk.PhotoImage(backup_img)
            self.backup_text = ""
        except Exception:
            self.backup_icon = None; self.backup_text = "\U0001f4e6"
        tk.Button(btn_frame, image=self.backup_icon, text=self.backup_text,
                  font=("Arial", 16), bg="#2C2F33", fg="white", bd=0,
                  cursor="hand2", command=self.open_backup_popup).pack(side=tk.LEFT, padx=10)
        self.exitbutton = tk.Button(btn_frame, text="EXIT", command=self.on_closing,
                                    bg="#B50B0B", fg="white",
                                    font=("Arial", 11, "bold"), padx=20, pady=10, relief=tk.FLAT)
        self.exitbutton.pack(side=tk.RIGHT, padx=5)
 
    # ══════════════════════════════════════════════════════
    # DAILY DISCOUNT
    # ══════════════════════════════════════════════════════
    def _refresh_discount_entries(self):
        dd = self.daily_discount
        self.disc_flat_entry.delete(0, tk.END)
        self.disc_pct_entry.delete(0, tk.END)
        if dd.get("type") == "flat" and dd.get("value", 0) > 0:
            self.disc_flat_entry.insert(0, str(dd["value"]))
        elif dd.get("type") == "pct" and dd.get("value", 0) > 0:
            self.disc_pct_entry.insert(0, str(dd["value"]))
 
    def _set_daily_discount(self, event=None):
        flat_raw = self.disc_flat_entry.get().strip()
        pct_raw  = self.disc_pct_entry.get().strip()
        if flat_raw:
            try:
                val = float(flat_raw)
                if val < 0:
                    messagebox.showwarning("Invalid", "Flat discount cannot be negative."); return
                self.daily_discount = {"type": "flat", "value": val, "date": ""}
                save_daily_discount(self.daily_discount)
                self.disc_pct_entry.delete(0, tk.END)
                self.update_cart_display(); return
            except ValueError:
                messagebox.showwarning("Invalid", "Enter a valid ₹ amount."); return
        if pct_raw:
            try:
                val = float(pct_raw)
                if val < 0 or val > 100:
                    messagebox.showwarning("Invalid", "Percentage must be 0–100."); return
                self.daily_discount = {"type": "pct", "value": val, "date": ""}
                save_daily_discount(self.daily_discount)
                self.disc_flat_entry.delete(0, tk.END)
                self.update_cart_display(); return
            except ValueError:
                messagebox.showwarning("Invalid", "Enter a valid % value."); return
        self._clear_daily_discount()
 
    def _clear_daily_discount(self):
        self.daily_discount = {"type": "none", "value": 0.0, "date": ""}
        save_daily_discount(self.daily_discount)
        self.disc_flat_entry.delete(0, tk.END)
        self.disc_pct_entry.delete(0, tk.END)
        self.update_cart_display()
 
    def _schedule_midnight_reset(self):
        now = datetime.now()
        midnight = (now + timedelta(days=1)).replace(
            hour=0, minute=0, second=0, microsecond=0)
        ms_until_midnight = int((midnight - now).total_seconds() * 1000)
        def _do_reset():
            self.daily_discount = {"type": "none", "value": 0.0, "date": ""}
            save_daily_discount(self.daily_discount)
            self._refresh_discount_entries()
            self.update_cart_display()
            self._schedule_midnight_reset()
        self.root.after(ms_until_midnight, _do_reset)
 
    def open_overall_discount_popup(self):
        pass
 
    def _apply_discount_from_entry(self, event=None):
        pass
 
    # ══════════════════════════════════════════════════════
    # TAX / GST + SERVICE TAX SETTINGS DIALOG
    # ══════════════════════════════════════════════════════
    def open_tax_settings(self):
        popup, frame, close_popup = self._rounded_popup(500, 600, bg_color="#1e1e1e",
                                                         border_color="#E65100")
        tk.Label(frame, text="🧾 Tax & GST Settings",
                 font=("Arial", 14, "bold"), bg="#1e1e1e", fg="#FF8A65").pack(pady=(12, 4))
        tk.Frame(frame, bg="#E65100", height=1).pack(fill="x", padx=20, pady=(0, 10))
 
        cfg = load_tax_config()
 
        gst_enabled_var    = tk.BooleanVar(value=cfg.get("gst_enabled", True))
        split_var          = tk.BooleanVar(value=cfg.get("split_cgst_sgst", True))
        inclusive_var      = tk.BooleanVar(value=cfg.get("tax_inclusive", False))
        gst_rate_var       = tk.DoubleVar(value=cfg.get("gst_rate", 18.0))
        svc_enabled_var    = tk.BooleanVar(value=cfg.get("service_tax_enabled", False))
        svc_rate_var       = tk.DoubleVar(value=cfg.get("service_tax_rate", 0.0))
 
        gst_row = tk.Frame(frame, bg="#1e1e1e"); gst_row.pack(fill="x", padx=24, pady=4)
        tk.Checkbutton(gst_row, text="Enable GST on bills", variable=gst_enabled_var,
                       bg="#1e1e1e", fg="white", selectcolor="#E65100",
                       activebackground="#1e1e1e", activeforeground="white",
                       font=("Arial", 11)).pack(anchor="w")
 
        rate_row = tk.Frame(frame, bg="#1e1e1e"); rate_row.pack(fill="x", padx=24, pady=6)
        tk.Label(rate_row, text="GST Rate (%):", font=("Arial", 11), bg="#1e1e1e",
                 fg="#FF8A65", width=18, anchor="w").pack(side="left")
        tk.Entry(rate_row, textvariable=gst_rate_var, width=8,
                 font=("Arial", 11), bg="#2b2b2b", fg="white",
                 insertbackground="white").pack(side="left", padx=2)
 
        split_row = tk.Frame(frame, bg="#1e1e1e"); split_row.pack(fill="x", padx=24, pady=4)
        tk.Checkbutton(split_row, text="Show CGST + SGST split on receipt",
                       variable=split_var, bg="#1e1e1e", fg="white",
                       selectcolor="#E65100", activebackground="#1e1e1e",
                       activeforeground="white", font=("Arial", 11)).pack(anchor="w")
 
        incl_row = tk.Frame(frame, bg="#1e1e1e"); incl_row.pack(fill="x", padx=24, pady=4)
        tk.Checkbutton(incl_row, text="Prices are tax-inclusive (extract GST from price)",
                       variable=inclusive_var, bg="#1e1e1e", fg="white",
                       selectcolor="#E65100", activebackground="#1e1e1e",
                       activeforeground="white", font=("Arial", 11)).pack(anchor="w")
 
        tk.Frame(frame, bg="#555", height=1).pack(fill="x", padx=24, pady=(10, 6))
        svc_hdr = tk.Frame(frame, bg="#1e1e1e"); svc_hdr.pack(fill="x", padx=24, pady=2)
        tk.Checkbutton(svc_hdr, text="Enable Service Tax on bills", variable=svc_enabled_var,
                       bg="#1e1e1e", fg="white", selectcolor="#E65100",
                       activebackground="#1e1e1e", activeforeground="white",
                       font=("Arial", 11)).pack(anchor="w")
 
        svc_rate_row = tk.Frame(frame, bg="#1e1e1e"); svc_rate_row.pack(fill="x", padx=24, pady=6)
        tk.Label(svc_rate_row, text="Service Tax Rate (%):", font=("Arial", 11), bg="#1e1e1e",
                 fg="#FF8A65", width=18, anchor="w").pack(side="left")
        tk.Entry(svc_rate_row, textvariable=svc_rate_var, width=8,
                 font=("Arial", 11), bg="#2b2b2b", fg="white",
                 insertbackground="white").pack(side="left", padx=2)
 
        preview_frame = tk.LabelFrame(frame, text="  Preview (on Rs:1000 item)  ",
                                      font=("Arial", 9, "bold"),
                                      bg="#1e1e1e", fg="#FF8A65", padx=12, pady=8)
        preview_frame.pack(fill="x", padx=24, pady=(10, 6))
        preview_lbl = tk.Label(preview_frame, text="", font=("Courier", 10),
                               bg="#1e1e1e", fg="#e0e0e0", justify="left")
        preview_lbl.pack(anchor="w")
 
        def update_preview(*_):
            test_cfg = {
                "gst_enabled":         gst_enabled_var.get(),
                "gst_rate":            gst_rate_var.get(),
                "split_cgst_sgst":     split_var.get(),
                "tax_inclusive":       inclusive_var.get(),
                "service_tax_enabled": svc_enabled_var.get(),
                "service_tax_rate":    svc_rate_var.get(),
            }
            t    = compute_tax(1000.0, test_cfg)
            rate = test_cfg["gst_rate"]
            half = rate / 2
            svc  = test_cfg["service_tax_rate"]
 
            lines = [f"  EXCLUSIVE AMOUNT:   Rs:{t['taxable_value']:.2f}"]
 
            if test_cfg["gst_enabled"] and rate > 0 and t["total_gst"] > 0:
                if test_cfg["split_cgst_sgst"]:
                    lines.append(f"  CGST({half}%):          Rs:{t['cgst']:.2f}")
                    lines.append(f"  SGST({half}%):          Rs:{t['sgst']:.2f}")
                else:
                    lines.append(f"  GST({rate}%):           Rs:{t['total_gst']:.2f}")
            else:
                lines.append(f"  GST (0%):           Rs:0.00")
 
            if test_cfg["service_tax_enabled"] and svc > 0 and t["service_tax"] > 0:
                lines.append(f"  SERVICE TAX({svc}%):  Rs:{t['service_tax']:.2f}")
            else:
                lines.append(f"  SERVICE TAX (0%):   Rs:0.00")
 
            lines.append(f"  ─────────────────────────────")
            lines.append(f"  TOTAL:              Rs:{t['grand_total']:.2f}")
            preview_lbl.config(text="\n".join(lines))
 
        for v in [gst_enabled_var, split_var, inclusive_var, svc_enabled_var]:
            v.trace("w", update_preview)
        gst_rate_var.trace("w", update_preview)
        svc_rate_var.trace("w", update_preview)
        update_preview()
 
        def save_tax():
            new_cfg = {
                "gst_enabled":         gst_enabled_var.get(),
                "gst_rate":            gst_rate_var.get(),
                "split_cgst_sgst":     split_var.get(),
                "tax_inclusive":       inclusive_var.get(),
                "service_tax_enabled": svc_enabled_var.get(),
                "service_tax_rate":    svc_rate_var.get(),
            }
            try:
                save_tax_config(new_cfg)
                self.tax_cfg = new_cfg
                messagebox.showinfo("Saved", "Tax settings saved successfully!", parent=popup)
                self.update_cart_display()
                close_popup()
            except Exception as e:
                messagebox.showerror("Error", str(e), parent=popup)
 
        btn_row = tk.Frame(frame, bg="#1e1e1e"); btn_row.pack(fill="x", padx=24, pady=(6, 0))
        tk.Button(btn_row, text="Save Settings", command=save_tax,
                  bg="#E65100", fg="white", font=("Arial", 12, "bold"),
                  pady=9, cursor="hand2").pack(side="left", expand=True, fill="x", padx=(0, 6))
        tk.Button(btn_row, text="Cancel", command=close_popup,
                  bg="#555", fg="white", font=("Arial", 12, "bold"),
                  pady=9, cursor="hand2").pack(side="left", expand=True, fill="x")
 
    def show_frame(self, page_name):
        self.frames[page_name].tkraise()
        if page_name == "shop":
            self.shop_btn.config(bg="#4CAF50"); self.inv_btn.config(bg="#555555")
            self.update_cart_display(); self.item_entry.focus_set()
        else:
            self.shop_btn.config(bg="#555555"); self.inv_btn.config(bg="#4CAF50")
            self.update_inventory_display()
 
    def open_backup_popup(self):
        popup, frame, close_popup = self._rounded_popup(420, 390, bg_color="#1e1e1e",
                                                         border_color="#4CAF50")
        tk.Label(frame, text="Backup & Restore", font=("Arial", 14, "bold"),
                bg="#1e1e1e", fg="white").pack(pady=(15, 5))
        tk.Frame(frame, bg="#4CAF50", height=1).pack(fill=tk.X, padx=20, pady=(0, 10))
        note_frame = tk.Frame(frame, bg="#2a2a00", bd=0)
        note_frame.pack(fill=tk.X, padx=20, pady=(0, 12))
        tk.Label(note_frame, text="\u26a0  Important", font=("Arial", 10, "bold"),
                 bg="#2a2a00", fg="#FFD700").pack(anchor="w", padx=10, pady=(8, 2))
        tk.Label(note_frame,
                 text="• Always backup before making any changes.\n"
                      "• Restore will overwrite all current data.\n"
                      "• Keep your backup file in a safe location.",
                 font=("Arial", 9), bg="#2a2a00", fg="#cccccc",
                 justify="left").pack(anchor="w", padx=10, pady=(0, 8))
        def backup_w():
            try: self.db.backup_database(); self.session_tracker.track_function("backup_database", success=True)
            except Exception as e: self.session_tracker.track_function("backup_database", success=False, error_msg=str(e))
        def restore_w():
            try:
                self.db.restore_database(on_success=self.reload_inventory_from_db)
                self.session_tracker.track_function("restore_database", success=True)
            except Exception as e:
                self.session_tracker.track_function("restore_database", success=False, error_msg=str(e))
        tk.Button(frame, text="\u2b06  Backup Database", font=("Arial", 11, "bold"),
                  bg="#4CAF50", fg="white", pady=10, command=backup_w).pack(fill=tk.X, padx=20, pady=5)
        tk.Button(frame, text="\u2b07  Restore Database", font=("Arial", 11, "bold"),
                  bg="#F44336", fg="white", pady=10, command=restore_w).pack(fill=tk.X, padx=20, pady=5)
        tk.Frame(frame, bg="#333333", height=1).pack(fill=tk.X, padx=20, pady=(10, 5))
        tk.Button(frame, text="Close", font=("Arial", 11, "bold"),
                  bg="#555555", fg="white", pady=8, command=close_popup).pack(fill=tk.X, padx=20, pady=(0, 10))
 
    def reload_inventory_from_db(self):
        self.inventory.clear()
        try:
            for name, price, stock, barcode in self.db.fetch_inventory():
                self.inventory[name] = {"price": price, "stock": stock, "barcode": barcode}
            save_inventory_excel(self.inventory)
            self.update_inventory_display()
            self.update_cart_display()
            messagebox.showinfo("Reloaded", "Inventory reloaded from restored database.")
        except Exception as e:
            messagebox.showerror("Reload Error", f"Failed to reload inventory: {e}")
 
    def open_help_popup(self):
        popup, frame, close_popup = self._rounded_popup(560, 700, bg_color="#1e1e1e",
                                                         border_color="#2196F3")
        title_frame = tk.Frame(frame, bg="#2196F3", height=55)
        title_frame.pack(fill=tk.X); title_frame.pack_propagate(False)
        tk.Label(title_frame, text="\u2753  BillSoft Help",
                 font=("Arial", 15, "bold"), bg="#2196F3", fg="white").pack(pady=12)
        tips_label_frame = tk.Frame(frame, bg="#001a33")
        tips_label_frame.pack(fill=tk.X, padx=15, pady=(10, 0))
        tk.Label(tips_label_frame, text="\u2139  Quick Tips",
                 font=("Arial", 10, "bold"), bg="#001a33", fg="#2196F3").pack(anchor="w", padx=10, pady=(8, 2))
        tips_scroll_frame = tk.Frame(frame, bg="#001a33")
        tips_scroll_frame.pack(fill=tk.BOTH, expand=True, padx=15, pady=(0, 5))
        tips_scrollbar = tk.Scrollbar(tips_scroll_frame, bg="#001a33")
        tips_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        tips_widget = tk.Text(tips_scroll_frame, wrap=tk.WORD, yscrollcommand=tips_scrollbar.set,
                              font=("Arial", 10), bg="#001a33", fg="#cccccc",
                              relief="flat", cursor="arrow", state=tk.NORMAL,
                              insertbackground="#001a33", height=14)
        tips_widget.pack(fill=tk.BOTH, expand=True, padx=(10, 0), pady=(0, 8))
        tips_scrollbar.config(command=tips_widget.yview)
        tips_text = (
            "BASIC BILLING\n"
            "  \u2022 Stock Billing: Use for items already added to stock\n"
            "  \u2022 Fast Billing: Use ONLY for non-stock/manual items\n\n"
            "DISCOUNTS\n"
            "  \u2022 Item discount: Set per item when adding to cart\n"
            "  \u2022 Cart discount: Enter % or ₹ in the Cart Discount field\n\n"
            "GST / TAX / SERVICE TAX\n"
            "  \u2022 Configure GST & Service Tax via '🧾 Tax/GST' button\n"
            "  \u2022 CGST + SGST split shown on receipt when enabled\n"
            "  \u2022 Service Tax shown separately on receipt\n\n"
            "BILL CREATION\n"
            "  \u2022 Add items, check quantity, then click BILL\n"
            "  \u2022 Use Remove Selected Item to fix mistakes\n\n"
            "DAILY SALES REPORT\n"
            "  \u2022 Select a date and click Generate Report\n"
            "  \u2022 Save as PDF to keep a printed record\n\n"
            "EXCEL DATABASES (Auto-saved)\n"
            "  \u2022 inventory_data.xlsx \u2014 updates on every stock change\n"
            "  \u2022 sales_report.xlsx  \u2014 one sheet per month, grouped by date\n\n"
            "PRINTER SETTINGS\n"
            "  \u2022 Always select the correct printer before billing\n\n"
            "BACKUP DATABASE\n"
            "  \u2022 Backup regularly to avoid data loss\n\n"
            f"LOW STOCK ALERT\n"
            f"  \u2022 Items below {LOW_STOCK_THRESHOLD} units trigger a warning on login & exit\n"
        )
        tips_widget.insert(tk.END, tips_text)
        tips_widget.config(state=tk.DISABLED)
        contact_frame = tk.LabelFrame(frame, text="Developer Contact",
                                      font=("Arial", 10, "bold"), padx=10, pady=6,
                                      bg="#1e1e1e", fg="#FFD700")
        contact_frame.pack(fill=tk.X, padx=15, pady=5)
        tk.Label(contact_frame, text="Developer: krisc_soft  Pvt Ltd",
                 font=("Arial", 10), bg="#1e1e1e", fg="white").pack(anchor="w")
        tk.Label(contact_frame, text="Phone \U0001f4de: (+91)  75 98 70 90 83",
                 font=("Arial", 10), bg="#1e1e1e", fg="white").pack(anchor="w")
        tk.Label(contact_frame, text="Whatsapp \U0001f7e2: (+91)  75 98 70 90 83",
                 font=("Arial", 10), bg="#1e1e1e", fg="white").pack(anchor="w")
        tk.Frame(frame, bg="#333333", height=1).pack(fill=tk.X, padx=15, pady=(8, 5))
        btn_row = tk.Frame(frame, bg="#1e1e1e")
        btn_row.pack(fill=tk.X, padx=15, pady=(0, 10))
        tk.Button(btn_row, text="Close", font=("Arial", 11, "bold"), pady=8,
                  bg="#f44336", fg="white", cursor="hand2",
                  command=close_popup).pack(side=tk.LEFT, expand=True, fill=tk.X)
 
    def show_sales_report(self):
        self.Daily_sales.config(bg="#4CAF50")
        popup, frame, close_popup = self._rounded_popup(520, 520, bg_color="#1e1e1e",
                                                        border_color="#FF9800")
        tk.Label(frame, text="Select Date:", font=("Arial", 12, "bold"),
                bg="#1e1e1e", fg="#FF9800").pack(pady=10)
        date_var  = tk.StringVar()
        date_entry = DateEntry(frame, textvariable=date_var, date_pattern='yyyy-mm-dd',
                            font=("Arial", 12), width=15)
        date_entry.pack(pady=5)
        date_entry.focus_set()
        btn_frame_top = tk.Frame(frame, bg="#1e1e1e")
        btn_frame_top.pack(pady=5)
        tk.Button(btn_frame_top, text="Generate Report", command=lambda: generate_report(),
                bg="#4CAF50", fg="white", font=("Arial", 11, "bold"),
                padx=10, pady=5).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame_top, text="Save as PDF",
                command=lambda: self.save_sales_report_pdf(self.last_report_date, self.last_report_rows),
                bg="#FF9800", fg="white", font=("Arial", 11, "bold"),
                padx=10, pady=5).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame_top, text="Close", command=close_popup,
                bg="#f44336", fg="white", font=("Arial", 11, "bold"),
                padx=10, pady=5).pack(side=tk.LEFT, padx=5)
        report_box = tk.Text(frame, width=62, height=12, bg="#2b2b2b", fg="white",
                            font=("Courier", 9), relief="flat", insertbackground="white")
        report_box.pack(pady=4, fill=tk.BOTH, expand=True)

        def generate_report():
            try:
                date_str = date_var.get().strip()
                if not date_str:
                    messagebox.showwarning("Input Required", "Please select a date!"); return
                cursor = self.db.conn.cursor()
                cursor.execute(
                    "SELECT item_name, quantity, price, total, date_time, billing_type "
                    "FROM sales WHERE date(date_time) = ? ORDER BY item_name",
                    (date_str,))
                rows = cursor.fetchall()
                report_box.delete("1.0", tk.END)
                
                # Group items by name and billing type (aggregate quantities)
                from collections import defaultdict
                item_summary = defaultdict(lambda: {"qty": 0, "total": 0.0, "price": 0.0, "type": "REGULAR"})
                
                regular_total = 0.0
                fast_total = 0.0
                
                for item_name, quantity, price, total, dt, billing_type in rows:
                    key = (item_name, billing_type)
                    item_summary[key]["qty"] += quantity
                    item_summary[key]["total"] += total
                    item_summary[key]["price"] = price  # Keep latest price
                    item_summary[key]["type"] = billing_type
                    
                    if billing_type == 'FAST':
                        fast_total += total
                    else:
                        regular_total += total
                
                grand_total = regular_total + fast_total
                ti = compute_tax(grand_total, self.tax_cfg)

                report_box.insert(tk.END, f"{'='*60}\n")
                report_box.insert(tk.END, f"  DAILY SALES REPORT - {date_str}\n")
                report_box.insert(tk.END, f"{'='*60}\n\n")
                
                # Regular Billing Section (grouped)
                regular_items = {k: v for k, v in item_summary.items() if v["type"] == "REGULAR"}
                if regular_items:
                    report_box.insert(tk.END, "  REGULAR BILLING (Stock Items)\n")
                    report_box.insert(tk.END, f"  {'-'*56}\n")
                    report_box.insert(tk.END, f"  {'Item':<30} {'Qty':>6} {'Price':>10} {'Total':>10}\n")
                    report_box.insert(tk.END, f"  {'-'*56}\n")
                    
                    for (name, btype), data in sorted(regular_items.items()):
                        report_box.insert(tk.END, 
                            f"  {name[:30]:<30} {data['qty']:>6} {data['price']:>10.2f} {data['total']:>10.2f}\n")
                    
                    report_box.insert(tk.END, f"  {'-'*56}\n")
                    report_box.insert(tk.END, f"  Regular Subtotal:{'':>31} Rs:{regular_total:>10.2f}\n\n")
                
                # Fast Billing Section (grouped)
                fast_items = {k: v for k, v in item_summary.items() if v["type"] == "FAST"}
                if fast_items:
                    report_box.insert(tk.END, "  FAST BILLING (Manual Entry)\n")
                    report_box.insert(tk.END, f"  {'-'*56}\n")
                    report_box.insert(tk.END, f"  {'Item':<30} {'Qty':>6} {'Price':>10} {'Total':>10}\n")
                    report_box.insert(tk.END, f"  {'-'*56}\n")
                    
                    for (name, btype), data in sorted(fast_items.items()):
                        report_box.insert(tk.END, 
                            f"  {name[:30]:<30} {data['qty']:>6} {data['price']:>10.2f} {data['total']:>10.2f}\n")
                    
                    report_box.insert(tk.END, f"  {'-'*56}\n")
                    report_box.insert(tk.END, f"  Fast Billing Subtotal:{'':>26} Rs:{fast_total:>10.2f}\n\n")

                gst_rate = self.tax_cfg.get("gst_rate", 0)
                svc_rate = self.tax_cfg.get("service_tax_rate", 0.0)

                report_box.insert(tk.END, f"{'='*60}\n")
                report_box.insert(tk.END, f"  SUBTOTAL:{'':>40} Rs:{grand_total:>10.2f}\n")

                if self.tax_cfg.get("gst_enabled") and ti["total_gst"] > 0:
                    if self.tax_cfg.get("split_cgst_sgst"):
                        half = gst_rate / 2
                        report_box.insert(tk.END, f"  CGST({half}%):{'':>38} Rs:{ti['cgst']:>10.2f}\n")
                        report_box.insert(tk.END, f"  SGST({half}%):{'':>38} Rs:{ti['sgst']:>10.2f}\n")
                    else:
                        report_box.insert(tk.END, f"  GST({gst_rate}%):{'':>39} Rs:{ti['total_gst']:>10.2f}\n")
                else:
                    report_box.insert(tk.END, f"  GST (0%):{'':>40} Rs:{'0.00':>10}\n")

                if self.tax_cfg.get("service_tax_enabled") and ti["service_tax"] > 0:
                    report_box.insert(tk.END, f"  SERVICE TAX({svc_rate}%):{'':>31} Rs:{ti['service_tax']:>10.2f}\n")
                else:
                    report_box.insert(tk.END, f"  SERVICE TAX (0%):{'':>34} Rs:{'0.00':>10}\n")

                report_box.insert(tk.END, f"{'='*60}\n")
                report_box.insert(tk.END, f"  TOTAL SALES:{'':>37} Rs:{ti['grand_total']:>10.2f}\n")
                report_box.insert(tk.END, f"{'='*60}\n")
                
                # Summary statistics
                total_items_sold = sum(data["qty"] for data in item_summary.values())
                unique_products = len(item_summary)
                report_box.insert(tk.END, f"\n  Total Items Sold: {total_items_sold} | Unique Products: {unique_products}\n")

                # Store raw data for PDF export (if needed)
                self.last_report_rows = rows
                self.last_report_date = date_str
                
                # Update Excel monthly report
                if rows:
                    month_str = date_str[:7]
                    try:
                        cursor2 = self.db.conn.cursor()
                        cursor2.execute(
                            "SELECT item_name, quantity, price, total, date_time, billing_type "
                            "FROM sales WHERE strftime('%Y-%m', date_time) = ? "
                            "ORDER BY date_time",
                            (month_str,))
                        month_rows = cursor2.fetchall()
                        rebuild_sales_month_full(month_str, month_rows)
                    except Exception as ex:
                        print(f"[ExcelDB] rebuild error: {ex}")
                
                self.Daily_sales.config(bg="#555555")
            except Exception as e:
                messagebox.showerror("Error", f"Report failed: {e}")
 
    def save_sales_report_pdf(self, date_str, rows):
        try:
            if not rows:
                messagebox.showinfo("No Data", f"No sales found for {date_str}"); return
            file_path = filedialog.asksaveasfilename(
                defaultextension=".pdf", filetypes=[("PDF files", "*.pdf")],
                title="Save Sales Report As")
            if not file_path: return
            c = canvas.Canvas(file_path, pagesize=letter)
            width, height = letter
            c.setFont("Helvetica-Bold", 16)
            c.drawString(200, height - 50, "Daily Sales Report")
            c.setFont("Helvetica", 12)
            c.drawString(50, height - 80, f"Date: {date_str}")
            c.line(50, height - 90, width - 50, height - 90)
            y = height - 120; total_sum = 0
            for item_name, quantity, price, total, dt, billing_type in rows:
                tag = " [FAST]" if billing_type == "FAST" else ""
                c.drawString(50, y, f"{item_name}{tag}: {quantity} x Rs:{price:.2f} = Rs:{total:.2f}")
                total_sum += total; y -= 20
                if y < 100: c.showPage(); y = height - 50
 
            ti       = compute_tax(total_sum, self.tax_cfg)
            gst_rate = self.tax_cfg.get("gst_rate", 0)
            svc_rate = self.tax_cfg.get("service_tax_rate", 0.0)
 
            c.line(50, y - 10, width - 50, y - 10)
            y -= 30
            ti_pdf = compute_tax(total_sum, self.tax_cfg)
            c.drawString(50, y, f"EXCLUSIVE AMOUNT: Rs:{ti_pdf['taxable_value']:.2f}"); y -= 20
 
            if self.tax_cfg.get("gst_enabled") and ti["total_gst"] > 0:
                if self.tax_cfg.get("split_cgst_sgst"):
                    half = gst_rate / 2
                    c.drawString(50, y, f"CGST ({half}%): Rs:{ti['cgst']:.2f}"); y -= 20
                    c.drawString(50, y, f"SGST ({half}%): Rs:{ti['sgst']:.2f}"); y -= 20
                else:
                    c.drawString(50, y, f"GST ({gst_rate}%): Rs:{ti['total_gst']:.2f}"); y -= 20
            else:
                c.drawString(50, y, f"GST (0%): Rs:0.00"); y -= 20
 
            if self.tax_cfg.get("service_tax_enabled") and ti["service_tax"] > 0:
                c.drawString(50, y, f"SERVICE TAX ({svc_rate}%): Rs:{ti['service_tax']:.2f}"); y -= 20
            else:
                c.drawString(50, y, f"SERVICE TAX (0%): Rs:0.00"); y -= 20
 
            c.setFont("Helvetica-Bold", 13)
            c.drawString(50, y, f"TOTAL SALES: Rs:{ti['grand_total']:.2f}")
            c.save()
            messagebox.showinfo("Success", f"Report saved as {file_path}")
        except Exception as e:
            messagebox.showerror("PDF Error", str(e))
 
    def create_shop_page(self):
        shop_frame = tk.Frame(self.container, bg="#1e1e1e")
        shop_frame.grid(row=0, column=0, sticky="nsew")
        self.frames["shop"] = shop_frame
        self.container.rowconfigure(0, weight=1)
        self.container.columnconfigure(0, weight=1)
        content_frame = tk.Frame(shop_frame, bg="#1e1e1e")
        content_frame.place(relx=0, rely=0, relwidth=1.0, relheight=0.97)
        footer_frame = tk.Frame(self.root, bg="#1e1e1e", height=35)
        footer_frame.pack(side="bottom", fill="x")
 
        manual_frame = tk.LabelFrame(content_frame, text="ENTER ITEM",
                                     font=("Arial", 15, "bold"), padx=15, pady=15,
                                     bg="#282c34", fg="#ca1616", labelanchor="n",
                                     highlightbackground="#282c34", highlightcolor="#ffffff",
                                     highlightthickness=4)
        manual_frame.place(relx=0.01, rely=0.03, relwidth=0.47, relheight=0.36)
        tk.Label(manual_frame, text="ENTER ITEM:", fg="#ffffff", bg="#282c34",
                 font=("Arial", 18, "bold")).pack(anchor="w", pady=(5, 5))
        self.item_entry = tk.Entry(manual_frame, font=("Arial", 18),
                                        bg="#4d4848", fg="#ffffff", insertbackground="white",
                                        highlightbackground="#2b2b2b", highlightcolor="#ffffff",
                                        highlightthickness=2, bd=0)
        self.item_entry.pack(fill="x", pady=(0, 10), ipady=5)
        self.item_entry.bind("<Return>", self.on_item_entered)
        tk.Button(manual_frame, text="Add to Cart", command=self.on_item_entered,
                  bg="#4CAF50", fg="white", font=("Arial", 15, "bold"),
                  padx=25, pady=8).pack(pady=(10, 0))
 
        fast_frame = tk.LabelFrame(content_frame, text="FAST BILLING",
                                   font=("Arial", 15, "bold"), padx=15, pady=15,
                                   bg="#282c34", fg="#ca1616", labelanchor="n",
                                   highlightbackground="#282c34", highlightcolor="#ffffff",
                                   highlightthickness=4)
        fast_frame.place(relx=0.01, rely=0.46, relwidth=0.47, relheight=0.39)
        fast_inner_frame = tk.Frame(fast_frame, bg="#282c34")
        fast_inner_frame.place(relx=0.02, rely=0.05, relwidth=0.96, relheight=0.9)
        tk.Label(fast_inner_frame, text="ENTER ITEM:", fg="#ffffff", bg="#282c34",
                 font=("Arial", 18, "bold")).pack(anchor="w", pady=(5, 5))
        self.fast_item_entry = tk.Entry(fast_inner_frame, font=("Arial", 18),
                                        bg="#4d4848", fg="#ffffff", insertbackground="white",
                                        highlightbackground="#2b2b2b", highlightcolor="#ffffff",
                                        highlightthickness=2, bd=0)
        self.fast_item_entry.pack(fill="x", pady=(0, 10), ipady=5)
        self.fast_item_entry.bind("<Return>", self.fast_item_entered)
        warning_frame = tk.Frame(fast_inner_frame, bg="#282c34")
        warning_frame.pack(fill="x", pady=(0, 10))
        tk.Label(warning_frame, text="⚠ Manual entry only - No stock tracking",
                 fg="#ff9800", bg="#282c34", font=("Arial", 10, "bold")).pack(side="left", padx=(0, 5))
        info_button = tk.Label(warning_frame, text="ℹ", fg="#ffffff", bg="#3a3f4b",
                               font=("Arial", 10, "bold"), width=2, cursor="hand2",
                               relief="raised", bd=1)
        info_button.pack(side="left", padx=5)
        tk.Button(fast_inner_frame, text="Add to Cart", command=self.fast_item_entered,
                  bg="#4CAF50", fg="white", font=("Arial", 15, "bold"),
                  padx=20, pady=8).pack(pady=(10, 0))
 
        cart_frame = tk.LabelFrame(content_frame, text="Cart Items",
                                   font=("Arial", 15, "bold"), padx=15, pady=15,
                                   bg="#282c34", fg="#ca1616", labelanchor="n", highlightthickness=2)
        cart_frame.place(relx=0.52, rely=0.03, relwidth=0.47, relheight=0.59)
        list_frame = tk.Frame(cart_frame, bg="#282c34")
        list_frame.pack(fill=tk.BOTH, expand=True)
        self.cart_listbox = tk.Listbox(list_frame, font=("Consolas", 18), height=5,
                                       selectmode=tk.SINGLE, bd=2,
                                       bg="#1e1e1e", fg="#ffffff",
                                       highlightbackground="#4CAF50",
                                       selectbackground="#4CAF50")
        self.cart_listbox.pack(fill=tk.BOTH, expand=True, side=tk.LEFT)
        scrollbar = ttk.Scrollbar(list_frame, orient=tk.VERTICAL, command=self.cart_listbox.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.cart_listbox.configure(yscrollcommand=scrollbar.set)
        tk.Button(cart_frame, text="Remove Selected Item", command=self.remove_from_cart,
                  bg="#f44336", fg="white", font=("Arial", 11, "bold"),
                  pady=6, cursor="hand2").pack(fill=tk.X, pady=(4, 0))
 
        self.total_label = tk.Label(content_frame, text="Total: Rs:0.00",
                                    font=("Arial", 16, "bold"),
                                    bg="#FFC107", fg="#1e1e1e", pady=12)
        self.total_label.place(relx=0.52, rely=0.64, relwidth=0.47, relheight=0.08)
 
        disc_frame = tk.Frame(cart_frame, bg="#11c304", bd=2, relief="solid")
        disc_frame.pack(fill=tk.X, pady=(4, 0))
        disc_inner = tk.Frame(disc_frame, bg="#000000")
        disc_inner.pack(fill="both", expand=True, padx=2, pady=2)
        tk.Label(disc_inner, text="Discount 🏷 :", font=("Arial", 13), bg="#000000",
                 fg="#ff4444").pack(side="left", padx=(6, 2))
        tk.Label(disc_inner, text="₹", font=("Arial", 11, "bold"),
                 bg="#000000", fg="#ff9999").pack(side="left")
        self.disc_flat_entry = tk.Entry(disc_inner, font=("Arial", 12, "bold"),
                                        bg="#000000", fg="#ffffff",
                                        insertbackground="#ff4444",
                                        highlightthickness=1,
                                        highlightbackground="#550000",
                                        highlightcolor="#ff0000",
                                        bd=0, width=6, justify="center")
        self.disc_flat_entry.pack(side="left", ipady=2, padx=(2, 4))
        tk.Label(disc_inner, text="|", font=("Arial", 10),
                 bg="#000000", fg="#550000").pack(side="left")
        tk.Label(disc_inner, text="%", font=("Arial", 11, "bold"),
                 bg="#000000", fg="#ff9999").pack(side="left", padx=(4, 2))
        self.disc_pct_entry = tk.Entry(disc_inner, font=("Arial", 12, "bold"),
                                       bg="#000000", fg="#ffffff",
                                       insertbackground="#ff4444",
                                       highlightthickness=1,
                                       highlightbackground="#550000",
                                       highlightcolor="#ff0000",
                                       bd=0, width=6, justify="center")
        self.disc_pct_entry.pack(side="left", ipady=2, padx=(2, 4))
        tk.Button(disc_inner, text="Set", command=self._set_daily_discount,
                  bg="#cc0000", fg="white", font=("Arial", 9, "bold"),
                  bd=0, padx=8, pady=2, cursor="hand2",
                  relief=tk.FLAT, activebackground="#ff0000",
                  activeforeground="white").pack(side="right")
        tk.Button(disc_inner, text="✕", command=self._clear_daily_discount,
                  bg="#000000", fg="#ff4444", font=("Arial", 10, "bold"),
                  bd=0, padx=4, cursor="hand2",
                  relief=tk.FLAT).pack(side="left", padx=(0, 4))
        self._refresh_discount_entries()
 
        tk.Button(content_frame, text="REPRINT LAST RECEIPT", command=self.reprint_last_receipt,
                  bg="#2196F3", fg="white", font=("Arial", 14, "bold"),
                  cursor="hand2").place(relx=0.52, rely=0.77, relwidth=0.47, relheight=0.08)
        tk.Button(content_frame, text="BILL", command=self.checkout,
                  bg="#1807cf", fg="white", font=("Arial", 14, "bold"),
                  cursor="hand2").place(relx=0.27, rely=0.89, relwidth=0.47, relheight=0.10)
 
        tracker = SessionTracker()
        success_count, last_success_time = tracker.get_success_stats()
        extra_text = ""
        if last_success_time:
            try:
                dt = datetime.fromisoformat(last_success_time)
                extra_text = (f"\nThis application has been successfully running "
                              f"{success_count} times | Last successful run: "
                              f"{dt.strftime('%Y-%m-%d %H:%M')}")
            except:
                extra_text = f"\nThis application has been successfully running {success_count} times"
        tk.Label(footer_frame,
                 text=f"Krisc_soft © 2026 Bill_Soft. All rights reserved.{extra_text}",
                 font=("Arial", 12), fg="#95A5A6", bg="#1e1e1e",
                 justify="center").pack(expand=True)
 
        _tip_win = [None]
        def show_tip(event):
            _tip_win[0] = tk.Toplevel(fast_frame)
            _tip_win[0].wm_overrideredirect(True)
            _tip_win[0].wm_geometry(f"+{event.widget.winfo_rootx()+20}+{event.widget.winfo_rooty()+20}")
            tk.Label(_tip_win[0],
                     text="FAST BILLING is for MANUAL items only.\n"
                          "• No barcode scanning\n• No stock tracking\n"
                          "• Price & quantity entered manually\n• Stock will NOT be reduced",
                     justify="left", bg="#ffffe0", relief="solid",
                     borderwidth=1, font=("Arial", 9)).pack(ipadx=5, ipady=5)
        def hide_tip(event):
            if _tip_win[0]: _tip_win[0].destroy(); _tip_win[0] = None
        info_button.bind("<Enter>", show_tip)
        info_button.bind("<Leave>", hide_tip)
 
    def create_inventory_page(self):
        inv_frame = tk.Frame(self.container, bg="#0cc0f1")
        inv_frame.grid(row=0, column=0, sticky="nsew")
        self.frames["inventory"] = inv_frame
        tk.Label(inv_frame, text="Inventory Management",
                 font=("Arial", 18, "bold"), bg="#0cc0f1", fg="#0E0C01").place(
            relx=0.5, rely=0.02, anchor="n")
        table_frame = tk.Frame(inv_frame, bg="#ffffff", bd=1, relief="solid")
        table_frame.place(relx=0.01, rely=0.09, relwidth=0.98, relheight=0.72)
        style = ttk.Style(); style.theme_use("default")
        style.configure("Treeview", font=("Arial", 12), rowheight=32,
                        background="#ffffff", fieldbackground="#ffffff",
                        foreground="#000000", bordercolor="#cccccc", relief="solid")
        style.configure("Treeview.Heading", font=("Arial", 12, "bold"),
                        background="#f0f0f0", foreground="#000000",
                        relief="raised", borderwidth=1)
        style.map("Treeview",
                  background=[("selected", "#0cc0f1")],
                  foreground=[("selected", "#000000")])
        columns = ("Item", "Price", "Stock", "Barcode")
        self.inv_tree = ttk.Treeview(table_frame, columns=columns, show="headings", height=15)
        for col in columns:
            self.inv_tree.heading(col, text=col, anchor="center")
            self.inv_tree.column(col, anchor="w", minwidth=80, stretch=True)
        scrollbar = ttk.Scrollbar(table_frame, orient=tk.VERTICAL, command=self.inv_tree.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=(0, 4))
        self.inv_tree.configure(yscrollcommand=scrollbar.set)
        self.inv_tree.pack(fill=tk.BOTH, expand=True, padx=10, pady=10)
        btn_params = {"font": ("Arial", 12, "bold"), "padx": 20, "pady": 8, "width": 12}
        tk.Button(inv_frame, text="Add Item", command=self.add_inventory_item,
                  bg="#4CAF50", fg="white", **btn_params).place(relx=0.30, rely=0.84, anchor="n")
        tk.Button(inv_frame, text="Update Item", command=self.update_inventory_item,
                  bg="#2196F3", fg="white", **btn_params).place(relx=0.50, rely=0.84, anchor="n")
        tk.Button(inv_frame, text="Delete Item", command=self.delete_inventory_item,
                  bg="#F32121", fg="white", **btn_params).place(relx=0.70, rely=0.84, anchor="n")
        self.update_inventory_display()
 
    @staticmethod
    def _center(win, w, h):
        win.update_idletasks()
        x = (win.winfo_screenwidth()  - w) // 2
        y = (win.winfo_screenheight() - h) // 2
        win.geometry(f"{w}x{h}+{x}+{y}")
 
    def fast_quantity_price_popup(self, item):
        popup, frame, close_popup = self._rounded_popup(340, 340, bg_color="#1e1e1e",
                                                        border_color="#FF9800")
        tk.Label(frame, text=f"Item: {item}", font=("Arial", 12, "bold"),
                bg="#1e1e1e", fg="white").pack(pady=10)
        qty_var        = tk.IntVar(value=1)
        price_var      = tk.DoubleVar(value=self.inventory.get(item, {}).get("price", ""))
        # Use StringVar for discount to handle empty input gracefully
        item_disc_str_var  = tk.StringVar(value="")

        # ── Quantity ──
        tk.Label(frame, text="Quantity", bg="#1e1e1e", fg="#FF9800", font=("Arial", 11, "bold")).pack()
        qty_entry = tk.Entry(frame, textvariable=qty_var, font=("Arial", 12), width=10,
                bg="#2b2b2b", fg="white", insertbackground="white")
        qty_entry.pack(pady=5)
        # Set focus and select all text in quantity entry
        qty_entry.focus_set()
        qty_entry.select_range(0, tk.END)

        # ── Price ──
        tk.Label(frame, text="Price", bg="#1e1e1e", fg="#FF9800", font=("Arial", 11, "bold")).pack()
        tk.Entry(frame, textvariable=price_var, font=("Arial", 12), width=10,
                bg="#2b2b2b", fg="white", insertbackground="white").pack(pady=5)

        # ── Item Discount ──
        tk.Label(frame, text="Item Discount % (optional)", bg="#1e1e1e", fg="#FF9800", font=("Arial", 11, "bold")).pack()
        tk.Entry(frame, textvariable=item_disc_str_var, font=("Arial", 12), width=10,
                bg="#2b2b2b", fg="white", insertbackground="white").pack(pady=5)

        def confirm():
            try:
                qty = qty_var.get()
                price = price_var.get()
                
                # Handle empty or invalid discount input
                disc_str = item_disc_str_var.get().strip()
                if disc_str == "" or disc_str == "0":
                    item_disc = 0.0
                else:
                    try:
                        item_disc = float(disc_str)
                        if item_disc < 0:
                            item_disc = 0.0
                        elif item_disc > 100:
                            item_disc = 100.0
                    except ValueError:
                        item_disc = 0.0
                
                if qty <= 0 or price <= 0:
                    messagebox.showwarning("Invalid", "Quantity & Price must be positive!", parent=popup); return
                for entry in self.cart:
                    if entry["item"] == item and entry["price"] == price and entry.get("item_discount_pct", 0) == item_disc:
                        entry["qty"] += qty; break
                else:
                    self.cart.append({"item": item, "qty": qty, "price": price,
                                    "billing_type": "FAST", "item_discount_pct": item_disc})
                self.update_cart_display()
                self.session_tracker.track_function("fast_billing_add", success=True,
                    details={"item": item, "qty": qty, "price": price, "disc": item_disc})
                close_popup(); self.fast_item_entry.focus_set()
            except Exception as e:
                messagebox.showerror("Error", f"Fast billing failed: {e}", parent=popup)

        # ── Buttons in same row ──
        btn_row = tk.Frame(frame, bg="#1e1e1e")
        btn_row.pack(pady=15)
        tk.Button(btn_row, text="Add to Cart", command=confirm,
                bg="#2196F3", fg="white", font=("Arial", 12, "bold"),
                padx=15, pady=6).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_row, text="Cancel", command=close_popup,
                bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                padx=15, pady=6).pack(side=tk.LEFT, padx=5)


 
    def on_item_entered(self, event=None):
        try:
            value = self.item_entry.get().strip()
            if not value:
                messagebox.showwarning("Input Required", "Please enter an item name or scan a barcode!")
                self.item_entry.focus_set(); return
            for name, data in self.inventory.items():
                if data.get("barcode") == value:
                    self.manual_quantity_popup(name)
                    self.item_entry.delete(0, tk.END); return
            if value in self.inventory:
                self.manual_quantity_popup(value)
                self.item_entry.delete(0, tk.END); return
            messagebox.showerror("Not Found", "Item or barcode not found!")
            self.item_entry.delete(0, tk.END)
        except Exception as e:
            messagebox.showerror("Error", str(e))
 
    def fast_item_entered(self, event=None):
        try:
            item = self.fast_item_entry.get().strip()
            if not item:
                messagebox.showwarning("Input Required", "Scan or enter item!"); return
            self.fast_quantity_price_popup(item)
            self.fast_item_entry.delete(0, tk.END)
        except Exception as e:
            messagebox.showerror("Error", str(e))
 
    def manual_quantity_popup(self, item):
        if item not in self.inventory:
            messagebox.showerror("Error", f"'{item}' not found in inventory!"); return
        popup, frame, close_popup = self._rounded_popup(370, 340, bg_color="#1e1e1e",
                                                        border_color="#4CAF50")
        tk.Label(frame, text=f"Quantity and price for '{item}':",
                font=("Arial", 12, "bold"), bg="#1e1e1e", fg="white").pack(pady=10)
        qty_var       = tk.IntVar(value=1)
        price_var     = tk.DoubleVar(value=self.inventory[item]["price"])
        # Use StringVar for discount to handle empty input gracefully
        item_disc_str_var = tk.StringVar(value="")

        tk.Label(frame, text="Quantity", bg="#1e1e1e", fg="#4CAF50", font=("Arial", 11, "bold")).pack()
        qty_entry = tk.Entry(frame, textvariable=qty_var, width=10, font=("Arial", 12),
                bg="#2b2b2b", fg="white", insertbackground="white")
        qty_entry.pack(pady=5)
        # Set focus and select all text in quantity entry
        qty_entry.focus_set()
        qty_entry.select_range(0, tk.END)

        tk.Label(frame, text="Price", bg="#1e1e1e", fg="#4CAF50", font=("Arial", 11, "bold")).pack()
        tk.Entry(frame, textvariable=price_var, width=10, font=("Arial", 12),
                bg="#2b2b2b", fg="white", insertbackground="white").pack(pady=5)

        tk.Label(frame, text="Item Discount % (optional)", bg="#1e1e1e", fg="#4CAF50", font=("Arial", 11, "bold")).pack()
        tk.Entry(frame, textvariable=item_disc_str_var, width=10, font=("Arial", 12),
                bg="#2b2b2b", fg="white", insertbackground="white").pack(pady=5)

        def confirm():
            try:
                qty = qty_var.get()
                price = price_var.get()
                
                # Handle empty or invalid discount input
                disc_str = item_disc_str_var.get().strip()
                if disc_str == "" or disc_str == "0":
                    item_disc = 0.0
                else:
                    try:
                        item_disc = float(disc_str)
                        if item_disc < 0:
                            item_disc = 0.0
                        elif item_disc > 100:
                            item_disc = 100.0
                    except ValueError:
                        item_disc = 0.0
                
                if qty <= 0:
                    messagebox.showwarning("Warning", "Quantity must be > 0!", parent=popup); return
                if price < 0:
                    messagebox.showwarning("Warning", "Price cannot be negative!", parent=popup); return
                if self.inventory[item]["stock"] < qty:
                    messagebox.showerror("Stock Error", "Not enough stock!", parent=popup); return
                self.add_manual_item_with_price(item, qty, price, item_disc)
                close_popup()
            except Exception as e:
                messagebox.showerror("Error", str(e), parent=popup)

        # ── Buttons in same row ──
        btn_row = tk.Frame(frame, bg="#1e1e1e")
        btn_row.pack(pady=15)
        tk.Button(btn_row, text="Add to Cart", command=confirm,
                bg="#2196F3", fg="white", font=("Arial", 12, "bold"),
                padx=15, pady=6).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_row, text="Cancel", command=close_popup,
                bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                padx=15, pady=6).pack(side=tk.LEFT, padx=5)
 
    def add_manual_item_with_price(self, item, qty, price, item_discount_pct=0.0):
        try:
            for entry in self.cart:
                if entry["item"] == item and entry["price"] == price and \
                   entry.get("item_discount_pct", 0) == item_discount_pct:
                    entry["qty"] += qty; self.update_cart_display(); return
            self.cart.append({"item": item, "qty": qty, "price": price,
                               "billing_type": "REGULAR", "item_discount_pct": item_discount_pct})
            self.update_cart_display()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to add item: {e}")
 
    def update_cart_display(self):
        self.cart_listbox.delete(0, "end")
        for entry in self.cart:
            item_disc  = entry.get("item_discount_pct", 0.0)
            disc_price = entry["price"] * (1 - item_disc / 100)
            subtotal   = entry["qty"] * disc_price
            marker     = " ⚡" if entry.get("billing_type") == "FAST" else ""
            disc_tag   = f" (-{item_disc:.0f}%)" if item_disc > 0 else ""
            self.cart_listbox.insert("end",
                f"{entry['qty']}x {entry['item']}{marker}{disc_tag} - Rs:{subtotal:.2f}")
        ti = self._compute_cart_totals(self.cart)
        if ti.get("discount_label") and ti["discount_amt"] > 0:
            self.total_label.config(
                text=f"Total: Rs:{ti['grand_total']:.2f}  (-{ti['discount_label']})")
        else:
            self.total_label.config(text=f"Total: Rs:{ti['grand_total']:.2f}")
 
    def remove_from_cart(self):
        try:
            sel = self.cart_listbox.curselection()
            if not sel:
                messagebox.showwarning("Warning", "Select item to remove!"); return
            self.cart.pop(sel[0]); self.update_cart_display()
        except Exception as e:
            messagebox.showerror("Error", f"Failed to remove: {e}")
 
    def get_printing_config(self):
        if not os.path.exists(CONFIG_FILE):
            return {"method": "Browser", "printer_name": "", "company_name": ""}
        try:
            _unhide_file(CONFIG_FILE)
            with open(CONFIG_FILE, "r") as f:
                cfg = json.load(f)
            if "company_name" not in cfg:
                cfg["company_name"] = ""
            return cfg
        except Exception:
            return {"method": "Browser", "printer_name": "", "company_name": ""}
 
    def is_printer_online(self, printer_name):
        if not WINDOWS_PRINT_AVAILABLE: return False
        try:
            h = win32print.OpenPrinter(printer_name)
            win32print.ClosePrinter(h); return True
        except Exception: return False
 
    def select_printer_gui(self):
        popup, frame, close_popup = self._rounded_popup(500, 670, bg_color="#1e1e1e",
                                                         border_color="#2196F3")
        title_frame = tk.Frame(frame, bg="#2196F3", height=60)
        title_frame.pack(fill=tk.X); title_frame.pack_propagate(False)
        tk.Label(title_frame, text="Printer Configuration",
                 font=("Arial", 16, "bold"), bg="#2196F3", fg="white").pack(pady=15)
        content = tk.Frame(frame, bg="#1e1e1e", padx=30, pady=20)
        content.pack(fill=tk.BOTH, expand=True)
        tk.Label(content, text="Company Name:", font=("Arial", 12, "bold"),
                 bg="#1e1e1e", fg="#FFD700").pack(anchor="w", pady=(0, 5))
        company_var = tk.StringVar(value=self.get_printing_config().get("company_name", ""))
        company_entry = tk.Entry(content, textvariable=company_var, font=("Arial", 11), width=35,
                                  bg="#2b2b2b", fg="white", insertbackground="white")
        company_entry.pack(fill=tk.X, pady=(0, 15))
        company_entry.focus_set()
        tk.Label(content, text="This name will appear at the top of all receipts",
                 font=("Arial", 9), bg="#1e1e1e", fg="#888888").pack(anchor="w", pady=(0, 20))
        tk.Frame(content, bg="#333333", height=1).pack(fill=tk.X, pady=(0, 15))
        tk.Label(content, text="Select Printing Method:", font=("Arial", 12, "bold"),
                 bg="#1e1e1e", fg="#FFD700").pack(anchor="w", pady=(0, 5))
        method_var   = tk.StringVar(value=self.get_printing_config().get("method", "Browser"))
        method_frame = tk.Frame(content, bg="#1e1e1e"); method_frame.pack(fill=tk.X, pady=(0, 20))
        for method in ["Browser", "Thermal Printer", "Windows Printer"]:
            tk.Radiobutton(method_frame, text=method, variable=method_var, value=method,
                           font=("Arial", 11), bg="#1e1e1e", fg="white",
                           selectcolor="#2196F3", activebackground="#1e1e1e",
                           activeforeground="white").pack(anchor="w", pady=2)
        tk.Label(content, text="Select Printer:", font=("Arial", 12, "bold"),
                 bg="#1e1e1e", fg="#FFD700").pack(anchor="w", pady=(0, 5))
        printer_var = tk.StringVar(value=self.get_printing_config().get("printer_name", ""))
        if WINDOWS_PRINT_AVAILABLE:
            try: printers = [p[2] for p in win32print.EnumPrinters(2)]
            except Exception: printers = ["No printers found"]
        else:
            printers = ["Install pywin32 for printer support"]
        printer_combo = ttk.Combobox(content, textvariable=printer_var,
                                     values=printers, font=("Arial", 11), width=35)
        printer_combo.pack(fill=tk.X, pady=(0, 20))
        tk.Label(content, text="Thermal Paper Size (mm):", font=("Arial", 12, "bold"),
                 bg="#1e1e1e", fg="#FFD700").pack(anchor="w", pady=(0, 5))
        size_frame = tk.Frame(content, bg="#1e1e1e"); size_frame.pack(fill=tk.X, pady=(0, 20))
        cfg       = self.get_printing_config()
        width_var = tk.IntVar(value=cfg.get("paper_width", 80))
        chars_var = tk.IntVar(value=cfg.get("chars_per_line", 42))
        tk.Label(size_frame, text="Width:", font=("Arial", 10), bg="#1e1e1e",
                 fg="white").grid(row=0, column=0, sticky="w", padx=(0, 10))
        width_spin = tk.Spinbox(size_frame, from_=50, to=120, textvariable=width_var,
                                font=("Arial", 10), width=10)
        width_spin.grid(row=0, column=1, padx=(0, 5))
        tk.Label(size_frame, text="mm", font=("Arial", 10), bg="#1e1e1e",
                 fg="#aaa").grid(row=0, column=2, sticky="w")
        tk.Label(size_frame, text="Chars/Line:", font=("Arial", 10), bg="#1e1e1e",
                 fg="white").grid(row=1, column=0, sticky="w", padx=(0, 10), pady=(10, 0))
        chars_spin = tk.Spinbox(size_frame, from_=32, to=64, textvariable=chars_var,
                                font=("Arial", 10), width=10)
        chars_spin.grid(row=1, column=1, padx=(0, 5), pady=(10, 0))
        tk.Label(size_frame, text="characters", font=("Arial", 10), bg="#1e1e1e",
                 fg="#aaa").grid(row=1, column=2, sticky="w", pady=(10, 0))
        preset_frame = tk.Frame(size_frame, bg="#1e1e1e")
        preset_frame.grid(row=2, column=0, columnspan=3, pady=(10, 0), sticky="w")
        tk.Label(preset_frame, text="Presets:", font=("Arial", 9), bg="#1e1e1e", fg="#aaa").pack(side=tk.LEFT, padx=(0, 5))
        for lbl, w, ch in [("58mm", 58, 32), ("80mm", 80, 42), ("112mm", 112, 56)]:
            tk.Button(preset_frame, text=lbl,
                      command=lambda ww=w, cc=ch: (width_var.set(ww), chars_var.set(cc)),
                      bg="#555", fg="white", font=("Arial", 8),
                      padx=8, pady=2).pack(side=tk.LEFT, padx=2)
        def on_method_change(*_):
            m = method_var.get()
            if m == "Browser":
                printer_combo.config(state="disabled")
                width_spin.config(state="disabled"); chars_spin.config(state="disabled")
            elif m == "Thermal Printer":
                printer_combo.config(state="readonly")
                width_spin.config(state="normal"); chars_spin.config(state="normal")
            else:
                printer_combo.config(state="readonly")
                width_spin.config(state="disabled"); chars_spin.config(state="disabled")
        method_var.trace('w', on_method_change); on_method_change()
 
        def save_settings():
            method       = method_var.get()
            printer_name = printer_var.get() if method != "Browser" else ""
            company_name = company_var.get().strip()
            if method != "Browser" and not printer_name:
                messagebox.showwarning("Select Printer", "Please select a printer!", parent=popup); return
            pw  = width_var.get(); cpl = chars_var.get()
            if not (50 <= pw <= 120):
                messagebox.showwarning("Invalid", "Paper width must be 50–120mm", parent=popup); return
            if not (32 <= cpl <= 64):
                messagebox.showwarning("Invalid", "Characters per line must be 32–64", parent=popup); return
            if not company_name:
                messagebox.showwarning("Invalid", "Please enter a company name!", parent=popup); return
            c = {"method": method, "printer_name": printer_name,
                 "paper_width": pw, "chars_per_line": cpl,
                 "company_name": company_name}
            try:
                _ensure_hidden_dir()
                _unhide_file(CONFIG_FILE)
                with open(CONFIG_FILE, "w") as f: json.dump(c, f, indent=4)
                messagebox.showinfo("Saved",
                    f"Settings saved successfully!\n\n"
                    f"Company: {company_name}\nMethod: {method}\n"
                    f"Printer: {printer_name or 'N/A'}\nPaper: {pw}mm ({cpl} chars/line)", parent=popup)
                close_popup()
            except Exception as e:
                messagebox.showerror("Save Error", str(e), parent=popup)
 
        btn_row = tk.Frame(frame, bg="#1e1e1e")
        btn_row.pack(fill=tk.X, padx=30, pady=(0, 10))
        tk.Button(btn_row, text="Save & Apply", command=save_settings,
                  bg="#4CAF50", fg="white", font=("Arial", 12, "bold"),
                  padx=20, pady=10, cursor="hand2").pack(side=tk.LEFT, expand=True, fill=tk.X, padx=(0, 5))
        tk.Button(btn_row, text="Cancel", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                  padx=20, pady=10, cursor="hand2").pack(side=tk.LEFT, expand=True, fill=tk.X)
 
    def get_saved_printer(self):
        if not os.path.exists(CONFIG_FILE): return None
        _unhide_file(CONFIG_FILE)
        with open(CONFIG_FILE, "r") as f: return json.load(f).get("printer_name")
 
    def get_printing_method(self):
        if os.path.exists(CONFIG_FILE):
            _unhide_file(CONFIG_FILE)
            with open(CONFIG_FILE, "r") as f:
                data = json.load(f)
                return data.get("method", "Thermal Printer"), data.get("printer_name")
        return "Thermal Printer", None
 
    def print_thermal_receipt_enhanced(self, printer_name, cart, total, tax_info=None):
        company_name = self.get_company_name()
        if tax_info is None:
            tax_info = self._compute_cart_totals(cart)
        gst_rate = self.tax_cfg.get("gst_rate", 0)
        svc_rate = self.tax_cfg.get("service_tax_rate", 0.0)
        try:
            hPrinter = win32print.OpenPrinter(printer_name)
            try:
                win32print.StartDocPrinter(hPrinter, 1, ("Receipt", None, "RAW"))
                win32print.StartPagePrinter(hPrinter)
                win32print.WritePrinter(hPrinter, ESC_INIT)
                win32print.WritePrinter(hPrinter, ESC_ALIGN_CENTER + ESC_BOLD_ON + ESC_DOUBLE_HEIGHT)
                win32print.WritePrinter(hPrinter, company_name.encode("utf-8") + b"\n")
                win32print.WritePrinter(hPrinter, ESC_NORMAL_SIZE + ESC_BOLD_OFF + ESC_ALIGN_CENTER)
                win32print.WritePrinter(hPrinter, b"=" * 42 + b"\n")
                win32print.WritePrinter(hPrinter, datetime.now().strftime("%Y-%m-%d %H:%M:%S").encode() + b"\n")
                win32print.WritePrinter(hPrinter, b"-" * 42 + b"\n\n")
                win32print.WritePrinter(hPrinter, ESC_ALIGN_LEFT + ESC_BOLD_ON)
                win32print.WritePrinter(hPrinter,
                    f"{'ITEM':<20} {'QTY':>4} {'PRICE':>7} {'TOTAL':>8}\n".encode())
                win32print.WritePrinter(hPrinter, ESC_BOLD_OFF)
                win32print.WritePrinter(hPrinter, b"-" * 42 + b"\n")
                for entry in cart:
                    item_name  = entry['item'][:20]
                    qty        = entry['qty']
                    price      = entry['price']
                    item_disc  = entry.get("item_discount_pct", 0.0)
                    disc_price = price * (1 - item_disc / 100)
                    item_total = qty * disc_price
                    disc_str   = f"(-{item_disc:.0f}%)" if item_disc > 0 else ""
                    win32print.WritePrinter(hPrinter,
                        f"{item_name:<20} {qty:>4} {disc_price:>7.2f} {item_total:>8.2f} {disc_str}\n".encode())
                win32print.WritePrinter(hPrinter, b"-" * 42 + b"\n\n")
                win32print.WritePrinter(hPrinter, ESC_ALIGN_LEFT)
                win32print.WritePrinter(hPrinter,
                    f"{'SUBTOTAL:':<30} {tax_info['subtotal']:>10.2f}\n".encode())
                if tax_info.get("discount_label") and tax_info.get("discount_amt", 0) > 0:
                    win32print.WritePrinter(hPrinter,
                        f"{'DISCOUNT (' + tax_info['discount_label'] + '):':<30} -{tax_info['discount_amt']:>9.2f}\n".encode())
                if self.tax_cfg.get("gst_enabled") and gst_rate > 0 and tax_info.get("total_gst", 0) > 0:
                    if self.tax_cfg.get("split_cgst_sgst"):
                        half = gst_rate / 2
                        win32print.WritePrinter(hPrinter,
                            f"{'CGST (' + str(half) + '%):':<30} {tax_info['cgst']:>10.2f}\n".encode())
                        win32print.WritePrinter(hPrinter,
                            f"{'SGST (' + str(half) + '%):':<30} {tax_info['sgst']:>10.2f}\n".encode())
                    else:
                        win32print.WritePrinter(hPrinter,
                            f"{'GST (' + str(gst_rate) + '%):':<30} {tax_info['total_gst']:>10.2f}\n".encode())
                else:
                    win32print.WritePrinter(hPrinter,
                        f"{'GST (0%):':<30} {'0.00':>10}\n".encode())
                if self.tax_cfg.get("service_tax_enabled") and svc_rate > 0 and tax_info.get("service_tax", 0) > 0:
                    win32print.WritePrinter(hPrinter,
                        f"{'SERVICE TAX (' + str(svc_rate) + '%):':<30} {tax_info['service_tax']:>10.2f}\n".encode())
                else:
                    win32print.WritePrinter(hPrinter,
                        f"{'SERVICE TAX (0%):':<30} {'0.00':>10}\n".encode())
                win32print.WritePrinter(hPrinter, b"=" * 42 + b"\n")
                win32print.WritePrinter(hPrinter, ESC_BOLD_ON + ESC_DOUBLE_WIDTH)
                win32print.WritePrinter(hPrinter, f"TOTAL: Rs:{tax_info['grand_total']:>10.2f}\n".encode())
                win32print.WritePrinter(hPrinter, ESC_NORMAL_SIZE + ESC_BOLD_OFF)
                win32print.WritePrinter(hPrinter, b"=" * 42 + b"\n\n")
                win32print.WritePrinter(hPrinter, ESC_ALIGN_CENTER)
                win32print.WritePrinter(hPrinter, b"Thank you for shopping with us!\n")
                win32print.WritePrinter(hPrinter, b"Visit us again soon!\n\n")
                win32print.WritePrinter(hPrinter, ESC_FEED_LINES(3) + ESC_CUT)
                win32print.EndPagePrinter(hPrinter); win32print.EndDocPrinter(hPrinter)
                return True
            finally:
                win32print.ClosePrinter(hPrinter)
        except Exception as e:
            messagebox.showerror("Printing Error", str(e)); return False
 
    def show_print_preview(self, cart, total, tax_info=None):
        if tax_info is None:
            tax_info = self._compute_cart_totals(cart)
        popup, frame, close_popup = self._rounded_popup(500, 700, bg_color="#ffffff",
                                                         border_color="#2196F3")
        tk.Label(frame, text="Receipt Preview",
                 font=("Arial", 14, "bold"), bg="#ffffff", fg="#1e1e1e").pack(pady=10)
        text_widget = tk.Text(frame, font=("Courier", 10),
                              bg="#f5f5f5", wrap=tk.NONE, width=50, height=28)
        text_widget.pack(fill=tk.BOTH, expand=True, pady=10)
        sb = tk.Scrollbar(text_widget, command=text_widget.yview)
        sb.pack(side=tk.RIGHT, fill=tk.Y)
        text_widget.configure(yscrollcommand=sb.set)
        text_widget.insert("1.0", "\n".join(self.format_enhanced_receipt(cart, total, tax_info=tax_info)))
        text_widget.configure(state="disabled")
        btn_frame = tk.Frame(frame, bg="#ffffff"); btn_frame.pack(fill=tk.X, pady=8)
        tk.Button(btn_frame, text="Print",
                  command=lambda: [self.print_receipt(cart, total, tax_info), close_popup()],
                  bg="#4CAF50", fg="white", font=("Arial", 12, "bold"),
                  padx=20, pady=8).pack(side=tk.LEFT, padx=5)
        tk.Button(btn_frame, text="Cancel", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                  padx=20, pady=8).pack(side=tk.LEFT, padx=5)
 
    def print_receipt(self, cart, total, tax_info=None):
        try:
            if not cart:
                messagebox.showwarning("Empty Cart", "Cart is empty!"); return False
            if tax_info is None:
                tax_info = self._compute_cart_totals(cart)
            method, printer_name = self.get_printing_method()
            if method == "Browser":
                import tempfile, webbrowser
                lines = self.format_enhanced_receipt(cart, total, tax_info=tax_info)
                html  = (f"<html><head><title>Receipt</title>"
                         f"<style>body{{font-family:'Courier New',monospace;max-width:400px;"
                         f"margin:20px auto;padding:20px;}}pre{{font-size:12px;line-height:1.4;}}"
                         f"@media print{{body{{margin:0;padding:10px;}}}}</style></head>"
                         f"<body><pre>{chr(10).join(lines)}</pre>"
                         f"<script>window.onload=function(){{window.print();}}</script></body></html>")
                tf = tempfile.NamedTemporaryFile(delete=False, suffix=".html", mode="w", encoding="utf-8")
                tf.write(html); tf.close()
                webbrowser.open(f"file://{tf.name}"); return True
            if not printer_name:
                messagebox.showerror("No Printer", "No printer selected."); return False
            if not self.is_printer_online(printer_name):
                messagebox.showerror("Printer Offline", f"Printer '{printer_name}' is offline")
                return False
            if method == "Thermal Printer":
                return self.print_thermal_receipt_enhanced(printer_name, cart, total, tax_info)
            else:
                hPrinter = win32print.OpenPrinter(printer_name)
                try:
                    win32print.StartDocPrinter(hPrinter, 1, ("Receipt", None, "RAW"))
                    win32print.StartPagePrinter(hPrinter)
                    win32print.WritePrinter(hPrinter,
                        "\n".join(self.format_enhanced_receipt(cart, total, tax_info=tax_info)).encode("utf-8"))
                    win32print.EndPagePrinter(hPrinter); win32print.EndDocPrinter(hPrinter)
                finally:
                    win32print.ClosePrinter(hPrinter)
            return True
        except Exception as e:
            messagebox.showerror("Printing Error", str(e)); return False
 
    def reprint_last_receipt(self):
        try:
            cart_data, total, timestamp, tax_info = self.db.get_last_receipt()
            if not cart_data:
                messagebox.showinfo("No Receipt", "No previous receipt found to reprint."); return
            if messagebox.askyesno("Reprint Receipt",
                                   f"Reprint receipt from {timestamp}?\nTotal: Rs:{total:.2f}"):
                self.show_print_preview(cart_data, total, tax_info)
        except Exception as e:
            messagebox.showerror("Error", f"Reprint failed: {e}")
 
    def checkout(self):
        try:
            if not self.cart:
                messagebox.showwarning("Warning", "Cart is empty!"); return
            tax_info = self._compute_cart_totals(self.cart)
            total    = tax_info["grand_total"]
            self.show_billing_popup(self.cart.copy(), total, tax_info)
        except Exception as e:
            self.session_tracker.track_function("checkout", success=False, error_msg=str(e))

            messagebox.showerror("Error", f"Checkout failed: {e}")
    def show_billing_popup(self, cart, total, tax_info):
        popup, frame, close_popup = self._rounded_popup(520, 720, bg_color="#1e1e1e",
                                                        border_color="#FFC107")

        # ── Header ───────────────────────────────────────────────
        header = tk.Frame(frame, bg="#1e1e1e")
        header.pack(fill="x", pady=(8, 4))
        tk.Label(header, text="🧾  BILLING SUMMARY",
                font=("Arial", 14, "bold"), bg="#1e1e1e", fg="#FFC107").pack(side="left")

        status_var = tk.StringVar(value="⛔  UNPAID")
        status_lbl = tk.Label(header, textvariable=status_var,
                            font=("Arial", 12, "bold"), bg="#c62828", fg="white",
                            padx=10, pady=4)
        status_lbl.pack(side="right")

        tk.Frame(frame, bg="#FFC107", height=1).pack(fill="x", pady=(4, 8))

        # ── Items list ───────────────────────────────────────────
        list_frame = tk.Frame(frame, bg="#2b2b2b")
        list_frame.pack(fill="x", padx=10, pady=(0, 6))
        tk.Label(list_frame,
                text=f"  {'ITEM':<24} {'QTY':>4} {'PRICE':>7} {'TOTAL':>8}",
                font=("Courier", 10, "bold"), bg="#2b2b2b", fg="#FFC107").pack(fill="x")
        tk.Frame(list_frame, bg="#555", height=1).pack(fill="x")
        for entry in cart:
            item_disc  = entry.get("item_discount_pct", 0.0)
            disc_price = entry["price"] * (1 - item_disc / 100)
            item_total = entry["qty"] * disc_price
            disc_tag   = f" (-{item_disc:.0f}%)" if item_disc > 0 else ""
            marker     = " ⚡" if entry.get("billing_type") == "FAST" else ""
            tk.Label(list_frame,
                    text=f"  {(entry['item'][:22] + marker):<24} {entry['qty']:>4} "
                        f"{disc_price:>7.2f} {item_total:>8.2f}{disc_tag}",
                    font=("Courier", 10), bg="#2b2b2b", fg="white").pack(fill="x")
        tk.Frame(list_frame, bg="#555", height=1).pack(fill="x")

        # ── Tax / totals ─────────────────────────────────────────
        tax_frame = tk.Frame(frame, bg="#1e1e1e")
        tax_frame.pack(fill="x", padx=10, pady=4)
        for line in self._receipt_tax_lines(tax_info):
            tk.Label(tax_frame, text="  " + line,
                    font=("Courier", 10), bg="#1e1e1e", fg="#cccccc").pack(anchor="w")
        tk.Frame(frame, bg="#FFC107", height=1).pack(fill="x", padx=10, pady=4)
        tk.Label(frame, text=f"  TOTAL:   Rs:{total:.2f}",
                font=("Courier", 13, "bold"), bg="#1e1e1e", fg="#FFC107").pack(anchor="w", padx=10)
        tk.Frame(frame, bg="#FFC107", height=1).pack(fill="x", padx=10, pady=4)

        # ── UPI status label ─────────────────────────────────────
        upi_status_lbl = tk.Label(frame,
                                text="📡  Waiting for UPI payment...",
                                font=("Arial", 10), bg="#1e1e1e", fg="#888888")
        upi_status_lbl.pack(anchor="w", padx=14, pady=(2, 0))

        # ── Payment method ───────────────────────────────────────
        pm_frame = tk.Frame(frame, bg="#1e1e1e")
        pm_frame.pack(fill="x", padx=10, pady=(6, 4))
        tk.Label(pm_frame, text="Payment Method:",
                font=("Arial", 11, "bold"), bg="#1e1e1e", fg="#FFC107").pack(side="left", padx=(0, 10))
        payment_var = tk.StringVar(value="Cash")
        for method in ["Cash", "Card", "UPI", "Other"]:
            tk.Radiobutton(pm_frame, text=method, variable=payment_var, value=method,
                        font=("Arial", 11), bg="#1e1e1e", fg="white",
                        selectcolor="#FFC107", activebackground="#1e1e1e",
                        activeforeground="white").pack(side="left", padx=6)

        # ── Buttons ──────────────────────────────────────────────
        btn_frame = tk.Frame(frame, bg="#1e1e1e")
        btn_frame.pack(fill="x", padx=10, pady=(10, 4))

        paid_done = {"done": False}   # guard against double-trigger

        def mark_paid(auto=False, detected_amount=None):
            if paid_done["done"]:
                return
            paid_done["done"] = True

            if auto:
                payment_var.set("UPI")
                upi_status_lbl.config(
                    text=f"✅  UPI Payment detected: Rs:{detected_amount:.2f}",
                    fg="#4CAF50")

            status_var.set("✅  PAID")
            status_lbl.config(bg="#2e7d32")
            pay_btn.config(state="disabled", bg="#555")

            payment_method = payment_var.get()

            for entry in self.cart:
                item         = entry['item']
                qty          = entry['qty']
                billing_type = entry.get('billing_type', 'REGULAR')
                item_disc    = entry.get("item_discount_pct", 0.0)
                if item in self.inventory and billing_type == 'REGULAR':
                    self.inventory[item]['stock'] -= qty
                    self.db.update_stock(item, self.inventory[item]['stock'])
                self.db.add_sale(item, qty, entry['price'], billing_type,
                                item_discount_pct=item_disc)
            try:
                save_inventory_excel(self.inventory)
            except Exception as e:
                print(f"[ExcelDB] inventory sync error in checkout: {e}")

            tax_info["payment_method"] = payment_method
            self.db.save_last_receipt(cart, total, tax_info)
            self.cart.clear()
            self._refresh_discount_entries()
            self.update_cart_display()
            self.session_tracker.track_function("checkout", success=True,
                                                details={"total": total, "payment": payment_method})

            # Small delay so user sees PAID status before popup closes
            popup.after(800, lambda: [close_popup(), self.show_print_preview(cart, total, tax_info)])

        # ── UPI auto-detect callback (called from monitor thread) ─
        def on_upi_payment(amount):
            if abs(round(amount, 2) - round(total, 2)) < 0.01:
                # Must update UI from main thread
                popup.after(0, lambda: mark_paid(auto=True, detected_amount=amount))
            else:
                popup.after(0, lambda: upi_status_lbl.config(
                    text=f"⚠  UPI Rs:{amount:.2f} detected — amount mismatch",
                    fg="#FF9800"))

        # Start monitor
        monitor = UPISMSMonitor(on_payment_detected=on_upi_payment)
        monitor.start()

        # Stop monitor when popup closes
        original_close = close_popup
        def close_and_stop():
            monitor.stop()
            original_close()
        popup.protocol("WM_DELETE_WINDOW", close_and_stop)

        pay_btn = tk.Button(btn_frame, text="✅  Mark as Paid",
                            command=lambda: mark_paid(auto=False),
                            bg="#2e7d32", fg="white", font=("Arial", 12, "bold"),
                            pady=10, cursor="hand2")
        pay_btn.pack(side="left", expand=True, fill="x", padx=(0, 6))
        tk.Button(btn_frame, text="Cancel", command=close_and_stop,
                bg="#c62828", fg="white", font=("Arial", 12, "bold"),
                pady=10, cursor="hand2").pack(side="left", expand=True, fill="x")
    # ══════════════════════════════════════════════════════
    # ADD INVENTORY ITEM — responsive grid layout (no fixed x/y)
    # ══════════════════════════════════════════════════════
    def add_inventory_item(self):
        popup, frame, close_popup = self._rounded_popup(500, 500, bg_color="#1e1e1e",
                                                         border_color="#4CAF50")
        tk.Label(frame, text="Enter Item Details", font=("Arial", 14, "bold"),
                bg="#1e1e1e", fg="white").pack(pady=10)
 
        item_var    = tk.StringVar()
        price_var   = tk.DoubleVar(value="")
        stock_var   = tk.IntVar(value="")
        barcode_var = tk.StringVar()
 
        # ── Fields grid ──────────────────────────────────────
        fields_frame = tk.Frame(frame, bg="#1e1e1e")
        fields_frame.pack(fill="both", expand=True, padx=20, pady=5)
        fields_frame.columnconfigure(1, weight=1)
 
        field_defs = [
            ("Barcode:",    barcode_var, False),
            ("Item Name:",  item_var,    False),
            ("Price:",      price_var,   False),
            ("Stock:",      stock_var,   False),
        ]
        entry_widgets = []
        for row_idx, (lbl_text, var, _) in enumerate(field_defs):
            tk.Label(fields_frame, text=lbl_text, bg="#1e1e1e", fg="#4CAF50",
                     font=("Arial", 12, "bold"), anchor="w").grid(
                row=row_idx, column=0, sticky="w", pady=10, padx=(0, 12))
            e = tk.Entry(fields_frame, textvariable=var, font=("Arial", 15),
                         bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                         insertbackground="white", bd=0)
            e.grid(row=row_idx, column=1, sticky="ew", pady=10, ipady=4)
            entry_widgets.append(e)
 
        barcode_entry = entry_widgets[0]
        barcode_entry.focus_set()
 
        def confirm_add():
            try:
                item    = item_var.get().strip()
                price   = price_var.get()
                stock   = stock_var.get()
                barcode = barcode_var.get().strip() or None
                if not item:
                    messagebox.showwarning("Warning", "Please fill in all fields!", parent=popup); return
                if price <= 0 or stock < 0:
                    messagebox.showwarning("Warning",
                        "Price must be positive and stock non-negative!", parent=popup); return
                if item in self.inventory:
                    messagebox.showerror("Error", "Item already exists! Use Update Item instead.",
                                         parent=popup); return
                self.inventory[item] = {"price": price, "stock": stock, "barcode": barcode}
                self.db.add_inventory_item(item, price, stock, barcode)
                try:
                    save_inventory_excel(self.inventory)
                except Exception as e:
                    print(f"[ExcelDB] inventory sync error: {e}")
                self.update_inventory_display()
                self.session_tracker.track_function("add_inventory_item", success=True,
                    details={"item": item, "price": price, "stock": stock})
                messagebox.showinfo("Success", f"{item} added to inventory!", parent=popup)
                item_var.set(""); price_var.set(""); stock_var.set(""); barcode_var.set("")
            except Exception as e:
                self.session_tracker.track_function("add_inventory_item", success=False, error_msg=str(e))
                messagebox.showerror("Error", f"Failed to add item: {e}", parent=popup)
 
        # ── Buttons row ───────────────────────────────────────
        btn_row = tk.Frame(frame, bg="#1e1e1e")
        btn_row.pack(fill="x", padx=20, pady=(8, 10))
        tk.Button(btn_row, text="Add Item", command=confirm_add,
                  bg="#4CAF50", fg="white", font=("Arial", 12, "bold"),
                  pady=8, cursor="hand2").pack(side="left", expand=True, fill="x", padx=(0, 6))
        tk.Button(btn_row, text="Cancel", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                  pady=8, cursor="hand2").pack(side="left", expand=True, fill="x")
 
    # ══════════════════════════════════════════════════════
    # UPDATE INVENTORY ITEM — responsive grid layout (no fixed x/y)
    # ══════════════════════════════════════════════════════
    def update_inventory_item(self):
        popup, frame, close_popup = self._rounded_popup(550, 500, bg_color="#1e1e1e",
                                                         border_color="#39a9ea")
 
        # ── Search row ────────────────────────────────────────
        tk.Label(frame, text="Search Here:", font=("Arial", 12, "bold"),
                bg="#1e1e1e", fg="#39a9ea").pack(pady=(10, 2))
        search_var   = tk.StringVar()
        search_entry = tk.Entry(frame, textvariable=search_var, font=("Arial", 15),
                                bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                                insertbackground="white", bd=0)
        search_entry.pack(fill="x", padx=20, pady=(0, 8), ipady=4)
        search_entry.focus_set()
 
        # ── Fields grid ───────────────────────────────────────
        name_var  = tk.StringVar()
        price_var = tk.DoubleVar()
        PLACEHOLDER = "e.g. +10 or -5"
        stock_var = tk.StringVar(value=PLACEHOLDER)
 
        fields_frame = tk.Frame(frame, bg="#1e1e1e")
        fields_frame.pack(fill="both", expand=True, padx=20, pady=4)
        fields_frame.columnconfigure(1, weight=1)
 
        tk.Label(fields_frame, text="Item Name:", bg="#1e1e1e", fg="#39a9ea",
                 font=("Arial", 12, "bold"), anchor="w").grid(
            row=0, column=0, sticky="w", pady=10, padx=(0, 12))
        tk.Entry(fields_frame, textvariable=name_var, font=("Arial", 15),
                 bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                 insertbackground="white", bd=0).grid(
            row=0, column=1, sticky="ew", pady=10, ipady=4)
 
        tk.Label(fields_frame, text="Price:", bg="#1e1e1e", fg="#39a9ea",
                 font=("Arial", 12, "bold"), anchor="w").grid(
            row=1, column=0, sticky="w", pady=10, padx=(0, 12))
        tk.Entry(fields_frame, textvariable=price_var, font=("Arial", 15),
                 bg="#1e1e1e", fg="#ffffff", highlightthickness=2,
                 insertbackground="white", bd=0).grid(
            row=1, column=1, sticky="ew", pady=10, ipady=4)
 
        tk.Label(fields_frame, text="Stock Change (+/-):", bg="#1e1e1e", fg="#39a9ea",
                 font=("Arial", 12, "bold"), anchor="w").grid(
            row=2, column=0, sticky="w", pady=10, padx=(0, 12))
        stock_entry = tk.Entry(fields_frame, textvariable=stock_var, font=("Arial", 15),
                               bg="#1e1e1e", fg="#aaaaaa", highlightthickness=2,
                               insertbackground="white", bd=0)
        stock_entry.grid(row=2, column=1, sticky="ew", pady=10, ipady=4)
 
        def on_stock_focus_in(e):
            if stock_var.get() == PLACEHOLDER:
                stock_var.set(""); stock_entry.config(fg="#ffffff")
        def on_stock_focus_out(e):
            if not stock_var.get().strip():
                stock_var.set(PLACEHOLDER); stock_entry.config(fg="#aaaaaa")
        stock_entry.bind("<FocusIn>",  on_stock_focus_in)
        stock_entry.bind("<FocusOut>", on_stock_focus_out)
 
        current_item = {"name": "", "price": "", "stock": "", "barcode": ""}
 
        def find_item(value):
            value = value.strip()
            if not value: return None
            if value in self.inventory: return value
            for name, details in self.inventory.items():
                if details.get("barcode") == value: return name
            return None
 
        def load_item(event=None):
            item = find_item(search_var.get())
            if not item:
                messagebox.showerror("Not Found", f"'{search_var.get()}' not found!", parent=popup)
                name_var.set(""); price_var.set("")
                stock_var.set(PLACEHOLDER); stock_entry.config(fg="#aaaaaa"); return
            current_item.update({"name": item, "price": self.inventory[item]["price"],
                "stock": self.inventory[item]["stock"],
                "barcode": self.inventory[item].get("barcode", "")})
            name_var.set(current_item["name"]); price_var.set(current_item["price"])
            stock_var.set(PLACEHOLDER); stock_entry.config(fg="#aaaaaa")
 
        def save_changes():
            try:
                item = current_item["name"]
                if not item:
                    messagebox.showerror("Error", "Load an item first!", parent=popup); return
                new_name  = name_var.get().strip()
                new_price = price_var.get()
                raw = stock_var.get().strip()
                stock_change = 0 if raw == PLACEHOLDER or raw == "" else int(raw)
                if new_price < 0:
                    messagebox.showwarning("Invalid", "Price cannot be negative!", parent=popup); return
                new_stock = self.inventory[item]["stock"] + stock_change
                self.inventory[item]["price"] = new_price
                self.inventory[item]["stock"] = new_stock
                if new_name != item:
                    self.inventory[new_name] = self.inventory.pop(item)
                    self.inventory[new_name]["barcode"] = current_item["barcode"]
                self.db.update_inventory_item(new_name, new_price, self.inventory[new_name]["stock"])
                try:
                    save_inventory_excel(self.inventory)
                except Exception as e:
                    print(f"[ExcelDB] inventory sync error: {e}")
                self.session_tracker.track_function("update_inventory_item", success=True,
                    details={"item": new_name, "price": new_price, "stock_change": stock_change})
                messagebox.showinfo("Success", f"'{new_name}' updated successfully!", parent=popup)
                search_var.set(""); name_var.set(""); price_var.set("")
                stock_var.set(PLACEHOLDER); stock_entry.config(fg="#aaaaaa")
                self.update_inventory_display()
            except ValueError:
                messagebox.showerror("Invalid Input",
                    "Stock change must be a number like +10 or -5", parent=popup)
            except Exception as e:
                self.session_tracker.track_function("update_inventory_item", success=False, error_msg=str(e))
                messagebox.showerror("Error", f"Update failed: {e}", parent=popup)
 
        search_entry.bind("<Return>", load_item)
 
        # ── Buttons row ───────────────────────────────────────
        btn_row = tk.Frame(frame, bg="#1e1e1e")
        btn_row.pack(fill="x", padx=20, pady=(8, 10))
        tk.Button(btn_row, text="Save Changes", command=save_changes,
                  bg="#2196F3", fg="white", font=("Arial", 12, "bold"),
                  pady=8, cursor="hand2").pack(side="left", expand=True, fill="x", padx=(0, 6))
        tk.Button(btn_row, text="Cancel", command=close_popup,
                  bg="#f44336", fg="white", font=("Arial", 12, "bold"),
                  pady=8, cursor="hand2").pack(side="left", expand=True, fill="x")
 
    def delete_inventory_item(self):
        popup, frame, close_popup = self._rounded_popup(400, 280, bg_color="#060606",
                                                         border_color="#ff4d4d")
        tk.Label(frame, text="Enter Item Name or Barcode to Delete:",
                 font=("Arial", 12, "bold"), bg="#060606", fg="#ff4d4d").pack(pady=20)
        item_var  = tk.StringVar()
        item_entry = tk.Entry(frame, textvariable=item_var, font=("Arial", 12), width=30,
                             bg="#1e1e1e", fg="white", insertbackground="white")
        item_entry.pack(pady=5); item_entry.focus_set()
        def confirm_delete():
            value = item_var.get().strip()
            if not value:
                messagebox.showerror("Error", "Please enter item name or barcode!", parent=popup); return
            item_to_delete = value if value in self.inventory else next(
                (n for n, d in self.inventory.items() if d.get("barcode") == value), None)
            if not item_to_delete:
                messagebox.showerror("Not Found", f"'{value}' not found!", parent=popup); return
            if messagebox.askyesno("Confirm", f"Delete '{item_to_delete}'?", parent=popup):
                del self.inventory[item_to_delete]
                self.db.delete_inventory_item(item_to_delete)
                try:
                    save_inventory_excel(self.inventory)
                except Exception as e:
                    print(f"[ExcelDB] inventory sync error: {e}")
                self.update_inventory_display()
                messagebox.showinfo("Deleted", f"'{item_to_delete}' deleted!", parent=popup)
                item_var.set(""); item_entry.focus_set()
        tk.Button(frame, text="Delete Item", command=confirm_delete,
                  bg="#d50000", fg="white", font=("Arial", 12, "bold")).pack(pady=20)
        tk.Button(frame, text="Cancel", command=close_popup,
                  bg="#333333", fg="white", font=("Arial", 12, "bold")).pack(pady=5)
 
    def update_inventory_display(self):
        self.inv_tree.delete(*self.inv_tree.get_children())
        for item, details in self.inventory.items():
            row_id = self.inv_tree.insert("", "end", values=(
                item, details['price'], details['stock'],
                details.get('barcode', '')))
            if details['stock'] == 0:
                self.inv_tree.item(row_id, tags=("out_of_stock",))
            elif details['stock'] < LOW_STOCK_THRESHOLD:
                self.inv_tree.item(row_id, tags=("low_stock",))
        self.inv_tree.tag_configure("low_stock",    background="#FFF3E0", foreground="#E65100")
        self.inv_tree.tag_configure("out_of_stock", background="#FFEBEE", foreground="#B71C1C")
 
    def on_closing(self):
        low = self._get_low_stock_items()
        if low:
            show_low_stock_warning(self.root, low)
        try: self.session_tracker.end_session()
        except Exception: pass
        finally: self.root.destroy()
 
 
# ═══════════════════════════════════════════════════════════════
#  LOGIN / SIGNUP
# ═══════════════════════════════════════════════════════════════
class LoginWindow:
    def __init__(self):
        self.db              = AuthDB()
        self.session_tracker = SessionTracker()
        self.root = tk.Tk()
        self.root.title("BILLSOFT Login")
        self.root.state('zoomed')
        self.root.configure(bg="#0a0a15")
        self.root.overrideredirect(True)
        self.marquee_label = tk.Label(self.root, text="Bill_Soft_Ver2.0",
                                      font=("HP Simplified", 68, "bold"),
                                      fg="#00d4ff", bg="#0a0a15")
        self.marquee_label.place(relx=0.5, rely=0.08, anchor="center")
        self.container = tk.Frame(self.root, bg="#1a1a2e", bd=0)
        self.container.place(relx=0.5, rely=0.55, anchor="center", width=450, height=540)
        self.root.bind("<Control-Shift-R>", lambda e: show_renewal_dialog(self.root))
        self.show_login()
        self.root.mainloop()
 
    def clear(self):
        for w in self.container.winfo_children(): w.destroy()
 
    def _build_auth_form(self, title, subtitle, btn_text, btn_cmd, btn_color, link_text, link_cmd):
        self.clear()
        tk.Label(self.container, text=title, font=("Segoe UI", 24, "bold"),
                 bg="#1a1a2e", fg="#00d4ff").pack(pady=(40, 10))
        tk.Label(self.container, text=subtitle, font=("Segoe UI", 11),
                 bg="#1a1a2e", fg="#888").pack(pady=(0, 30))
        for field_label, show in [("Username", ""), ("Password", "\u25cf")]:
            tk.Label(self.container, text=field_label, font=("Segoe UI", 10),
                     bg="#1a1a2e", fg="#fff", anchor="w").pack(fill="x", padx=50, pady=(10, 5))
            entry = tk.Entry(self.container, font=("Segoe UI", 13),
                             bg="#16213e", fg="white", insertbackground="#00d4ff",
                             bd=0, show=show if show else "", relief=tk.FLAT)
            entry.pack(ipady=12, fill="x", padx=50, pady=5)
            if field_label == "Username": self.username = entry
            else: self.password = entry
        tk.Button(self.container, text=btn_text, command=btn_cmd,
                  bg=btn_color, fg="#000" if btn_color == "#00d4ff" else "#fff",
                  font=("Segoe UI", 13, "bold"), bd=0, cursor="hand2",
                  relief=tk.FLAT).pack(fill="x", padx=50, pady=(30, 10), ipady=12)
        tk.Button(self.container, text=link_text, command=link_cmd,
                  bg="#1a1a2e", fg="#00d4ff", font=("Segoe UI", 11),
                  bd=0, cursor="hand2", relief=tk.FLAT).pack(pady=10)
        tk.Button(self.container, text="Exit", command=self.root.destroy,
                  bg="#1a1a2e", fg="#00d4ff", font=("Segoe UI", 18, "bold"),
                  bd=0, cursor="hand2", relief=tk.FLAT).pack()
 
    def show_login(self):
        self._build_auth_form("LOGIN", "Welcome back! Please login to continue",
                              "LOGIN", self.login, "#00d4ff",
                              "Create new account", self.show_signup)
 
    def show_signup(self):
        self._build_auth_form("CREATE ACCOUNT", "Sign up to get started",
                              "SIGN UP", self.signup, "#4CAF50",
                              "Back to login", self.show_login)
 
    def signup(self):
        try:
            user = self.username.get().strip(); pwd = self.password.get().strip()
            if not user or not pwd:
                messagebox.showerror("Error", "All fields required"); return
            if self.db.signup(user, pwd):
                messagebox.showinfo("Success", "Account created!"); self.show_login()
            else:
                messagebox.showerror("Error", "Username already exists")
        except Exception as e:
            messagebox.showerror("Error", f"Signup failed: {e}")
 
    def login(self):
        License = LicenseManager()
        try:
            user = self.username.get().strip(); pwd = self.password.get().strip()
            if not user or not pwd:
                messagebox.showwarning("Input Required", "Please enter username and password."); return
            if not self.db.login(user, pwd):
                messagebox.showerror("Error", "Invalid username or password"); return
 
            status, days_remaining = License.check_license()
 
            if status == "not_activated":
                if License.is_activated():
                    status, days_remaining = License.check_license()
                    if status == "not_activated":
                        activated = show_activation_dialog(self.root)
                        if not activated: return
                        status, days_remaining = License.check_license()
                        if status not in ("ok", "warning"):
                            messagebox.showerror("Activation Error",
                                "Activation could not be verified. Please try again."); return
                else:
                    activated = show_activation_dialog(self.root)
                    if not activated: return
                    status, days_remaining = License.check_license()
                    if status not in ("ok", "warning"):
                        messagebox.showerror("Activation Error",
                            "Activation could not be verified. Please try again."); return
 
            if status == "error":
                messagebox.showerror("License Error",
                    "Failed to create license file.\n"
                    "Please run the application as administrator or check disk permissions.")
                return
 
            if status == "tampered":
                messagebox.showwarning("Clock Tampering Detected",
                    "Unauthorized system clock modification detected.\n\n"
                    "Please renew your license to restore access.")
                show_renewal_dialog(self.root); return
 
            if status == "blocked":
                self._show_blocked_dialog(); return
 
            if status == "expired":
                self._show_expired_dialog(); return
 
            if status == "warning":
                expiry_date = License.get_expiry_date()
                messagebox.showwarning("License Expiring Soon",
                    f"Your license expires in {days_remaining} day(s)!\n"
                    f"Expiry: {expiry_date}\n\nContact the developer to renew.\n"
                    f"Your Secret Key:\n{License.get_secret_key()}")
 
            self.session_tracker.set_user(user)
            self.container.destroy(); self.marquee_label.destroy()
            app = ClothingShopApp(self.root)
            app.session_tracker = self.session_tracker
        except Exception as e:
            traceback.print_exc()
            messagebox.showerror("Login Error", f"An error occurred during login:\n\n{e}")
 
    def _show_blocked_dialog(self):
        lm         = LicenseManager()
        secret_key = lm.get_secret_key()
        W, H = 500, 480
        dlg = tk.Toplevel(self.root)
        dlg.title("License File Removed"); dlg.resizable(False, False); dlg.configure(bg="#1a1a2e")
        sw = dlg.winfo_screenwidth(); sh = dlg.winfo_screenheight()
        dlg.geometry(f"{W}x{H}+{(sw-W)//2}+{(sh-H)//2}")
        dlg.lift(); dlg.focus_force(); dlg.after(50, dlg.grab_set)
        tk.Label(dlg, text="\U0001f6ab  License File Tampered",
                 font=("Segoe UI", 18, "bold"), bg="#1a1a2e", fg="#ff4444").pack(pady=(22, 4))
        tk.Label(dlg,
                 text="The license file has been deleted or modified.\n"
                      "Access is blocked.\n\n"
                      "Enter a valid Renewal Key below to restore access,\n"
                      "or contact the developer with your Secret Key.",
                 font=("Segoe UI", 10), bg="#1a1a2e", fg="#cccccc",
                 justify="center").pack(pady=(0, 10))
        sk_frame = tk.Frame(dlg, bg="#1a1a2e"); sk_frame.pack(pady=(0, 4), padx=30, fill="x")
        tk.Label(sk_frame, text="Your Secret Key:", font=("Segoe UI", 10, "bold"),
                 bg="#1a1a2e", fg="#ffcc00").pack(anchor="w", pady=(0, 4))
        sk_row = tk.Frame(sk_frame, bg="#1a1a2e"); sk_row.pack(fill="x")
        sk_var = tk.StringVar(value=secret_key)
        tk.Entry(sk_row, textvariable=sk_var, font=("Courier", 10, "bold"),
                 bg="#0d1117", fg="#00ff99", bd=0, justify="left",
                 state="readonly", readonlybackground="#0d1117").pack(
            side=tk.LEFT, ipady=8, fill="x", expand=True, padx=(0, 6))
        def copy_sk():
            dlg.clipboard_clear(); dlg.clipboard_append(secret_key)
            copy_btn.config(text="\u2713 Copied")
            dlg.after(1500, lambda: copy_btn.config(text="Copy"))
        copy_btn = tk.Button(sk_row, text="Copy", command=copy_sk,
                             bg="#333355", fg="#fff", font=("Segoe UI", 9),
                             bd=0, padx=10, pady=4, cursor="hand2")
        copy_btn.pack(side=tk.LEFT)
        tk.Frame(dlg, bg="#2a2a4a", height=1).pack(fill="x", padx=30, pady=(12, 10))
        tk.Label(dlg, text="Enter Renewal Key to restore access:",
                 font=("Segoe UI", 10, "bold"), bg="#1a1a2e", fg="#aaaaaa").pack(pady=(0, 6))
        key_var   = tk.StringVar()
        key_entry = tk.Entry(dlg, textvariable=key_var, font=("Courier", 11),
                             width=44, bg="#16213e", fg="#00ff99",
                             insertbackground="#00ff99", bd=0, justify="center")
        key_entry.pack(ipady=10, padx=20, fill="x"); key_entry.focus_set()
        msg_label = tk.Label(dlg, text="", font=("Segoe UI", 10),
                             bg="#1a1a2e", fg="#ff4444", wraplength=440)
        msg_label.pack(pady=(6, 0))
        def attempt_renew(event=None):
            key = key_var.get().strip()
            if not key:
                msg_label.config(text="Please enter your renewal key.", fg="#ff8800"); return
            success, message = lm.renew_license(key)
            if success:
                try: messagebox.showinfo("\u2705 Access Restored",
                        f"{message}\n\nThe app will close now. Please Restart to continue.", parent=dlg)
                except Exception: pass
                try: dlg.destroy()
                except Exception: pass
            else:
                msg_label.config(text="\u274c  " + message.split("\n")[0], fg="#ff4444")
                key_var.set(""); key_entry.focus_set()
        key_entry.bind("<Return>", attempt_renew)
        btn_frame = tk.Frame(dlg, bg="#1a1a2e"); btn_frame.pack(pady=12)
        tk.Button(btn_frame, text="Restore Access", command=attempt_renew,
                  bg="#00d4ff", fg="#000", font=("Segoe UI", 12, "bold"),
                  bd=0, padx=22, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=8)
        tk.Button(btn_frame, text="Close", command=dlg.destroy,
                  bg="#333355", fg="#fff", font=("Segoe UI", 11),
                  bd=0, padx=22, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=8)
 
    def _show_expired_dialog(self):
        lm         = LicenseManager()
        secret_key = lm.get_secret_key()
        expiry     = lm.get_expiry_date()
        W, H = 500, 460
        dlg = tk.Toplevel(self.root)
        dlg.title("License Expired"); dlg.resizable(False, False); dlg.configure(bg="#1a1a2e")
        sw = dlg.winfo_screenwidth(); sh = dlg.winfo_screenheight()
        dlg.geometry(f"{W}x{H}+{(sw-W)//2}+{(sh-H)//2}")
        dlg.lift(); dlg.focus_force(); dlg.after(50, dlg.grab_set)
        tk.Label(dlg, text="\U0001f512  License Expired",
                 font=("Segoe UI", 18, "bold"), bg="#1a1a2e", fg="#ff4444").pack(pady=(22, 4))
        tk.Label(dlg,
                 text="Your license has expired.\n"
                      "Send your Secret Key to the developer to get a Renewal Key\n"
                      " Phone \U0001f4de: (+91)  75 98 70 90 83\n"
                      " Whatsapp \U0001f7e2: (+91)  75 98 70 90 83",
                 font=("Segoe UI", 10), bg="#1a1a2e", fg="#cccccc",
                 justify="center").pack(pady=(0, 12))
        sk_frame = tk.Frame(dlg, bg="#1a1a2e"); sk_frame.pack(pady=(0, 4), padx=30, fill="x")
        tk.Label(sk_frame, text="Your Secret Key:", font=("Segoe UI", 10, "bold"),
                 bg="#1a1a2e", fg="#ffcc00").pack(anchor="w", pady=(0, 4))
        sk_row = tk.Frame(sk_frame, bg="#1a1a2e"); sk_row.pack(fill="x")
        sk_var = tk.StringVar(value=secret_key)
        tk.Entry(sk_row, textvariable=sk_var, font=("Courier", 10, "bold"),
                 bg="#0d1117", fg="#00ff99", bd=0, justify="left",
                 state="readonly", readonlybackground="#0d1117").pack(
            side=tk.LEFT, ipady=8, fill="x", expand=True, padx=(0, 6))
        def copy_sk():
            dlg.clipboard_clear(); dlg.clipboard_append(secret_key)
            copy_btn.config(text="\u2713 Copied"); dlg.after(1500, lambda: copy_btn.config(text="Copy"))
        copy_btn = tk.Button(sk_row, text="Copy", command=copy_sk,
                             bg="#333355", fg="#fff", font=("Segoe UI", 9),
                             bd=0, padx=10, pady=4, cursor="hand2")
        copy_btn.pack(side=tk.LEFT)
        tk.Label(dlg, text=f"Expired on: {expiry}",
                 font=("Segoe UI", 9), bg="#1a1a2e", fg="#888888").pack(pady=(4, 0))
        tk.Frame(dlg, bg="#2a2a4a", height=1).pack(fill="x", padx=30, pady=(14, 10))
        tk.Label(dlg, text="Already have a Renewal Key? Enter it below:",
                 font=("Segoe UI", 10, "bold"), bg="#1a1a2e", fg="#aaaaaa").pack(pady=(0, 6))
        key_var   = tk.StringVar()
        key_entry = tk.Entry(dlg, textvariable=key_var, font=("Courier", 11),
                             width=44, bg="#16213e", fg="#00ff99",
                             insertbackground="#00ff99", bd=0, justify="center")
        key_entry.pack(ipady=10, padx=20, fill="x"); key_entry.focus_set()
        msg_label = tk.Label(dlg, text="", font=("Segoe UI", 10),
                             bg="#1a1a2e", fg="#ff4444", wraplength=440)
        msg_label.pack(pady=(6, 0))
        def attempt_renew(event=None):
            key = key_var.get().strip()
            if not key:
                msg_label.config(text="Please enter your renewal key.", fg="#ff8800"); return
            success, message = lm.renew_license(key)
            if success:
                try: messagebox.showinfo("\u2705 License Renewed",
                        f"{message}\n\nThe app will close now. Please Restart to continue.", parent=dlg)
                except Exception: pass
                try: dlg.destroy()
                except Exception: pass
            else:
                msg_label.config(text="\u274c  " + message.split("\n")[0], fg="#ff4444")
                key_var.set(""); key_entry.focus_set()
        key_entry.bind("<Return>", attempt_renew)
        btn_frame = tk.Frame(dlg, bg="#1a1a2e"); btn_frame.pack(pady=12)
        tk.Button(btn_frame, text="Activate License", command=attempt_renew,
                  bg="#00d4ff", fg="#000", font=("Segoe UI", 12, "bold"),
                  bd=0, padx=22, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=8)
        tk.Button(btn_frame, text="Close", command=dlg.destroy,
                  bg="#333355", fg="#fff", font=("Segoe UI", 11),
                  bd=0, padx=22, pady=10, cursor="hand2").pack(side=tk.LEFT, padx=8)
 
 
def _on_app_exit(root):
    try:
        for fname in os.listdir(_APP_HIDDEN_DIR):
            fpath = os.path.join(_APP_HIDDEN_DIR, fname)
            if os.path.isfile(fpath):
                _set_hidden(fpath)
        _set_hidden(_APP_HIDDEN_DIR)
    except Exception:
        pass
    root.destroy()
 
if __name__ == "__main__":
    show_splash()