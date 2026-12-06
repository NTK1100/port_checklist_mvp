import os
import re
import json
import shutil
import sqlite3
from datetime import datetime, timezone, timedelta
from typing import List, Dict, Any, Optional, Tuple

from auth import hash_password
from parser_engine import (
    sanitize_token,
    strip_accents,
    get_default_keyword_rules,
    invalidate_keyword_rules_cache,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "port_checklist.db")
STORAGE_ROOT = os.path.join(BASE_DIR, "storage")
SUPPLEMENTARY_SUBFOLDER = "Hồ sơ bổ sung"
TRASH_RETENTION_DAYS = 30

# ==================== BỘ CHECKLIST ĐỘNG LOADING / DISCHARGING + KIỂM DỊCH (21 MÃ) ====================

LOADING_PORT_CODES: List[str] = [
    "LOA",
    "NOA",
    "SI",
    "GENERAL_DECL",
    "SHIPS_CERTS",
    "LIST_OF_CERTS",
    "CREW_DOCS",
    "ARRIVAL_DRAFT",
    "ROB",
    "LAST_PORT_CLEARANCE",
    "VN_DECLARATION",
    "VOYAGE_MEMO",
    "STOWAGE_PLAN",
    "ANCHORAGE_REQ",
    "BERTH_PILOT_TUG_REQ",
    # PHYTOSANITARY & VETERINARY_CERT tự động thêm ở cuối nếu tích kiểm dịch
]

DISCHARGING_PORT_CODES: List[str] = [
    "LOA",
    "NOA",
    "CARGO_MANIFEST",
    "LOA_BL_AUTH",
    "BILL_OF_LADING",
    # PHYTOSANITARY & VETERINARY_CERT chèn ngay sau BILL_OF_LADING nếu tích kiểm dịch
    "STOWAGE_PLAN",
    "GENERAL_DECL",
    "SHIPS_CERTS",
    "LIST_OF_CERTS",
    "CREW_DOCS",
    "ARRIVAL_DRAFT",
    "ROB",
    "LAST_PORT_CLEARANCE",
    "VN_DECLARATION",
    "VOYAGE_MEMO",
    "MATES_RECEIPT",
    "SI",
    "ANCHORAGE_REQ",
    "BERTH_PILOT_TUG_REQ",
]

ALL_STANDARD_DOC_CODES: List[str] = [
    "LOA",
    "NOA",
    "SI",
    "CARGO_MANIFEST",
    "LOA_BL_AUTH",
    "BILL_OF_LADING",
    "PHYTOSANITARY",
    "VETERINARY_CERT",
    "STOWAGE_PLAN",
    "GENERAL_DECL",
    "SHIPS_CERTS",
    "LIST_OF_CERTS",
    "CREW_DOCS",
    "ARRIVAL_DRAFT",
    "ROB",
    "LAST_PORT_CLEARANCE",
    "VN_DECLARATION",
    "VOYAGE_MEMO",
    "ANCHORAGE_REQ",
    "BERTH_PILOT_TUG_REQ",
    "MATES_RECEIPT",
]

# Alias tương thích ngược
STANDARD_PRE_ARRIVAL_CODES: List[str] = ALL_STANDARD_DOC_CODES

DOC_TYPE_INFO: Dict[str, Dict[str, str]] = {
    "LOA": {
        "code": "LOA",
        "name": "LOA - Letter of Appointment",
        "en_name": "LOA - Letter of Appointment",
        "vn_name": "LOA - Letter of Appointment",
        "purpose_vi": "Xác nhận chỉ định đại lý tại cảng",
        "purpose_en": "Confirm agency appointment at port",
    },
    "NOA": {
        "code": "NOA",
        "name": "NOA - Notice of Arrival",
        "en_name": "NOA - Notice of Arrival",
        "vn_name": "NOA - Notice of Arrival",
        "purpose_vi": "Thông báo thời gian tàu dự kiến đến",
        "purpose_en": "Pre-arrival time & vessel notification",
    },
    "SI": {
        "code": "SI",
        "name": "SI - Shipping Instruction",
        "en_name": "SI - Shipping Instruction",
        "vn_name": "SI - Shipping Instruction",
        "purpose_vi": "Thông tin phục vụ lập vận đơn, hướng dẫn lô hàng",
        "purpose_en": "B/L preparation & shipment instructions",
    },
    "CARGO_MANIFEST": {
        "code": "CARGO_MANIFEST",
        "name": "Cargo Manifest",
        "en_name": "Cargo Manifest",
        "vn_name": "Cargo Manifest",
        "purpose_vi": "Bản lược khai chi tiết hàng hóa trên tàu",
        "purpose_en": "Detailed declaration of cargo on board",
    },
    "LOA_BL_AUTH": {
        "code": "LOA_BL_AUTH",
        "name": "LOA – Letter of Authorization (Thư ủy quyền đóng dấu B/L)",
        "en_name": "LOA – Letter of Authorization (B/L Stamping)",
        "vn_name": "LOA – Letter of Authorization (Thư ủy quyền đóng dấu B/L)",
        "purpose_vi": "Xác nhận đại lý được ủy quyền đóng dấu trên vận đơn",
        "purpose_en": "Authorization for agent to sign/stamp Bills of Lading",
    },
    "BILL_OF_LADING": {
        "code": "BILL_OF_LADING",
        "name": "B/L - Bill of Lading",
        "en_name": "B/L - Bill of Lading",
        "vn_name": "B/L - Bill of Lading",
        "purpose_vi": "Vận đơn đường biển chứng nhận quyền sở hữu hàng",
        "purpose_en": "Ocean Bill of Lading cargo title document",
    },
    "PHYTOSANITARY": {
        "code": "PHYTOSANITARY",
        "name": "Phytosanitary Certificate – Giấy chứng nhận kiểm dịch thực vật",
        "en_name": "Phytosanitary Certificate (Plant Quarantine)",
        "vn_name": "Phytosanitary Certificate – Giấy chứng nhận kiểm dịch thực vật",
        "purpose_vi": "Kiểm dịch thực vật đối với hàng nông sản / thực vật",
        "purpose_en": "Plant quarantine clearance for agricultural cargo",
    },
    "VETERINARY_CERT": {
        "code": "VETERINARY_CERT",
        "name": "Veterinary Health Certificate – Giấy chứng nhận kiểm dịch động vật",
        "en_name": "Veterinary Health Certificate (Animal Quarantine)",
        "vn_name": "Veterinary Health Certificate – Giấy chứng nhận kiểm dịch động vật",
        "purpose_vi": "Kiểm dịch động vật đối với hàng động vật / sản phẩm từ động vật",
        "purpose_en": "Veterinary quarantine clearance for animal / animal-origin cargo",
    },
    "STOWAGE_PLAN": {
        "code": "STOWAGE_PLAN",
        "name": "SP - Stowage Plan",
        "en_name": "SP - Stowage Plan",
        "vn_name": "SP - Stowage Plan",
        "purpose_vi": "Sơ đồ xếp hàng, chuẩn bị kế hoạch làm hàng",
        "purpose_en": "Cargo stowage & hold distribution plan",
    },
    "GENERAL_DECL": {
        "code": "GENERAL_DECL",
        "name": "General Declaration",
        "en_name": "General Declaration",
        "vn_name": "General Declaration",
        "purpose_vi": "Khai báo thông tin chung của tàu",
        "purpose_en": "IMO general vessel arrival/departure declaration",
    },
    "SHIPS_CERTS": {
        "code": "SHIPS_CERTS",
        "name": "Ship's Certificates (Đầy đủ 24 chứng nhận)",
        "en_name": "Ship's Certificates (Full 24 Certificates)",
        "vn_name": "Ship's Certificates (Đầy đủ 24 chứng nhận)",
        "purpose_vi": "Bản scan các giấy chứng nhận của tàu",
        "purpose_en": "Scanned statutory vessel registry, class & safety certificates",
    },
    "LIST_OF_CERTS": {
        "code": "LIST_OF_CERTS",
        "name": "List of Certificates – Excel",
        "en_name": "List of Certificates – Excel",
        "vn_name": "List of Certificates – Excel",
        "purpose_vi": "Tổng hợp danh sách giấy chứng nhận",
        "purpose_en": "Consolidated certificate validity register",
    },
    "CREW_DOCS": {
        "code": "CREW_DOCS",
        "name": "Crew Documents – Passport & Certificates (COC, GOC/GMDSS, SSO...)",
        "en_name": "Crew Documents – Passport & Certificates (COC, GOC/GMDSS, SSO...)",
        "vn_name": "Crew Documents – Passport & Certificates (COC, GOC/GMDSS, SSO...)",
        "purpose_vi": "Hộ chiếu và chứng chỉ chuyên môn, an toàn, an ninh thuyền viên",
        "purpose_en": "Crew passports and competency, safety & security certificates",
    },
    "ARRIVAL_DRAFT": {
        "code": "ARRIVAL_DRAFT",
        "name": "Estimated Arrival Draft",
        "en_name": "Estimated Arrival Draft",
        "vn_name": "Estimated Arrival Draft",
        "purpose_vi": "Mớn nước dự kiến khi tàu đến",
        "purpose_en": "Expected arrival draft forward & aft",
    },
    "ROB": {
        "code": "ROB",
        "name": "ROB (FO/DO/FW)",
        "en_name": "ROB (FO/DO/FW)",
        "vn_name": "ROB (FO/DO/FW)",
        "purpose_vi": "Lượng nhiên liệu FO, dầu DO và nước ngọt còn lại",
        "purpose_en": "Remaining On Board fuel oil, diesel oil & fresh water",
    },
    "LAST_PORT_CLEARANCE": {
        "code": "LAST_PORT_CLEARANCE",
        "name": "Last Port Clearance",
        "en_name": "Last Port Clearance",
        "vn_name": "Last Port Clearance",
        "purpose_vi": "Giấy phép rời cảng trước đó",
        "purpose_en": "Port clearance certificate from previous port",
    },
    "VN_DECLARATION": {
        "code": "VN_DECLARATION",
        "name": "Vietnam – Declaration Form",
        "en_name": "Vietnam – Declaration Form",
        "vn_name": "Vietnam – Declaration Form",
        "purpose_vi": "Khai báo theo quy định cảng Việt Nam",
        "purpose_en": "Mandatory Vietnamese port authority forms",
    },
    "VOYAGE_MEMO": {
        "code": "VOYAGE_MEMO",
        "name": "Voyage Memo",
        "en_name": "Voyage Memo",
        "vn_name": "Voyage Memo",
        "purpose_vi": "Thông tin hành trình phục vụ phối hợp nghiệp vụ",
        "purpose_en": "Voyage itinerary & port-call rotation memo",
    },
    "ANCHORAGE_REQ": {
        "code": "ANCHORAGE_REQ",
        "name": "Công văn xin neo",
        "en_name": "Anchorage Application",
        "vn_name": "Công văn xin neo",
        "purpose_vi": "Đề nghị chấp thuận vị trí/kế hoạch neo đậu tàu",
        "purpose_en": "Request for vessel anchorage position and approval",
    },
    "BERTH_PILOT_TUG_REQ": {
        "code": "BERTH_PILOT_TUG_REQ",
        "name": "Yêu cầu cầu bến, hoa tiêu và tàu lai",
        "en_name": "Berth, Pilotage & Tugboat Request",
        "vn_name": "Yêu cầu cầu bến, hoa tiêu và tàu lai",
        "purpose_vi": "Đăng ký bố trí cầu bến, hoa tiêu/tàu lai điều động cập cảng",
        "purpose_en": "Berthing, inward pilotage and tugboat coordination request",
    },
    "MATES_RECEIPT": {
        "code": "MATES_RECEIPT",
        "name": "Mate’s Receipt",
        "en_name": "Mate’s Receipt",
        "vn_name": "Mate’s Receipt",
        "purpose_vi": "Biên lai thuyền phó xác nhận hàng hóa thực tế",
        "purpose_en": "Mate’s receipt confirming cargo condition & quantity",
    },
    "SUPPLEMENTARY": {
        "code": "SUPPLEMENTARY",
        "name": "Supplementary Docs",
        "en_name": "Supplementary Docs",
        "vn_name": "Hồ sơ bổ sung",
        "purpose_vi": "Chứng từ bổ sung lưu tại Drive/Hồ sơ bổ sung/",
        "purpose_en": "Additional documents saved in Drive/Hồ sơ bổ sung/",
    },
    "UNCLASSIFIED": {
        "code": "UNCLASSIFIED",
        "name": "Out-of-Checklist Document",
        "en_name": "Out-of-Checklist Document",
        "vn_name": "Chứng từ ngoài checklist tiêu chuẩn",
        "purpose_vi": "Chờ xác nhận phân loại hoặc lưu Hồ sơ bổ sung",
        "purpose_en": "Pending classification or save as supplementary",
    },
}

PORT_OPERATIONS: Dict[str, Dict[str, str]] = {
    "LOADING_PORT": {
        "code": "LOADING_PORT",
        "label": "Cảng xếp hàng",
        "en_label": "Loading Port",
    },
    "DISCHARGING_PORT": {
        "code": "DISCHARGING_PORT",
        "label": "Cảng dỡ hàng",
        "en_label": "Discharging Port",
    },
}


def normalize_port_operation(op_input: Optional[str]) -> str:
    if not op_input:
        return "LOADING_PORT"
    val = op_input.strip().upper()
    if val in PORT_OPERATIONS:
        return val
    if "DISCHARG" in val or "DỠ" in val or "DO HANG" in val or "UNLOAD" in val:
        return "DISCHARGING_PORT"
    return "LOADING_PORT"


RESERVED_DOC_CODES = {"ADDITIONAL_DOC", "UNCLASSIFIED", "SUPPLEMENTARY"}
VALID_CONDITION_TYPES = {"NONE", "AGRICULTURAL", "ANIMAL"}

# Thứ tự sort_order mặc định cho 21 mã chuẩn hệ thống (khớp chính xác Discharging order)
DEFAULT_SYSTEM_SORT_ORDERS: Dict[str, int] = {
    "LOA": 10,
    "NOA": 20,
    "CARGO_MANIFEST": 30,
    "LOA_BL_AUTH": 40,
    "BILL_OF_LADING": 50,
    "PHYTOSANITARY": 60,
    "VETERINARY_CERT": 70,
    "STOWAGE_PLAN": 80,
    "GENERAL_DECL": 90,
    "SHIPS_CERTS": 100,
    "LIST_OF_CERTS": 110,
    "CREW_DOCS": 120,
    "ARRIVAL_DRAFT": 130,
    "ROB": 140,
    "LAST_PORT_CLEARANCE": 150,
    "VN_DECLARATION": 160,
    "VOYAGE_MEMO": 170,
    "MATES_RECEIPT": 180,
    "SI": 190,
    "ANCHORAGE_REQ": 200,
    "BERTH_PILOT_TUG_REQ": 210,
}

# Thứ tự hiển thị quen thuộc cho Loading Port với các mã hệ thống chưa đổi sort_order
_LOADING_DEFAULT_ORDER_OVERRIDE: Dict[str, int] = {
    "SI": 25,
    "STOWAGE_PLAN": 175,
    "PHYTOSANITARY": 215,
    "VETERINARY_CERT": 216,
}

DEFAULT_SYSTEM_DOC_TYPES: List[Dict[str, Any]] = [
    {
        "code": code,
        "name": DOC_TYPE_INFO[code]["vn_name"],
        "description": DOC_TYPE_INFO[code]["purpose_vi"],
        "apply_loading": 1 if (code in LOADING_PORT_CODES or code in ("PHYTOSANITARY", "VETERINARY_CERT")) else 0,
        "apply_discharging": 1 if (code in DISCHARGING_PORT_CODES or code in ("PHYTOSANITARY", "VETERINARY_CERT")) else 0,
        "condition_type": "AGRICULTURAL" if code == "PHYTOSANITARY" else ("ANIMAL" if code == "VETERINARY_CERT" else "NONE"),
        "sort_order": DEFAULT_SYSTEM_SORT_ORDERS[code],
        "is_system": 1,
        "is_active": 1,
    }
    for code in sorted(ALL_STANDARD_DOC_CODES, key=lambda c: DEFAULT_SYSTEM_SORT_ORDERS[c])
]

# Từ khóa mặc định bắt buộc hợp nhất an toàn vào DB cũ (không ghi đè mất từ khóa người dùng đã thêm)
SAFE_MERGE_DEFAULT_KEYWORDS: Dict[str, Dict[str, List[str]]] = {
    "STOWAGE_PLAN": {
        "primary_keywords": ["CARGO PLAN", "BAY PLAN", "HATCH PLAN"],
        "secondary_keywords": ["HOLD NO", "W.B.T.F"],
        "exclude_keywords": [],
    }
}


def normalize_doc_code(raw_code: str) -> str:
    """Chuẩn hóa mã chứng từ: IN HOA, thay khoảng trắng/dấu gạch ngang thành '_', chỉ giữ A-Z, 0-9, '_'."""
    base = strip_accents(raw_code or "")
    cleaned = re.sub(r"[\s\-]+", "_", base)
    cleaned = re.sub(r"[^A-Z0-9_]", "", cleaned)
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    return cleaned


def _vessel_matches_doc_type(
    port_operation: str,
    is_agricultural: bool,
    is_animal_product: bool,
    dt_row: Dict[str, Any],
) -> bool:
    op = normalize_port_operation(port_operation)
    if op == "DISCHARGING_PORT":
        if not int(dt_row.get("apply_discharging") or 0):
            return False
    else:
        if not int(dt_row.get("apply_loading") or 0):
            return False

    cond = str(dt_row.get("condition_type") or "NONE").strip().upper()
    if cond == "AGRICULTURAL":
        return bool(is_agricultural)
    if cond == "ANIMAL":
        return bool(is_animal_product)
    return True


def _doc_type_sort_key_for_port(dt_row: Dict[str, Any], port_operation: str) -> Tuple[int, str]:
    code = str(dt_row["code"])
    so = int(dt_row.get("sort_order") if dt_row.get("sort_order") is not None else 100)
    if (
        normalize_port_operation(port_operation) == "LOADING_PORT"
        and int(dt_row.get("is_system") or 0) == 1
        and code in _LOADING_DEFAULT_ORDER_OVERRIDE
        and so == DEFAULT_SYSTEM_SORT_ORDERS.get(code)
    ):
        return (_LOADING_DEFAULT_ORDER_OVERRIDE[code], code)
    return (so, code)


def _fetch_active_document_type_rows(conn: Optional[sqlite3.Connection] = None) -> List[Dict[str, Any]]:
    """Đọc toàn bộ mã chuẩn đang hoạt động từ bảng document_types (fallback về mặc định nếu bảng chưa tạo)."""
    should_close = False
    try:
        if conn is None:
            if not os.path.exists(DB_PATH):
                return [dict(x) for x in DEFAULT_SYSTEM_DOC_TYPES]
            conn = get_connection()
            should_close = True
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='document_types'")
        if not cur.fetchone():
            return [dict(x) for x in DEFAULT_SYSTEM_DOC_TYPES]
        cur.execute("SELECT * FROM document_types WHERE is_active = 1 ORDER BY sort_order ASC, code ASC")
        rows = [dict(r) for r in cur.fetchall()]
        return rows if rows else [dict(x) for x in DEFAULT_SYSTEM_DOC_TYPES]
    except Exception:
        return [dict(x) for x in DEFAULT_SYSTEM_DOC_TYPES]
    finally:
        if should_close and conn is not None:
            conn.close()


def get_document_type_map(
    include_special: bool = True,
    conn: Optional[sqlite3.Connection] = None,
) -> Dict[str, Dict[str, Any]]:
    """Trả về bản đồ thông tin đầy đủ của tất cả mã chuẩn động (SQLite) + SUPPLEMENTARY/UNCLASSIFIED."""
    rows = _fetch_active_document_type_rows(conn=conn)
    out: Dict[str, Dict[str, Any]] = {}
    for r in rows:
        code = str(r["code"]).strip().upper()
        sys_meta = DOC_TYPE_INFO.get(code, {})
        name_val = str(r.get("name") or sys_meta.get("vn_name") or code)
        desc_val = str(r.get("description") if r.get("description") is not None else sys_meta.get("purpose_vi", ""))
        out[code] = {
            "code": code,
            "name": name_val,
            "vn_name": name_val,
            "en_name": sys_meta.get("en_name") if (int(r.get("is_system") or 0) == 1 and name_val == sys_meta.get("vn_name")) else name_val,
            "purpose_vi": desc_val,
            "purpose_en": sys_meta.get("purpose_en") if (int(r.get("is_system") or 0) == 1 and desc_val == sys_meta.get("purpose_vi")) else desc_val,
            "description": desc_val,
            "apply_loading": bool(int(r.get("apply_loading") or 0)),
            "apply_discharging": bool(int(r.get("apply_discharging") or 0)),
            "condition_type": str(r.get("condition_type") or "NONE").upper(),
            "sort_order": int(r.get("sort_order") if r.get("sort_order") is not None else 100),
            "is_system": bool(int(r.get("is_system") or 0)),
            "is_active": bool(int(r.get("is_active") if r.get("is_active") is not None else 1)),
            "created_by": str(r.get("created_by") or "system"),
            "updated_at": str(r.get("updated_at") or ""),
        }
    if include_special:
        for special_code in ("SUPPLEMENTARY", "UNCLASSIFIED"):
            if special_code not in out:
                out[special_code] = dict(DOC_TYPE_INFO[special_code])
    return out


def get_active_standard_doc_codes(conn: Optional[sqlite3.Connection] = None) -> List[str]:
    """Trả về danh sách toàn bộ mã chứng từ chuẩn đang hoạt động (gồm 21 mã hệ thống + mã Admin tạo thêm)."""
    return [str(r["code"]).strip().upper() for r in _fetch_active_document_type_rows(conn=conn)]


def get_checklist_codes_for_vessel(
    port_operation: str,
    is_agricultural: bool = False,
    is_animal_product: bool = False,
    conn: Optional[sqlite3.Connection] = None,
) -> List[str]:
    """
    Sinh danh sách mã chứng từ động hoàn toàn từ bảng SQLite `document_types`
    theo (port_operation: LOADING_PORT / DISCHARGING_PORT, is_agricultural, is_animal_product, sort_order).
    """
    op = normalize_port_operation(port_operation)
    rows = _fetch_active_document_type_rows(conn=conn)
    matched = [
        r
        for r in rows
        if _vessel_matches_doc_type(op, bool(is_agricultural), bool(is_animal_product), r)
    ]
    matched.sort(key=lambda r: _doc_type_sort_key_for_port(r, op))
    return [str(r["code"]).strip().upper() for r in matched]


def _build_checklist_meta(
    port_operation: str,
    is_agricultural: bool = False,
    is_animal_product: bool = False,
    conn: Optional[sqlite3.Connection] = None,
) -> List[Dict[str, Any]]:
    codes = get_checklist_codes_for_vessel(port_operation, is_agricultural, is_animal_product, conn=conn)
    dt_map = get_document_type_map(include_special=False, conn=conn)
    return [
        {
            "doc_type": code,
            "doc_name": dt_map.get(code, {}).get("vn_name", code),
            "en_name": dt_map.get(code, {}).get("en_name", code),
            "purpose_vi": dt_map.get(code, {}).get("purpose_vi", ""),
            "purpose_en": dt_map.get(code, {}).get("purpose_en", ""),
            "requires_count_match": 0,
        }
        for code in codes
    ]


VESSEL_TYPES: Dict[str, Dict[str, Any]] = {
    "BULK_CARRIER": {
        "code": "BULK_CARRIER",
        "label": "Hàng rời",
        "en_label": "Bulk Cargo",
    },
    "EQUIPMENT_CARGO": {
        "code": "EQUIPMENT_CARGO",
        "label": "Hàng thiết bị",
        "en_label": "Equipment / Project Cargo",
    },
    "BAGGED_CARGO": {
        "code": "BAGGED_CARGO",
        "label": "Hàng đóng bao",
        "en_label": "Bagged Cargo",
    },
}

CARGO_TYPES = VESSEL_TYPES

DEFAULT_USERS = [
    {
        "username": "admin",
        "full_name": "Quản trị viên Hệ thống",
        "password": "Admin@123",
        "role": "ADMIN",
    },
    {
        "username": "sgcl_member",
        "full_name": "Thành viên SGCL",
        "password": "Sgcl@123",
        "role": "SGCL",
    },
]


def now_utc_iso() -> str:
    """Trả về thời gian chuẩn UTC ISO-8601 (suffix Z) để đồng nhất trên Windows & Linux Render."""
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def format_timestamp_tz(ts_str: str, tz_offset_hours: float = 7.0, include_seconds: bool = False) -> str:
    """Chuyển đổi chuỗi timestamp (UTC ISO hoặc chuỗi cũ) sang múi giờ chỉ định (mặc định GMT+7)."""
    if not ts_str:
        return ""
    raw = ts_str.strip()
    dt_utc: Optional[datetime] = None

    try:
        if raw.endswith("Z"):
            clean = raw[:-1].replace("T", " ")
            fmt = "%Y-%m-%d %H:%M:%S" if len(clean) >= 19 else "%Y-%m-%d %H:%M"
            dt_utc = datetime.strptime(clean[:19], fmt).replace(tzinfo=timezone.utc)
        elif re.search(r"[+\-]\d{2}:\d{2}$", raw):
            dt_utc = datetime.fromisoformat(raw.replace(" ", "T")).astimezone(timezone.utc)
        else:
            clean = raw.replace("T", " ")
            fmt = "%Y-%m-%d %H:%M:%S" if len(clean) >= 19 else "%Y-%m-%d %H:%M"
            dt_local = datetime.strptime(clean[:19], fmt).replace(tzinfo=timezone(timedelta(hours=7)))
            dt_utc = dt_local.astimezone(timezone.utc)
    except Exception:
        return raw

    target_tz = timezone(timedelta(hours=float(tz_offset_hours)))
    dt_target = dt_utc.astimezone(target_tz)
    return dt_target.strftime("%Y-%m-%d %H:%M:%S" if include_seconds else "%Y-%m-%d %H:%M")


def normalize_vessel_type(vessel_type_input: str) -> str:
    if not vessel_type_input:
        return "BULK_CARRIER"
    val = vessel_type_input.strip()
    if val in VESSEL_TYPES:
        return val
    val_upper = val.upper()
    if "EQUIPMENT" in val_upper or "PROJECT" in val_upper or "THIẾT BỊ" in val_upper or "THIET BI" in val_upper or "CONTAINER" in val_upper:
        return "EQUIPMENT_CARGO"
    if "BAGGED" in val_upper or "ĐÓNG BAO" in val_upper or "DONG BAO" in val_upper or "DOMESTIC" in val_upper or "NỘI ĐỊA" in val_upper:
        return "BAGGED_CARGO"
    if "BULK" in val_upper or "HÀNG RỜI" in val_upper or "HANG ROI" in val_upper:
        return "BULK_CARRIER"
    return "BULK_CARRIER"


def sanitize_sub_folder(sub_folder: str) -> str:
    clean = (sub_folder or "").strip().strip("/\\")
    if clean == SUPPLEMENTARY_SUBFOLDER:
        return SUPPLEMENTARY_SUBFOLDER
    return ""


def extract_date_str(eta_str: str) -> str:
    if eta_str:
        raw = eta_str.strip()
        if raw.endswith("Z") or re.search(r"[+\-]\d{2}:\d{2}$", raw):
            converted = format_timestamp_tz(raw, 7.0, include_seconds=False)
            if len(converted) >= 10:
                return converted[:10]
        m = re.search(r"(\d{4}-\d{2}-\d{2})", raw)
        if m:
            return m.group(1)
        m2 = re.search(r"(\d{2})/(\d{2})/(\d{4})", raw)
        if m2:
            return f"{m2.group(3)}-{m2.group(2)}-{m2.group(1)}"
    return datetime.now(timezone(timedelta(hours=7))).strftime("%Y-%m-%d")


def get_connection() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    return conn


def _sync_vessel_checklist_rows(
    cursor: sqlite3.Cursor,
    vessel_id: int,
    port_operation: str,
    is_agricultural: bool,
    is_animal_product: bool = False,
    preserve_non_matching_with_files: bool = False,
) -> None:
    """Đồng bộ bảng checklist_items theo document_types động và (port_operation, is_agricultural, is_animal_product), bảo toàn is_manual_verified."""
    cursor.execute("SELECT doc_type, doc_name, is_manual_verified FROM checklist_items WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    old_rows = [dict(r) for r in cursor.fetchall()]
    verified_map: Dict[str, int] = {}
    for r in old_rows:
        dt = r["doc_type"]
        if dt == "MANIFEST":
            dt = "CARGO_MANIFEST"
        elif dt == "BL":
            dt = "BILL_OF_LADING"
        elif dt == "PORT_CLEARANCE":
            dt = "LAST_PORT_CLEARANCE"
        elif dt == "CREW_LICENSES":
            dt = "CREW_DOCS"
        elif dt == "PILOTAGE_INWARD":
            dt = "BERTH_PILOT_TUG_REQ"
        verified_map[dt] = max(verified_map.get(dt, 0), int(r.get("is_manual_verified") or 0))

    target_items = _build_checklist_meta(port_operation, is_agricultural, is_animal_product, conn=cursor.connection)
    target_codes = [it["doc_type"] for it in target_items]

    if preserve_non_matching_with_files:
        dt_map = get_document_type_map(include_special=False, conn=cursor.connection)
        target_set = set(target_codes)
        for r in old_rows:
            dt = r["doc_type"]
            if dt in target_set or dt not in dt_map:
                continue
            cursor.execute(
                "SELECT COUNT(*) AS cnt FROM uploaded_files WHERE vessel_id = ? AND doc_type = ? AND deleted_at IS NULL",
                (vessel_id, dt),
            )
            if int(cursor.fetchone()["cnt"] or 0) > 0:
                target_items.append(
                    {
                        "doc_type": dt,
                        "doc_name": dt_map[dt]["vn_name"],
                        "en_name": dt_map[dt]["en_name"],
                        "purpose_vi": dt_map[dt]["purpose_vi"],
                        "purpose_en": dt_map[dt]["purpose_en"],
                        "requires_count_match": 0,
                    }
                )
                target_codes.append(dt)
                target_set.add(dt)

    existing_codes = [r["doc_type"] for r in old_rows]
    existing_names = {r["doc_type"]: r["doc_name"] for r in old_rows}
    if existing_codes == target_codes:
        for it in target_items:
            if existing_names.get(it["doc_type"]) != it["doc_name"]:
                cursor.execute(
                    "UPDATE checklist_items SET doc_name = ? WHERE vessel_id = ? AND doc_type = ?",
                    (it["doc_name"], vessel_id, it["doc_type"]),
                )
        return

    cursor.execute("DELETE FROM checklist_items WHERE vessel_id = ?", (vessel_id,))
    for item in target_items:
        mv = verified_map.get(item["doc_type"], 0)
        cursor.execute(
            """
            INSERT INTO checklist_items (
                vessel_id, doc_type, doc_name, is_required,
                requires_count_match, expected_count, actual_count,
                file_count, status, note, is_manual_verified
            ) VALUES (?, ?, ?, 1, 0, 0, 0, 0, 'MISSING', '✕ Chưa nộp', ?)
            """,
            (vessel_id, item["doc_type"], item["doc_name"], mv),
        )


def _migrate_legacy_data_if_needed() -> None:
    """
    Nâng cấp mượt dữ liệu DB cũ (khi chạy lại hoặc khôi phục từ Drive):
    1. Chuyển toàn bộ user role cũ (OPS, VIEWER, khác) sang 'SGCL' (giữ nguyên ADMIN).
    2. Chuẩn hóa tên doc_type cũ trong uploaded_files nếu tương ứng mã mới (bao gồm CREW_LICENSES -> CREW_DOCS, PILOTAGE_INWARD -> BERTH_PILOT_TUG_REQ).
    3. Đồng bộ checklist_items cho từng tàu theo port_operation, is_agricultural & is_animal_product hiện tại.
    """
    conn = get_connection()
    cursor = conn.cursor()

    # 1. Migrate phân quyền về đúng 2 vai trò ADMIN & SGCL
    cursor.execute("UPDATE users SET role = 'SGCL' WHERE UPPER(role) NOT IN ('ADMIN', 'SGCL')")

    # 2. Chuẩn hóa doc_type cũ -> mã mới tương ứng
    cursor.execute("UPDATE uploaded_files SET doc_type = 'CARGO_MANIFEST' WHERE doc_type = 'MANIFEST'")
    cursor.execute("UPDATE uploaded_files SET doc_type = 'BILL_OF_LADING' WHERE doc_type = 'BL'")
    cursor.execute("UPDATE uploaded_files SET doc_type = 'LAST_PORT_CLEARANCE' WHERE doc_type = 'PORT_CLEARANCE'")
    cursor.execute("UPDATE uploaded_files SET doc_type = 'CREW_DOCS' WHERE doc_type = 'CREW_LICENSES'")
    cursor.execute("UPDATE uploaded_files SET doc_type = 'BERTH_PILOT_TUG_REQ' WHERE doc_type = 'PILOTAGE_INWARD'")

    # 3. Đồng bộ checklist từng tàu & chuẩn hóa vessel_type (Loại hàng), port_operation
    cursor.execute("SELECT id, vessel_type, vessel_type_label, port_operation, is_agricultural, is_animal_product FROM vessels")
    vessel_rows = [dict(r) for r in cursor.fetchall()]
    vessels_to_recalc: List[int] = []

    for v in vessel_rows:
        vid = v["id"]
        norm_type = normalize_vessel_type(v["vessel_type"])
        v_info = VESSEL_TYPES[norm_type]
        norm_op = normalize_port_operation(v.get("port_operation"))
        is_agri = bool(v.get("is_agricultural"))
        is_animal = bool(v.get("is_animal_product"))

        if v["vessel_type"] != norm_type or v["vessel_type_label"] != v_info["label"] or v.get("port_operation") != norm_op:
            cursor.execute(
                "UPDATE vessels SET vessel_type = ?, vessel_type_label = ?, port_operation = ? WHERE id = ?",
                (norm_type, v_info["label"], norm_op, vid),
            )

        cursor.execute("SELECT doc_type FROM checklist_items WHERE vessel_id = ? ORDER BY id ASC", (vid,))
        existing_codes = [r["doc_type"] for r in cursor.fetchall()]
        expected_codes = get_checklist_codes_for_vessel(norm_op, is_agri, is_animal, conn=conn)
        if existing_codes != expected_codes:
            _sync_vessel_checklist_rows(
                cursor,
                vid,
                norm_op,
                is_agri,
                is_animal,
                preserve_non_matching_with_files=True,
            )
            vessels_to_recalc.append(vid)

    conn.commit()
    conn.close()

    for vid in vessels_to_recalc:
        recalculate_vessel_status(vid)


def init_db() -> None:
    """Khởi tạo các bảng SQLite, migrate cột mới an toàn & seed 2 user mặc định (admin, sgcl_member)."""
    os.makedirs(STORAGE_ROOT, exist_ok=True)
    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            full_name TEXT NOT NULL,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL,
            is_active INTEGER DEFAULT 1,
            created_at TEXT NOT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS audit_logs (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            timestamp TEXT NOT NULL,
            username TEXT NOT NULL,
            role TEXT NOT NULL,
            action TEXT NOT NULL,
            details TEXT NOT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS vessels (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            vessel_name TEXT NOT NULL,
            voyage_no TEXT NOT NULL,
            eta TEXT NOT NULL,
            eta_date TEXT NOT NULL,
            vessel_type TEXT NOT NULL,
            vessel_type_label TEXT NOT NULL,
            storage_folder TEXT NOT NULL,
            expected_bl_count INTEGER DEFAULT 0,
            status_color TEXT DEFAULT 'RED',
            status_summary TEXT DEFAULT 'Chưa có chứng từ',
            created_at TEXT NOT NULL,
            gdrive_folder_id TEXT DEFAULT '',
            gdrive_folder_url TEXT DEFAULT '',
            port_operation TEXT DEFAULT 'LOADING_PORT',
            port_name TEXT DEFAULT '',
            cargo_info TEXT DEFAULT '',
            sub_agent TEXT DEFAULT '',
            boarding_agent TEXT DEFAULT '',
            is_agricultural INTEGER DEFAULT 0,
            is_animal_product INTEGER DEFAULT 0,
            alert_before_hours REAL DEFAULT 24.0,
            alert_enabled INTEGER DEFAULT 1,
            deleted_at TEXT DEFAULT NULL,
            deleted_by TEXT DEFAULT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS checklist_items (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            vessel_id INTEGER NOT NULL,
            doc_type TEXT NOT NULL,
            doc_name TEXT NOT NULL,
            is_required INTEGER DEFAULT 1,
            requires_count_match INTEGER DEFAULT 0,
            expected_count INTEGER DEFAULT 0,
            actual_count INTEGER DEFAULT 0,
            file_count INTEGER DEFAULT 0,
            status TEXT DEFAULT 'MISSING',
            note TEXT DEFAULT '✕ Chưa nộp',
            is_manual_verified INTEGER DEFAULT 0,
            FOREIGN KEY (vessel_id) REFERENCES vessels(id) ON DELETE CASCADE
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS uploaded_files (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            vessel_id INTEGER NOT NULL,
            original_filename TEXT NOT NULL,
            stored_filename TEXT NOT NULL,
            file_path TEXT NOT NULL,
            file_ext TEXT NOT NULL,
            file_size INTEGER DEFAULT 0,
            doc_type TEXT NOT NULL,
            detected_method TEXT DEFAULT 'CONTENT_REGEX',
            detected_keyword TEXT DEFAULT '',
            detected_vessel_name TEXT DEFAULT '',
            is_wrong_vessel INTEGER DEFAULT 0,
            error_code TEXT DEFAULT '',
            error_message TEXT DEFAULT '',
            extracted_count INTEGER DEFAULT 0,
            extracted_codes_json TEXT DEFAULT '[]',
            extracted_text_preview TEXT DEFAULT '',
            uploaded_by TEXT DEFAULT 'sgcl_member',
            uploaded_at TEXT NOT NULL,
            gdrive_file_id TEXT DEFAULT '',
            gdrive_view_url TEXT DEFAULT '',
            sync_status TEXT DEFAULT 'LOCAL',
            sub_folder TEXT DEFAULT '',
            deleted_at TEXT DEFAULT NULL,
            deleted_by TEXT DEFAULT NULL,
            FOREIGN KEY (vessel_id) REFERENCES vessels(id) ON DELETE CASCADE
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS document_types (
            code TEXT PRIMARY KEY,
            name TEXT NOT NULL,
            description TEXT NOT NULL DEFAULT '',
            apply_loading INTEGER NOT NULL DEFAULT 1,
            apply_discharging INTEGER NOT NULL DEFAULT 1,
            condition_type TEXT NOT NULL DEFAULT 'NONE',
            sort_order INTEGER NOT NULL DEFAULT 100,
            is_system INTEGER NOT NULL DEFAULT 0,
            is_active INTEGER NOT NULL DEFAULT 1,
            created_by TEXT DEFAULT 'system',
            updated_at TEXT NOT NULL
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS keyword_rules (
            doc_type TEXT PRIMARY KEY,
            primary_keywords TEXT NOT NULL DEFAULT '[]',
            secondary_keywords TEXT NOT NULL DEFAULT '[]',
            exclude_keywords TEXT NOT NULL DEFAULT '[]',
            updated_at TEXT NOT NULL,
            updated_by TEXT DEFAULT 'system'
        )
    """)

    # Migration an toàn các cột bổ sung cho DB cũ (không làm mất dữ liệu)
    cursor.execute("PRAGMA table_info(vessels)")
    vessel_cols = {row["name"] for row in cursor.fetchall()}
    vessel_migrations = [
        ("gdrive_folder_id", "TEXT DEFAULT ''"),
        ("gdrive_folder_url", "TEXT DEFAULT ''"),
        ("port_operation", "TEXT DEFAULT 'LOADING_PORT'"),
        ("port_name", "TEXT DEFAULT ''"),
        ("cargo_info", "TEXT DEFAULT ''"),
        ("sub_agent", "TEXT DEFAULT ''"),
        ("boarding_agent", "TEXT DEFAULT ''"),
        ("is_agricultural", "INTEGER DEFAULT 0"),
        ("is_animal_product", "INTEGER DEFAULT 0"),
        ("alert_before_hours", "REAL DEFAULT 24.0"),
        ("alert_enabled", "INTEGER DEFAULT 1"),
        ("deleted_at", "TEXT DEFAULT NULL"),
        ("deleted_by", "TEXT DEFAULT NULL"),
    ]
    for col_name, col_def in vessel_migrations:
        if col_name not in vessel_cols:
            cursor.execute(f"ALTER TABLE vessels ADD COLUMN {col_name} {col_def}")

    cursor.execute("PRAGMA table_info(checklist_items)")
    chk_cols = {row["name"] for row in cursor.fetchall()}
    if "is_manual_verified" not in chk_cols:
        cursor.execute("ALTER TABLE checklist_items ADD COLUMN is_manual_verified INTEGER DEFAULT 0")

    cursor.execute("PRAGMA table_info(uploaded_files)")
    existing_cols = {row["name"] for row in cursor.fetchall()}
    file_migrations = [
        ("uploaded_by", "TEXT DEFAULT 'sgcl_member'"),
        ("gdrive_file_id", "TEXT DEFAULT ''"),
        ("gdrive_view_url", "TEXT DEFAULT ''"),
        ("sync_status", "TEXT DEFAULT 'LOCAL'"),
        ("sub_folder", "TEXT DEFAULT ''"),
        ("deleted_at", "TEXT DEFAULT NULL"),
        ("deleted_by", "TEXT DEFAULT NULL"),
    ]
    for col_name, col_def in file_migrations:
        if col_name not in existing_cols:
            cursor.execute(f"ALTER TABLE uploaded_files ADD COLUMN {col_name} {col_def}")

    # Seed 2 tài khoản mặc định (admin & sgcl_member)
    now_str = now_utc_iso()
    for u in DEFAULT_USERS:
        cursor.execute("SELECT id FROM users WHERE username = ?", (u["username"],))
        if not cursor.fetchone():
            cursor.execute(
                """
                INSERT INTO users (username, full_name, password_hash, role, is_active, created_at)
                VALUES (?, ?, ?, ?, 1, ?)
                """,
                (u["username"], u["full_name"], hash_password(u["password"]), u["role"], now_str),
            )

    # Seed bảng danh mục mã chuẩn động document_types (21 mã hệ thống với is_system = 1, bảo toàn dữ liệu hiện có)
    for dt_item in DEFAULT_SYSTEM_DOC_TYPES:
        cursor.execute(
            """
            INSERT OR IGNORE INTO document_types (
                code, name, description, apply_loading, apply_discharging,
                condition_type, sort_order, is_system, is_active, created_by, updated_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, 1, 1, 'system', ?)
            """,
            (
                dt_item["code"],
                dt_item["name"],
                dt_item["description"],
                dt_item["apply_loading"],
                dt_item["apply_discharging"],
                dt_item["condition_type"],
                dt_item["sort_order"],
                now_str,
            ),
        )

    # Seed / đồng bộ bảng từ khóa động keyword_rules (bảo toàn 100% quy tắc do Admin tự chỉnh)
    default_kw_rules = get_default_keyword_rules()
    for doc_code in ALL_STANDARD_DOC_CODES:
        cfg = default_kw_rules.get(doc_code, {"primary_keywords": [], "secondary_keywords": [], "exclude_keywords": []})
        p_json = json.dumps(cfg["primary_keywords"], ensure_ascii=False)
        s_json = json.dumps(cfg["secondary_keywords"], ensure_ascii=False)
        e_json = json.dumps(cfg["exclude_keywords"], ensure_ascii=False)
        cursor.execute(
            "SELECT primary_keywords, secondary_keywords, exclude_keywords, updated_by FROM keyword_rules WHERE doc_type = ?",
            (doc_code,),
        )
        existing_kr = cursor.fetchone()
        if not existing_kr:
            cursor.execute(
                """
                INSERT INTO keyword_rules (doc_type, primary_keywords, secondary_keywords, exclude_keywords, updated_at, updated_by)
                VALUES (?, ?, ?, ?, ?, 'system')
                """,
                (doc_code, p_json, s_json, e_json, now_str),
            )
        elif (existing_kr["updated_by"] or "system") == "system":
            cursor.execute(
                """
                UPDATE keyword_rules
                SET primary_keywords = ?, secondary_keywords = ?, exclude_keywords = ?
                WHERE doc_type = ? AND updated_by = 'system'
                """,
                (p_json, s_json, e_json, doc_code),
            )
        elif doc_code in SAFE_MERGE_DEFAULT_KEYWORDS:
            # Hợp nhất an toàn các từ khóa bổ sung bắt buộc vào DB cũ (KHÔNG xóa/ghi đè từ khóa Admin đã thêm)
            merge_cfg = SAFE_MERGE_DEFAULT_KEYWORDS[doc_code]
            try:
                cur_p = json.loads(existing_kr["primary_keywords"] or "[]")
                cur_s = json.loads(existing_kr["secondary_keywords"] or "[]")
                cur_e = json.loads(existing_kr["exclude_keywords"] or "[]")
            except Exception:
                cur_p, cur_s, cur_e = list(cfg["primary_keywords"]), list(cfg["secondary_keywords"]), list(cfg["exclude_keywords"])

            def _merge_missing(existing_list: List[str], required_items: List[str]) -> Tuple[List[str], bool]:
                seen_up = {str(x).strip().upper() for x in existing_list}
                out_list = list(existing_list)
                changed = False
                for req in required_items:
                    if req.strip().upper() not in seen_up:
                        out_list.append(req)
                        seen_up.add(req.strip().upper())
                        changed = True
                return out_list, changed

            new_p, ch_p = _merge_missing(cur_p, merge_cfg.get("primary_keywords", []))
            new_s, ch_s = _merge_missing(cur_s, merge_cfg.get("secondary_keywords", []))
            new_e, ch_e = _merge_missing(cur_e, merge_cfg.get("exclude_keywords", []))
            if ch_p or ch_s or ch_e:
                cursor.execute(
                    """
                    UPDATE keyword_rules
                    SET primary_keywords = ?, secondary_keywords = ?, exclude_keywords = ?
                    WHERE doc_type = ?
                    """,
                    (
                        json.dumps(new_p, ensure_ascii=False),
                        json.dumps(new_s, ensure_ascii=False),
                        json.dumps(new_e, ensure_ascii=False),
                        doc_code,
                    ),
                )

    conn.commit()
    conn.close()
    invalidate_keyword_rules_cache()

    _migrate_legacy_data_if_needed()


# ==================== USER & AUDIT LOG HELPERS ====================

def log_audit_event(username: str, role: str, action: str, details: str) -> None:
    """Ghi nhật ký bảo mật (Audit Log) theo chuẩn UTC ISO."""
    conn = get_connection()
    cursor = conn.cursor()
    now_str = now_utc_iso()
    cursor.execute(
        """
        INSERT INTO audit_logs (timestamp, username, role, action, details)
        VALUES (?, ?, ?, ?, ?)
        """,
        (now_str, username, role, action, details),
    )
    conn.commit()
    conn.close()


def get_audit_logs(limit: int = 200) -> List[Dict[str, Any]]:
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM audit_logs ORDER BY id DESC LIMIT ?", (limit,))
    rows = [dict(r) for r in cursor.fetchall()]
    conn.close()
    return rows


def get_user_by_username(username: str) -> Optional[Dict[str, Any]]:
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM users WHERE LOWER(username) = LOWER(?)", (username.strip(),))
    row = cursor.fetchone()
    conn.close()
    return dict(row) if row else None


def get_user_by_id(user_id: int) -> Optional[Dict[str, Any]]:
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM users WHERE id = ?", (user_id,))
    row = cursor.fetchone()
    conn.close()
    return dict(row) if row else None


def list_all_users() -> List[Dict[str, Any]]:
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT id, username, full_name, role, is_active, created_at FROM users ORDER BY id ASC")
    rows = [dict(r) for r in cursor.fetchall()]
    conn.close()
    return rows


def count_active_admins() -> int:
    """Đếm số lượng tài khoản ADMIN đang hoạt động (is_active = 1)."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) AS cnt FROM users WHERE UPPER(role) = 'ADMIN' AND is_active = 1")
    cnt = int(cursor.fetchone()["cnt"])
    conn.close()
    return cnt


def delete_user_by_id(user_id: int) -> bool:
    """Xóa bản ghi user trong bảng users (KHÔNG xóa cascade chứng từ đã upload hay audit_logs)."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("DELETE FROM users WHERE id = ?", (user_id,))
    deleted = cursor.rowcount > 0
    conn.commit()
    conn.close()
    return deleted


# ==================== INTERNAL STORAGE PATH HELPERS (NO PATH DISCLOSURE TO CLIENT) ====================

def _resolve_vessel_storage_dir(storage_folder: str) -> Optional[str]:
    """Chuyển đổi storage_folder tương đối sang đường dẫn tuyệt đối nằm trong STORAGE_ROOT."""
    rel_sub = re.sub(r"^(?:\./)?storage/", "", (storage_folder or "").replace("\\", "/").strip()).strip("/")
    if not rel_sub:
        return None
    root_abs = os.path.abspath(STORAGE_ROOT)
    abs_p = os.path.abspath(os.path.join(root_abs, rel_sub))
    if not abs_p.startswith(root_abs + os.sep) and abs_p != root_abs:
        return None
    return abs_p


def get_vessel_storage_abs_path(vessel_id: int) -> Optional[str]:
    """Chỉ dùng nội bộ trên Backend để lấy thư mục vật lý của tàu, tuyệt đối không trả về qua API."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT storage_folder FROM vessels WHERE id = ?", (vessel_id,))
    row = cursor.fetchone()
    conn.close()
    if not row:
        return None
    abs_p = _resolve_vessel_storage_dir(row["storage_folder"])
    if not abs_p:
        return None
    os.makedirs(abs_p, exist_ok=True)
    return abs_p


def get_vessel_folder_meta_internal(vessel_id: int) -> Dict[str, str]:
    """Lấy tên thư mục chuẩn và gdrive_folder_id phục vụ đồng bộ Google Drive."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT storage_folder, eta_date, vessel_name, gdrive_folder_id, gdrive_folder_url FROM vessels WHERE id = ?",
        (vessel_id,),
    )
    row = cursor.fetchone()
    conn.close()
    if not row:
        return {"folder_name": "UNKNOWN_VESSEL", "gdrive_folder_id": "", "gdrive_folder_url": ""}
    rel = (row["storage_folder"] or "").replace("./storage/", "").strip("/")
    folder_name = rel or f"{row['eta_date']}_{sanitize_token(row['vessel_name'])}"
    return {
        "folder_name": folder_name,
        "gdrive_folder_id": row["gdrive_folder_id"] or "",
        "gdrive_folder_url": row["gdrive_folder_url"] or "",
    }


def get_file_record_internal(file_id: int, include_deleted: bool = False) -> Optional[Dict[str, Any]]:
    """Lấy bản ghi file đầy đủ kèm đường dẫn vật lý (có hỗ trợ sub_folder Hồ sơ bổ sung)."""
    conn = get_connection()
    cursor = conn.cursor()
    if include_deleted:
        cursor.execute("SELECT * FROM uploaded_files WHERE id = ?", (file_id,))
    else:
        cursor.execute("SELECT * FROM uploaded_files WHERE id = ? AND deleted_at IS NULL", (file_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return None
    f_dict = dict(row)
    cursor.execute(
        "SELECT storage_folder, vessel_name, voyage_no, eta_date, gdrive_folder_id, deleted_at FROM vessels WHERE id = ?",
        (f_dict["vessel_id"],),
    )
    v_row = cursor.fetchone()
    conn.close()
    if v_row:
        abs_vessel = _resolve_vessel_storage_dir(v_row["storage_folder"])
        if abs_vessel:
            sub = sanitize_sub_folder(f_dict.get("sub_folder") or "")
            target_dir = os.path.join(abs_vessel, sub) if sub else abs_vessel
            f_dict["sub_folder"] = sub
            f_dict["abs_vessel_folder"] = abs_vessel
            f_dict["abs_file_path"] = os.path.abspath(
                os.path.join(target_dir, os.path.basename(f_dict["stored_filename"]))
            )
        f_dict["vessel_name"] = v_row["vessel_name"]
        f_dict["voyage_no"] = v_row["voyage_no"]
        f_dict["vessel_gdrive_folder_id"] = v_row["gdrive_folder_id"] or ""
        f_dict["vessel_deleted_at"] = v_row["deleted_at"]
        f_dict["vessel_folder_name"] = v_row["storage_folder"].replace("./storage/", "").strip("/") or (
            f"{v_row['eta_date']}_{sanitize_token(v_row['vessel_name'])}"
        )
    return f_dict


# ==================== VESSEL & CHECKLIST OPERATIONS ====================

def create_vessel(
    vessel_name: str,
    eta: str,
    vessel_type: str,
    voyage_no: str = "",
    eta_date_override: Optional[str] = None,
    port_operation: str = "LOADING_PORT",
    port_name: str = "",
    cargo_info: str = "",
    sub_agent: str = "",
    boarding_agent: str = "",
    is_agricultural: bool = False,
    is_animal_product: bool = False,
    alert_before_hours: float = 24.0,
    alert_enabled: bool = True,
) -> Dict[str, Any]:
    """Tạo tàu mới với đầy đủ metadata SGCL, ETA Alarm & tự sinh Checklist động theo Cảng xếp/dỡ + Kiểm dịch."""
    v_type_code = normalize_vessel_type(vessel_type)
    v_type_info = VESSEL_TYPES[v_type_code]
    v_op_code = normalize_port_operation(port_operation)
    is_agri_int = 1 if is_agricultural else 0
    is_animal_int = 1 if is_animal_product else 0
    try:
        alarm_hours = max(0.0, float(alert_before_hours if alert_before_hours is not None else 24.0))
    except Exception:
        alarm_hours = 24.0
    alarm_en_int = 1 if (alert_enabled is None or bool(alert_enabled)) else 0

    v_name_clean = vessel_name.strip().upper()
    voyage_clean = (voyage_no or "").strip().upper()
    eta_clean = (eta or now_utc_iso()).strip()
    eta_date = eta_date_override or extract_date_str(eta_clean)

    folder_name = f"{eta_date}_{sanitize_token(v_name_clean)}"
    rel_storage_folder = f"./storage/{folder_name}/"
    abs_storage_folder = os.path.join(STORAGE_ROOT, folder_name)
    os.makedirs(abs_storage_folder, exist_ok=True)

    now_str = now_utc_iso()

    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute(
        """
        INSERT INTO vessels (
            vessel_name, voyage_no, eta, eta_date,
            vessel_type, vessel_type_label, storage_folder,
            expected_bl_count, status_color, status_summary, created_at,
            port_operation, port_name, cargo_info, sub_agent, boarding_agent,
            is_agricultural, is_animal_product, alert_before_hours, alert_enabled
        ) VALUES (?, ?, ?, ?, ?, ?, ?, 0, 'RED', 'Chưa có chứng từ', ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            v_name_clean,
            voyage_clean,
            eta_clean,
            eta_date,
            v_type_code,
            v_type_info["label"],
            rel_storage_folder,
            now_str,
            v_op_code,
            (port_name or "").strip(),
            (cargo_info or "").strip(),
            (sub_agent or "").strip(),
            (boarding_agent or "").strip(),
            is_agri_int,
            is_animal_int,
            alarm_hours,
            alarm_en_int,
        ),
    )
    vessel_id = cursor.lastrowid

    for item in _build_checklist_meta(v_op_code, bool(is_agri_int), bool(is_animal_int), conn=conn):
        cursor.execute(
            """
            INSERT INTO checklist_items (
                vessel_id, doc_type, doc_name, is_required,
                requires_count_match, expected_count, actual_count,
                file_count, status, note, is_manual_verified
            ) VALUES (?, ?, ?, 1, 0, 0, 0, 0, 'MISSING', '✕ Chưa nộp', 0)
            """,
            (vessel_id, item["doc_type"], item["doc_name"]),
        )

    conn.commit()
    conn.close()
    return get_vessel_detail(vessel_id)


def update_vessel_info(
    vessel_id: int,
    vessel_name: str,
    eta: str,
    vessel_type: Optional[str] = None,
    port_operation: Optional[str] = None,
    port_name: Optional[str] = None,
    cargo_info: Optional[str] = None,
    sub_agent: Optional[str] = None,
    boarding_agent: Optional[str] = None,
    is_agricultural: Optional[bool] = None,
    is_animal_product: Optional[bool] = None,
    alert_before_hours: Optional[float] = None,
    alert_enabled: Optional[bool] = None,
) -> Dict[str, Any]:
    """
    Cập nhật thông tin tàu, loại hàng, ETA, metadata SGCL & báo thức.
    Nếu port_operation, is_agricultural hoặc is_animal_product thay đổi -> đồng bộ lại Checklist mà vẫn giữ nguyên các file hợp lệ đã nộp.
    """
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM vessels WHERE id = ? AND deleted_at IS NULL", (vessel_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return {}

    old_vessel = dict(row)
    v_name_clean = (vessel_name or old_vessel["vessel_name"]).strip().upper()
    eta_clean = (eta or old_vessel["eta"]).strip()
    if not eta_clean.endswith("Z"):
        eta_clean = eta_clean.replace("T", " ")
    eta_date = extract_date_str(eta_clean)
    v_type_code = normalize_vessel_type(vessel_type) if vessel_type else normalize_vessel_type(old_vessel["vessel_type"])
    v_type_info = VESSEL_TYPES[v_type_code]

    v_op_code = normalize_port_operation(port_operation) if port_operation is not None else normalize_port_operation(old_vessel.get("port_operation"))
    v_port_name = old_vessel.get("port_name", "") if port_name is None else port_name.strip()
    v_cargo_info = old_vessel.get("cargo_info", "") if cargo_info is None else cargo_info.strip()
    v_sub_agent = old_vessel.get("sub_agent", "") if sub_agent is None else sub_agent.strip()
    v_boarding_agent = old_vessel.get("boarding_agent", "") if boarding_agent is None else boarding_agent.strip()
    v_is_agri = int(bool(is_agricultural)) if is_agricultural is not None else int(bool(old_vessel.get("is_agricultural")))
    v_is_animal = int(bool(is_animal_product)) if is_animal_product is not None else int(bool(old_vessel.get("is_animal_product")))

    if alert_before_hours is not None:
        try:
            v_alarm_hours = max(0.0, float(alert_before_hours))
        except Exception:
            v_alarm_hours = float(old_vessel.get("alert_before_hours") if old_vessel.get("alert_before_hours") is not None else 24.0)
    else:
        v_alarm_hours = float(old_vessel.get("alert_before_hours") if old_vessel.get("alert_before_hours") is not None else 24.0)

    v_alarm_enabled = int(bool(alert_enabled)) if alert_enabled is not None else int(
        old_vessel.get("alert_enabled") if old_vessel.get("alert_enabled") is not None else 1
    )

    old_folder_meta = get_vessel_folder_meta_internal(vessel_id)
    old_abs_folder = get_vessel_storage_abs_path(vessel_id)

    new_folder_name = f"{eta_date}_{sanitize_token(v_name_clean)}"
    new_rel_storage_folder = f"./storage/{new_folder_name}/"
    new_abs_folder = os.path.join(STORAGE_ROOT, new_folder_name)

    if old_abs_folder and os.path.exists(old_abs_folder) and os.path.abspath(old_abs_folder) != os.path.abspath(new_abs_folder):
        try:
            if not os.path.exists(new_abs_folder):
                os.rename(old_abs_folder, new_abs_folder)
            else:
                os.makedirs(new_abs_folder, exist_ok=True)
        except Exception:
            os.makedirs(new_abs_folder, exist_ok=True)
    else:
        os.makedirs(new_abs_folder, exist_ok=True)

    cursor.execute(
        """
        UPDATE vessels
        SET vessel_name = ?, eta = ?, eta_date = ?, vessel_type = ?, vessel_type_label = ?, storage_folder = ?,
            port_operation = ?, port_name = ?, cargo_info = ?, sub_agent = ?, boarding_agent = ?,
            is_agricultural = ?, is_animal_product = ?, alert_before_hours = ?, alert_enabled = ?
        WHERE id = ?
        """,
        (
            v_name_clean,
            eta_clean,
            eta_date,
            v_type_code,
            v_type_info["label"],
            new_rel_storage_folder,
            v_op_code,
            v_port_name,
            v_cargo_info,
            v_sub_agent,
            v_boarding_agent,
            v_is_agri,
            v_is_animal,
            v_alarm_hours,
            v_alarm_enabled,
            vessel_id,
        ),
    )

    _sync_vessel_checklist_rows(cursor, vessel_id, v_op_code, bool(v_is_agri), bool(v_is_animal))

    conn.commit()
    conn.close()

    detail = recalculate_vessel_status(vessel_id)
    detail["_old_folder_name"] = old_folder_meta["folder_name"]
    detail["_new_folder_name"] = new_folder_name
    return detail


def update_vessel_alarm(
    vessel_id: int,
    alert_before_hours: Optional[float] = None,
    alert_enabled: Optional[bool] = None,
) -> Dict[str, Any]:
    """Cập nhật nhanh cấu hình cảnh báo trước giờ tàu cập cảng (ETA Alarm)."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT id, alert_before_hours, alert_enabled FROM vessels WHERE id = ? AND deleted_at IS NULL", (vessel_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return {}

    cur_hours = float(row["alert_before_hours"] if row["alert_before_hours"] is not None else 24.0)
    cur_en = int(row["alert_enabled"] if row["alert_enabled"] is not None else 1)

    new_hours = max(0.0, float(alert_before_hours)) if alert_before_hours is not None else cur_hours
    new_en = (1 if alert_enabled else 0) if alert_enabled is not None else cur_en

    cursor.execute(
        "UPDATE vessels SET alert_before_hours = ?, alert_enabled = ? WHERE id = ?",
        (new_hours, new_en, vessel_id),
    )
    conn.commit()
    conn.close()
    return get_vessel_detail(vessel_id)


def get_next_sequence_number(
    vessel_id: int,
    doc_type: str,
    file_ext: str = "",
    conn: Optional[sqlite3.Connection] = None,
) -> int:
    """Tính số thứ tự cho file mới theo (vessel_id, doc_type, file_ext)."""
    should_close = False
    if conn is None:
        conn = get_connection()
        should_close = True
    cursor = conn.cursor()
    if file_ext:
        ext_norm = file_ext.lower() if file_ext.startswith(".") else f".{file_ext.lower()}"
        cursor.execute(
            """
            SELECT COUNT(*) AS cnt FROM uploaded_files
            WHERE vessel_id = ? AND doc_type = ? AND LOWER(file_ext) = ? AND is_wrong_vessel = 0 AND deleted_at IS NULL
            """,
            (vessel_id, doc_type, ext_norm),
        )
    else:
        cursor.execute(
            "SELECT COUNT(*) AS cnt FROM uploaded_files WHERE vessel_id = ? AND doc_type = ? AND is_wrong_vessel = 0 AND deleted_at IS NULL",
            (vessel_id, doc_type),
        )
    row = cursor.fetchone()
    count = row["cnt"] if row else 0
    if should_close:
        conn.close()
    return count + 1


def recalculate_vessel_status(vessel_id: int) -> Dict[str, Any]:
    """
    Tính toán lại trạng thái Checklist động của tàu:
    - Chưa có file: MISSING -> '✕ Chưa nộp' (RED)
    - Có file chờ xác nhận (WRONG_VESSEL / UNVERIFIED_VESSEL): INCOMPLETE -> '— Chờ xác nhận' (ORANGE)
    - Có file hợp lệ / đã xác nhận: COMPLETED -> '✓ Đạt' (GREEN)
    - Hồ sơ bổ sung (SUPPLEMENTARY hoặc file không nằm trong bộ checklist hiện tại): tách riêng màu #0284C7.
    """
    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("SELECT * FROM vessels WHERE id = ? AND deleted_at IS NULL", (vessel_id,))
    vessel = cursor.fetchone()
    if not vessel:
        conn.close()
        return {}

    cursor.execute("SELECT * FROM uploaded_files WHERE vessel_id = ? AND deleted_at IS NULL ORDER BY id ASC", (vessel_id,))
    files = [dict(r) for r in cursor.fetchall()]

    cursor.execute("SELECT * FROM checklist_items WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    checklist_items = [dict(r) for r in cursor.fetchall()]
    active_codes = {item["doc_type"] for item in checklist_items}

    total_files = len(files)
    all_wrong_vessel_files = [f for f in files if f["is_wrong_vessel"] == 1]
    wrong_mismatch_files = [
        f for f in all_wrong_vessel_files if f.get("error_code") not in ("UNVERIFIED_VESSEL", "OCR_ERROR")
    ]
    ocr_error_files = [f for f in all_wrong_vessel_files if f.get("error_code") == "OCR_ERROR"]
    unverified_vessel_files = [f for f in all_wrong_vessel_files if f.get("error_code") == "UNVERIFIED_VESSEL"]
    unclassified_files = [
        f
        for f in files
        if f["doc_type"] == "UNCLASSIFIED" or (f["is_wrong_vessel"] == 1 and f["doc_type"] not in active_codes)
    ]
    pending_row_files = [
        f for f in files if f["is_wrong_vessel"] == 1 and f["doc_type"] in active_codes
    ]
    valid_standard_files = [
        f for f in files if f["is_wrong_vessel"] == 0 and f["doc_type"] in active_codes
    ]

    all_required_completed = True
    missing_count = 0
    pending_count = 0

    for item in checklist_items:
        d_type = item["doc_type"]
        matching_valid_files = [f for f in valid_standard_files if f["doc_type"] == d_type]
        matching_pending_files = [f for f in pending_row_files if f["doc_type"] == d_type]
        f_count = len(matching_valid_files)

        if len(matching_pending_files) > 0:
            status = "INCOMPLETE"
            note = "— Chờ xác nhận"
            all_required_completed = False
            pending_count += 1
        elif f_count > 0:
            status = "COMPLETED"
            note = "✓ Đạt"
        else:
            status = "MISSING"
            note = "✕ Chưa nộp"
            all_required_completed = False
            missing_count += 1

        cursor.execute(
            """
            UPDATE checklist_items
            SET expected_count = 1, actual_count = ?, file_count = ?, status = ?, note = ?
            WHERE id = ?
            """,
            (f_count, f_count, status, note, item["id"]),
        )

    if total_files == 0:
        status_color = "RED"
        status_summary = "Cần xử lý · Chưa có chứng từ"
    elif len(all_wrong_vessel_files) > 0:
        status_color = "RED"
        warn_parts = []
        if wrong_mismatch_files:
            warn_parts.append(f"{len(wrong_mismatch_files)} chứng từ sai tên tàu")
        if ocr_error_files:
            warn_parts.append(f"{len(ocr_error_files)} chứng từ lỗi OCR bản scan")
        if unverified_vessel_files:
            warn_parts.append(f"{len(unverified_vessel_files)} chứng từ chưa xác minh tên tàu")
        status_summary = "Cần xử lý · " + " · ".join(warn_parts)
    elif not all_required_completed or len(unclassified_files) > 0:
        status_color = "ORANGE"
        parts = []
        if missing_count > 0:
            parts.append(f"Thiếu {missing_count} hạng mục")
        if pending_count > 0:
            parts.append(f"{pending_count} mục chờ xác nhận")
        if len(unclassified_files) > 0:
            parts.append(f"{len(unclassified_files)} file ngoài checklist")
        status_summary = "Thiếu chứng từ · " + " · ".join(parts) if parts else "Thiếu chứng từ"
    else:
        status_color = "GREEN"
        status_summary = "Đủ hồ sơ"

    cursor.execute(
        """
        UPDATE vessels
        SET expected_bl_count = 0, status_color = ?, status_summary = ?
        WHERE id = ?
        """,
        (status_color, status_summary, vessel_id),
    )

    conn.commit()
    conn.close()
    return get_vessel_detail(vessel_id)


def _sanitize_file_for_response(
    r: sqlite3.Row,
    doc_type_map: Optional[Dict[str, Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    """Chuyển đổi bản ghi file sang JSON-safe dict, tuyệt đối không lộ đường dẫn vật lý."""
    f_dict = dict(r)
    f_dict.pop("file_path", None)
    try:
        f_dict["extracted_codes"] = json.loads(f_dict.pop("extracted_codes_json", "[]") or "[]")
    except Exception:
        f_dict["extracted_codes"] = []
    dt_map = doc_type_map if doc_type_map is not None else get_document_type_map(include_special=True)
    info = dt_map.get(f_dict["doc_type"], DOC_TYPE_INFO.get(f_dict["doc_type"], {}))
    f_dict["doc_type_name"] = info.get("en_name", info.get("name", f_dict["doc_type"]))
    f_dict["doc_type_vn_name"] = info.get("vn_name", info.get("name", f_dict["doc_type"]))
    f_dict["sub_folder"] = sanitize_sub_folder(f_dict.get("sub_folder") or "")
    f_dict["download_url"] = f"/api/files/{f_dict['id']}/download"
    return f_dict


def _build_standardized_match_info(item: Dict[str, Any], pending_files: List[Dict[str, Any]]) -> Dict[str, str]:
    valid_count = len(item.get("files") or [])
    if len(pending_files) > 0 or (item.get("status") == "INCOMPLETE" and valid_count > 0):
        return {
            "match_state": "ORANGE",
            "match_label": "— Chờ xác nhận",
            "match_label_en": "— Pending Confirm",
        }
    if item.get("status") == "COMPLETED" and valid_count > 0:
        return {
            "match_state": "GREEN",
            "match_label": "✓ Đạt",
            "match_label_en": "✓ Verified",
        }
    return {
        "match_state": "RED",
        "match_label": "✕ Chưa nộp",
        "match_label_en": "✕ Missing",
    }


def get_vessel_detail(vessel_id: int, include_deleted: bool = False) -> Dict[str, Any]:
    """Lấy thông tin chi tiết của 1 tàu kèm Checklist động, Hồ sơ bổ sung & cấu hình Báo thức ETA."""
    conn = get_connection()
    cursor = conn.cursor()

    if include_deleted:
        cursor.execute("SELECT * FROM vessels WHERE id = ?", (vessel_id,))
    else:
        cursor.execute("SELECT * FROM vessels WHERE id = ? AND deleted_at IS NULL", (vessel_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return {}

    vessel = dict(row)
    vessel.pop("storage_folder", None)

    v_type_code = normalize_vessel_type(vessel.get("vessel_type") or "")
    v_type_meta = VESSEL_TYPES[v_type_code]
    vessel["vessel_type"] = v_type_code
    vessel["vessel_type_label"] = v_type_meta["label"]
    vessel["vessel_type_en_label"] = v_type_meta["en_label"]

    v_op_code = normalize_port_operation(vessel.get("port_operation"))
    v_op_meta = PORT_OPERATIONS[v_op_code]
    vessel["port_operation"] = v_op_code
    vessel["port_operation_label"] = v_op_meta["label"]
    vessel["port_operation_en_label"] = v_op_meta["en_label"]
    vessel["port_name"] = vessel.get("port_name") or ""
    vessel["cargo_info"] = vessel.get("cargo_info") or ""
    vessel["sub_agent"] = vessel.get("sub_agent") or ""
    vessel["boarding_agent"] = vessel.get("boarding_agent") or ""
    vessel["is_agricultural"] = bool(vessel.get("is_agricultural"))
    vessel["is_animal_product"] = bool(vessel.get("is_animal_product"))
    vessel["alert_before_hours"] = float(
        vessel["alert_before_hours"] if vessel.get("alert_before_hours") is not None else 24.0
    )
    vessel["alert_enabled"] = bool(
        vessel["alert_enabled"] if vessel.get("alert_enabled") is not None else 1
    )

    dt_map = get_document_type_map(include_special=True, conn=conn)

    cursor.execute("SELECT * FROM checklist_items WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    checklist = [dict(r) for r in cursor.fetchall()]
    checklist.sort(
        key=lambda it: (
            _doc_type_sort_key_for_port(
                dt_map.get(
                    it["doc_type"],
                    {"code": it["doc_type"], "sort_order": 9999, "is_system": 0},
                ),
                v_op_code,
            ),
            int(it.get("id") or 0),
        )
    )

    cursor.execute("SELECT * FROM uploaded_files WHERE vessel_id = ? AND deleted_at IS NULL ORDER BY id ASC", (vessel_id,))
    files = [_sanitize_file_for_response(r, doc_type_map=dt_map) for r in cursor.fetchall()]

    conn.close()

    active_codes = {item["doc_type"] for item in checklist}

    unclassified_files = [
        f
        for f in files
        if f["doc_type"] == "UNCLASSIFIED" or (f["is_wrong_vessel"] == 1 and f["doc_type"] not in active_codes)
    ]
    wrong_vessel_files = [
        f for f in files if f["is_wrong_vessel"] == 1 and f["doc_type"] in active_codes
    ]
    supplementary_files = [
        f
        for f in files
        if f["is_wrong_vessel"] == 0 and (f["doc_type"] == "SUPPLEMENTARY" or (f["doc_type"] != "UNCLASSIFIED" and f["doc_type"] not in active_codes))
    ]

    for item in checklist:
        d_type = item["doc_type"]
        d_info = dt_map.get(d_type, DOC_TYPE_INFO.get(d_type, {}))
        item["doc_name"] = d_info.get("vn_name", d_info.get("name", item["doc_name"]))
        item["doc_name_en"] = d_info.get("en_name", d_info.get("name", item["doc_name"]))
        item["purpose_vi"] = d_info.get("purpose_vi", d_info.get("description", ""))
        item["purpose_en"] = d_info.get("purpose_en", d_info.get("description", ""))
        item["files"] = [f for f in files if f["doc_type"] == d_type and f["is_wrong_vessel"] == 0]
        item["pending_files"] = [f for f in wrong_vessel_files if f["doc_type"] == d_type]
        m_info = _build_standardized_match_info(item, item["pending_files"])
        item["match_state"] = m_info["match_state"]
        item["match_label"] = m_info["match_label"]
        item["match_label_en"] = m_info["match_label_en"]

    completed_items = sum(
        1 for item in checklist if item["status"] == "COMPLETED" and len(item["files"]) > 0 and len(item["pending_files"]) == 0
    )
    total_items = len(checklist)

    vessel["checklist"] = checklist
    vessel["files"] = files
    vessel["wrong_vessel_files"] = wrong_vessel_files
    vessel["unclassified_files"] = unclassified_files
    vessel["supplementary_files"] = supplementary_files
    vessel["supplementary_count"] = len(supplementary_files)
    vessel["completed_checklist_count"] = completed_items
    vessel["total_checklist_count"] = total_items
    vessel["progress_percent"] = int(round((completed_items / total_items) * 100)) if total_items > 0 else 0
    vessel["wrong_vessel_count"] = sum(1 for f in files if f["is_wrong_vessel"] == 1)
    vessel["unclassified_count"] = len(unclassified_files)

    return vessel


def get_all_vessels() -> List[Dict[str, Any]]:
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT id FROM vessels WHERE deleted_at IS NULL ORDER BY id ASC")
    ids = [r["id"] for r in cursor.fetchall()]
    conn.close()
    return [get_vessel_detail(vid) for vid in ids]


# ==================== RECYCLE BIN / THÙNG RÁC (SOFT DELETE + 30-DAY RETENTION) ====================

def _parse_utc_iso(ts_str: Optional[str]) -> Optional[datetime]:
    if not ts_str:
        return None
    raw = ts_str.strip()
    try:
        if raw.endswith("Z"):
            return datetime.strptime(raw[:19], "%Y-%m-%dT%H:%M:%S").replace(tzinfo=timezone.utc)
        return datetime.fromisoformat(raw.replace(" ", "T")).astimezone(timezone.utc)
    except Exception:
        return None


def _calc_trash_retention(deleted_at: Optional[str], retention_days: int = TRASH_RETENTION_DAYS) -> Tuple[int, str, bool]:
    """Trả về (days_remaining, expires_at_iso, is_expired)."""
    dt_del = _parse_utc_iso(deleted_at)
    if not dt_del:
        now = datetime.now(timezone.utc)
        exp = now + timedelta(days=retention_days)
        return retention_days, exp.strftime("%Y-%m-%dT%H:%M:%SZ"), False
    exp = dt_del + timedelta(days=retention_days)
    now = datetime.now(timezone.utc)
    delta_secs = (exp - now).total_seconds()
    if delta_secs <= 0:
        return 0, exp.strftime("%Y-%m-%dT%H:%M:%SZ"), True
    days_left = max(1, int((delta_secs + 86399) // 86400))
    return min(retention_days, days_left), exp.strftime("%Y-%m-%dT%H:%M:%SZ"), False


def soft_delete_vessel(vessel_id: int, deleted_by: str) -> Optional[Dict[str, Any]]:
    """Đưa 1 tàu và các chứng từ đang hoạt động của tàu đó vào Thùng rác (giữ file local để khôi phục ngay)."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM vessels WHERE id = ? AND deleted_at IS NULL", (vessel_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return None
    v = dict(row)
    now_str = now_utc_iso()
    cursor.execute(
        "SELECT COUNT(*) AS cnt FROM uploaded_files WHERE vessel_id = ? AND deleted_at IS NULL",
        (vessel_id,),
    )
    active_files_cnt = int(cursor.fetchone()["cnt"] or 0)
    cursor.execute(
        "UPDATE vessels SET deleted_at = ?, deleted_by = ? WHERE id = ?",
        (now_str, deleted_by, vessel_id),
    )
    cursor.execute(
        "UPDATE uploaded_files SET deleted_at = ?, deleted_by = ? WHERE vessel_id = ? AND deleted_at IS NULL",
        (now_str, deleted_by, vessel_id),
    )
    conn.commit()
    conn.close()

    rel = (v.get("storage_folder") or "").replace("./storage/", "").strip("/")
    folder_name = rel or f"{v['eta_date']}_{sanitize_token(v['vessel_name'])}"
    return {
        "vessel_id": vessel_id,
        "vessel_name": v["vessel_name"],
        "folder_name": folder_name,
        "gdrive_folder_id": v.get("gdrive_folder_id") or "",
        "deleted_at": now_str,
        "deleted_by": deleted_by,
        "file_count": active_files_cnt,
    }


def soft_delete_file(file_id: int, deleted_by: str) -> Optional[Dict[str, Any]]:
    """Đưa 1 chứng từ vào Thùng rác (giữ file local để khôi phục nhanh) và cập nhật lại trạng thái checklist."""
    rec = get_file_record_internal(file_id, include_deleted=False)
    if not rec:
        return None
    now_str = now_utc_iso()
    vessel_id = rec["vessel_id"]
    doc_type = rec["doc_type"]

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        "UPDATE uploaded_files SET deleted_at = ?, deleted_by = ? WHERE id = ?",
        (now_str, deleted_by, file_id),
    )
    cursor.execute(
        """
        SELECT COUNT(*) AS cnt FROM uploaded_files
        WHERE vessel_id = ? AND doc_type = ? AND is_wrong_vessel = 0 AND deleted_at IS NULL
        """,
        (vessel_id, doc_type),
    )
    rem = cursor.fetchone()
    if not rem or rem["cnt"] == 0:
        cursor.execute(
            "UPDATE checklist_items SET is_manual_verified = 0 WHERE vessel_id = ? AND doc_type = ?",
            (vessel_id, doc_type),
        )
    conn.commit()
    conn.close()
    rec["deleted_at"] = now_str
    rec["deleted_by"] = deleted_by
    return rec


def soft_clear_vessel_files(vessel_id: int, deleted_by: str) -> Optional[Dict[str, Any]]:
    """Đưa toàn bộ chứng từ đang hoạt động của tàu vào Thùng rác thay vì xóa cứng."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT id, vessel_name FROM vessels WHERE id = ? AND deleted_at IS NULL", (vessel_id,))
    v_row = cursor.fetchone()
    if not v_row:
        conn.close()
        return None

    now_str = now_utc_iso()
    cursor.execute(
        "SELECT id, stored_filename, gdrive_file_id, sub_folder FROM uploaded_files WHERE vessel_id = ? AND deleted_at IS NULL",
        (vessel_id,),
    )
    active_files = [dict(r) for r in cursor.fetchall()]
    cursor.execute(
        "UPDATE uploaded_files SET deleted_at = ?, deleted_by = ? WHERE vessel_id = ? AND deleted_at IS NULL",
        (now_str, deleted_by, vessel_id),
    )
    cursor.execute("UPDATE checklist_items SET is_manual_verified = 0 WHERE vessel_id = ?", (vessel_id,))
    conn.commit()
    conn.close()

    return {
        "vessel_id": vessel_id,
        "vessel_name": v_row["vessel_name"],
        "trashed_count": len(active_files),
        "trashed_files": active_files,
        "deleted_at": now_str,
    }


def _safe_remove_local_file_if_unreferenced(abs_path: Optional[str], exclude_file_id: int) -> None:
    """Chỉ xóa file vật lý trên đĩa nếu không còn bản ghi file active nào khác trỏ cùng đường dẫn."""
    if not abs_path or not os.path.exists(abs_path):
        return
    try:
        conn = get_connection()
        rows = conn.execute(
            "SELECT id, vessel_id, stored_filename, sub_folder FROM uploaded_files WHERE id != ?",
            (exclude_file_id,),
        ).fetchall()
        conn.close()
        target_norm = os.path.abspath(abs_path)
        for r in rows:
            other = get_file_record_internal(r["id"], include_deleted=True)
            if other and other.get("abs_file_path") and os.path.abspath(other["abs_file_path"]) == target_norm:
                return
        os.remove(abs_path)
    except Exception:
        pass


def permanently_delete_vessel(vessel_id: int) -> Optional[Dict[str, Any]]:
    """Xóa vĩnh viễn 1 tàu đang nằm trong Thùng rác (xóa đĩa + SQLite, trả về ID Drive để xóa vĩnh viễn)."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM vessels WHERE id = ? AND deleted_at IS NOT NULL", (vessel_id,))
    v_row = cursor.fetchone()
    if not v_row:
        conn.close()
        return None
    v = dict(v_row)

    cursor.execute("SELECT gdrive_file_id FROM uploaded_files WHERE vessel_id = ?", (vessel_id,))
    file_ids = [r["gdrive_file_id"] for r in cursor.fetchall() if r["gdrive_file_id"]]

    abs_folder = _resolve_vessel_storage_dir(v.get("storage_folder") or "")
    if abs_folder and os.path.exists(abs_folder):
        shutil.rmtree(abs_folder, ignore_errors=True)

    cursor.execute("DELETE FROM uploaded_files WHERE vessel_id = ?", (vessel_id,))
    cursor.execute("DELETE FROM checklist_items WHERE vessel_id = ?", (vessel_id,))
    cursor.execute("DELETE FROM vessels WHERE id = ?", (vessel_id,))
    conn.commit()
    conn.close()

    return {
        "vessel_id": vessel_id,
        "vessel_name": v["vessel_name"],
        "gdrive_folder_id": v.get("gdrive_folder_id") or "",
        "gdrive_file_ids": file_ids,
    }


def permanently_delete_file(file_id: int) -> Optional[Dict[str, Any]]:
    """Xóa vĩnh viễn 1 file chứng từ đang nằm trong Thùng rác."""
    rec = get_file_record_internal(file_id, include_deleted=True)
    if not rec or not rec.get("deleted_at"):
        return None

    _safe_remove_local_file_if_unreferenced(rec.get("abs_file_path"), exclude_file_id=file_id)

    conn = get_connection()
    conn.execute("DELETE FROM uploaded_files WHERE id = ?", (file_id,))
    conn.commit()
    conn.close()

    return {
        "file_id": file_id,
        "vessel_id": rec["vessel_id"],
        "vessel_name": rec.get("vessel_name") or "",
        "stored_filename": rec["stored_filename"],
        "original_filename": rec["original_filename"],
        "gdrive_file_id": rec.get("gdrive_file_id") or "",
    }


def purge_expired_trash(retention_days: int = TRASH_RETENTION_DAYS) -> Dict[str, Any]:
    """Tự động dọn các mục trong Thùng rác đã quá hạn lưu trữ (mặc định 30 ngày)."""
    conn = get_connection()
    v_rows = conn.execute("SELECT id, deleted_at FROM vessels WHERE deleted_at IS NOT NULL").fetchall()
    f_rows = conn.execute(
        """
        SELECT f.id, f.deleted_at
        FROM uploaded_files f
        JOIN vessels v ON v.id = f.vessel_id
        WHERE f.deleted_at IS NOT NULL AND v.deleted_at IS NULL
        """
    ).fetchall()
    conn.close()

    purged_folders: List[str] = []
    purged_files: List[str] = []
    purged_v_cnt = 0
    purged_f_cnt = 0

    for vr in v_rows:
        _, _, expired = _calc_trash_retention(vr["deleted_at"], retention_days)
        if expired:
            res = permanently_delete_vessel(vr["id"])
            if res:
                purged_v_cnt += 1
                if res.get("gdrive_folder_id"):
                    purged_folders.append(res["gdrive_folder_id"])

    for fr in f_rows:
        _, _, expired = _calc_trash_retention(fr["deleted_at"], retention_days)
        if expired:
            res = permanently_delete_file(fr["id"])
            if res:
                purged_f_cnt += 1
                if res.get("gdrive_file_id"):
                    purged_files.append(res["gdrive_file_id"])

    return {
        "purged_vessels": purged_v_cnt,
        "purged_files": purged_f_cnt,
        "gdrive_folder_ids": purged_folders,
        "gdrive_file_ids": purged_files,
    }


def get_trash_contents() -> Dict[str, Any]:
    """Lấy danh sách Tàu đã xóa và Chứng từ đã xóa (của tàu đang hoạt động) kèm số ngày còn lại trong 30 ngày."""
    purge_expired_trash(TRASH_RETENTION_DAYS)

    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("SELECT * FROM vessels WHERE deleted_at IS NOT NULL ORDER BY deleted_at DESC, id DESC")
    trashed_vessels_raw = [dict(r) for r in cursor.fetchall()]
    trashed_vessels: List[Dict[str, Any]] = []

    for v in trashed_vessels_raw:
        cursor.execute("SELECT COUNT(*) AS cnt FROM uploaded_files WHERE vessel_id = ?", (v["id"],))
        f_cnt = int(cursor.fetchone()["cnt"] or 0)
        days_left, exp_iso, _ = _calc_trash_retention(v.get("deleted_at"), TRASH_RETENTION_DAYS)
        v_type_meta = VESSEL_TYPES.get(normalize_vessel_type(v.get("vessel_type") or ""), VESSEL_TYPES["BULK_CARRIER"])
        v_op_meta = PORT_OPERATIONS.get(normalize_port_operation(v.get("port_operation")), PORT_OPERATIONS["LOADING_PORT"])
        trashed_vessels.append(
            {
                "id": v["id"],
                "vessel_name": v["vessel_name"],
                "eta": v["eta"],
                "port_name": v.get("port_name") or "",
                "port_operation": v_op_meta["code"],
                "port_operation_label": v_op_meta["label"],
                "port_operation_en_label": v_op_meta["en_label"],
                "vessel_type_label": v_type_meta["label"],
                "vessel_type_en_label": v_type_meta["en_label"],
                "deleted_at": v["deleted_at"],
                "deleted_by": v.get("deleted_by") or "unknown",
                "file_count": f_cnt,
                "days_remaining": days_left,
                "expires_at": exp_iso,
                "gdrive_folder_id": v.get("gdrive_folder_id") or "",
            }
        )

    cursor.execute(
        """
        SELECT f.*, v.vessel_name AS parent_vessel_name, v.port_name AS parent_port_name
        FROM uploaded_files f
        JOIN vessels v ON v.id = f.vessel_id
        WHERE f.deleted_at IS NOT NULL AND v.deleted_at IS NULL
        ORDER BY f.deleted_at DESC, f.id DESC
        """
    )
    dt_map_trash = get_document_type_map(include_special=True, conn=conn)
    trashed_files_raw = [dict(r) for r in cursor.fetchall()]
    conn.close()

    trashed_files: List[Dict[str, Any]] = []
    for f in trashed_files_raw:
        days_left, exp_iso, _ = _calc_trash_retention(f.get("deleted_at"), TRASH_RETENTION_DAYS)
        info = dt_map_trash.get(f["doc_type"], DOC_TYPE_INFO.get(f["doc_type"], {}))
        trashed_files.append(
            {
                "id": f["id"],
                "vessel_id": f["vessel_id"],
                "vessel_name": f.get("parent_vessel_name") or "",
                "port_name": f.get("parent_port_name") or "",
                "original_filename": f["original_filename"],
                "stored_filename": f["stored_filename"],
                "doc_type": f["doc_type"],
                "doc_type_vn_name": info.get("vn_name", f["doc_type"]),
                "doc_type_en_name": info.get("en_name", f["doc_type"]),
                "file_ext": f["file_ext"],
                "file_size": f["file_size"],
                "sub_folder": sanitize_sub_folder(f.get("sub_folder") or ""),
                "deleted_at": f["deleted_at"],
                "deleted_by": f.get("deleted_by") or "unknown",
                "days_remaining": days_left,
                "expires_at": exp_iso,
                "gdrive_file_id": f.get("gdrive_file_id") or "",
            }
        )

    return {
        "vessels": trashed_vessels,
        "files": trashed_files,
        "vessel_count": len(trashed_vessels),
        "file_count": len(trashed_files),
        "total_count": len(trashed_vessels) + len(trashed_files),
        "retention_days": TRASH_RETENTION_DAYS,
    }


def restore_vessel_from_trash(vessel_id: int) -> Optional[Dict[str, Any]]:
    """Khôi phục tàu (cùng các chứng từ bị xóa cùng lúc) từ Thùng rác về lại trạng thái hoạt động."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM vessels WHERE id = ? AND deleted_at IS NOT NULL", (vessel_id,))
    v_row = cursor.fetchone()
    if not v_row:
        conn.close()
        return None
    v = dict(v_row)
    v_del_at = v["deleted_at"]

    cursor.execute(
        "SELECT id, gdrive_file_id FROM uploaded_files WHERE vessel_id = ? AND deleted_at >= ?",
        (vessel_id, v_del_at),
    )
    to_restore_files = [dict(r) for r in cursor.fetchall()]

    cursor.execute("UPDATE vessels SET deleted_at = NULL, deleted_by = NULL WHERE id = ?", (vessel_id,))
    cursor.execute(
        "UPDATE uploaded_files SET deleted_at = NULL, deleted_by = NULL WHERE vessel_id = ? AND deleted_at >= ?",
        (vessel_id, v_del_at),
    )
    conn.commit()
    conn.close()

    restored_vessel = recalculate_vessel_status(vessel_id)
    return {
        "vessel": restored_vessel,
        "vessel_name": v["vessel_name"],
        "gdrive_folder_id": v.get("gdrive_folder_id") or "",
        "restored_gdrive_file_ids": [f["gdrive_file_id"] for f in to_restore_files if f.get("gdrive_file_id")],
        "restored_file_count": len(to_restore_files),
    }


def restore_file_from_trash(file_id: int) -> Optional[Dict[str, Any]]:
    """Khôi phục 1 chứng từ từ Thùng rác (tự khôi phục tàu cha nếu tàu cha cũng đang trong Thùng rác)."""
    rec = get_file_record_internal(file_id, include_deleted=True)
    if not rec or not rec.get("deleted_at"):
        return None

    vessel_id = rec["vessel_id"]
    parent_was_deleted = bool(rec.get("vessel_deleted_at"))

    conn = get_connection()
    if parent_was_deleted:
        conn.execute("UPDATE vessels SET deleted_at = NULL, deleted_by = NULL WHERE id = ?", (vessel_id,))
    conn.execute("UPDATE uploaded_files SET deleted_at = NULL, deleted_by = NULL WHERE id = ?", (file_id,))
    conn.commit()
    conn.close()

    updated_vessel = recalculate_vessel_status(vessel_id)
    return {
        "file_id": file_id,
        "stored_filename": rec["stored_filename"],
        "original_filename": rec["original_filename"],
        "vessel_id": vessel_id,
        "vessel_name": rec.get("vessel_name") or "",
        "gdrive_file_id": rec.get("gdrive_file_id") or "",
        "vessel_gdrive_folder_id": rec.get("vessel_gdrive_folder_id") or "",
        "parent_vessel_restored": parent_was_deleted,
        "vessel": updated_vessel,
    }


def empty_trash() -> Dict[str, Any]:
    """Dọn sạch toàn bộ Thùng rác (CHỈ ADMIN): xóa cứng cả SQLite, đĩa local và trả về ID Drive để xóa vĩnh viễn."""
    conn = get_connection()
    v_ids = [r["id"] for r in conn.execute("SELECT id FROM vessels WHERE deleted_at IS NOT NULL").fetchall()]
    f_ids = [
        r["id"]
        for r in conn.execute(
            """
            SELECT f.id
            FROM uploaded_files f
            JOIN vessels v ON v.id = f.vessel_id
            WHERE f.deleted_at IS NOT NULL AND v.deleted_at IS NULL
            """
        ).fetchall()
    ]
    conn.close()

    folder_ids: List[str] = []
    file_ids: List[str] = []
    del_v = 0
    del_f = 0

    for vid in v_ids:
        res = permanently_delete_vessel(vid)
        if res:
            del_v += 1
            if res.get("gdrive_folder_id"):
                folder_ids.append(res["gdrive_folder_id"])

    for fid in f_ids:
        res = permanently_delete_file(fid)
        if res:
            del_f += 1
            if res.get("gdrive_file_id"):
                file_ids.append(res["gdrive_file_id"])

    return {
        "deleted_vessels": del_v,
        "deleted_files": del_f,
        "gdrive_folder_ids": folder_ids,
        "gdrive_file_ids": file_ids,
    }


# ==================== DYNAMIC DOCUMENT TYPES & KEYWORD RULES MANAGEMENT (ADMIN) ====================

def _clean_keyword_list(items: List[str]) -> List[str]:
    out: List[str] = []
    seen = set()
    for raw in items or []:
        s = re.sub(r"\s+", " ", str(raw or "").strip())
        if not s:
            continue
        key = s.upper()
        if key not in seen:
            seen.add(key)
            out.append(s)
    return out


def get_all_document_types(include_inactive: bool = False) -> List[Dict[str, Any]]:
    """Trả về toàn bộ danh mục Mã chuẩn chứng từ động kèm phạm vi Xếp/Dỡ, điều kiện, bộ từ khóa & số file đang dùng."""
    defaults = get_default_keyword_rules()
    conn = get_connection()
    cur = conn.cursor()
    if include_inactive:
        cur.execute("SELECT * FROM document_types ORDER BY sort_order ASC, code ASC")
    else:
        cur.execute("SELECT * FROM document_types WHERE is_active = 1 ORDER BY sort_order ASC, code ASC")
    dt_rows = [dict(r) for r in cur.fetchall()]

    kr_rows = {r["doc_type"]: dict(r) for r in cur.execute("SELECT * FROM keyword_rules").fetchall()}
    file_counts = {
        r["doc_type"]: int(r["cnt"] or 0)
        for r in cur.execute(
            "SELECT doc_type, COUNT(*) AS cnt FROM uploaded_files WHERE deleted_at IS NULL GROUP BY doc_type"
        ).fetchall()
    }
    conn.close()

    result: List[Dict[str, Any]] = []
    for dt in dt_rows:
        code = str(dt["code"]).strip().upper()
        is_sys = bool(int(dt.get("is_system") or 0))
        sys_meta = DOC_TYPE_INFO.get(code, {})
        d_cfg = defaults.get(code, {"primary_keywords": [], "secondary_keywords": [], "exclude_keywords": []})
        kr = kr_rows.get(code)
        if kr:
            try:
                p_kw = json.loads(kr.get("primary_keywords") or "[]")
                s_kw = json.loads(kr.get("secondary_keywords") or "[]")
                e_kw = json.loads(kr.get("exclude_keywords") or "[]")
            except Exception:
                p_kw = list(d_cfg["primary_keywords"])
                s_kw = list(d_cfg["secondary_keywords"])
                e_kw = list(d_cfg["exclude_keywords"])
            kw_updated_at = kr.get("updated_at") or dt.get("updated_at") or ""
            kw_updated_by = kr.get("updated_by") or dt.get("created_by") or "system"
        else:
            p_kw = list(d_cfg["primary_keywords"])
            s_kw = list(d_cfg["secondary_keywords"])
            e_kw = list(d_cfg["exclude_keywords"])
            kw_updated_at = dt.get("updated_at") or ""
            kw_updated_by = dt.get("created_by") or "system"

        is_customized = (
            not is_sys
            or kw_updated_by != "system"
            or p_kw != d_cfg["primary_keywords"]
            or s_kw != d_cfg["secondary_keywords"]
            or e_kw != d_cfg["exclude_keywords"]
        )
        name_val = str(dt.get("name") or sys_meta.get("vn_name") or code)
        desc_val = str(dt.get("description") if dt.get("description") is not None else sys_meta.get("purpose_vi", ""))
        result.append(
            {
                "code": code,
                "doc_type": code,
                "name": name_val,
                "doc_name": name_val,
                "doc_name_en": sys_meta.get("en_name") if (is_sys and name_val == sys_meta.get("vn_name")) else name_val,
                "description": desc_val,
                "purpose_vi": desc_val,
                "apply_loading": bool(int(dt.get("apply_loading") or 0)),
                "apply_discharging": bool(int(dt.get("apply_discharging") or 0)),
                "condition_type": str(dt.get("condition_type") or "NONE").upper(),
                "sort_order": int(dt.get("sort_order") if dt.get("sort_order") is not None else 100),
                "is_system": is_sys,
                "is_active": bool(int(dt.get("is_active") if dt.get("is_active") is not None else 1)),
                "created_by": str(dt.get("created_by") or "system"),
                "active_file_count": file_counts.get(code, 0),
                "primary_keywords": p_kw,
                "secondary_keywords": s_kw,
                "exclude_keywords": e_kw,
                "default_primary_keywords": d_cfg["primary_keywords"],
                "default_secondary_keywords": d_cfg["secondary_keywords"],
                "default_exclude_keywords": d_cfg["exclude_keywords"],
                "is_customized": is_customized,
                "updated_at": kw_updated_at or dt.get("updated_at") or "",
                "updated_by": kw_updated_by,
            }
        )
    return result


def create_document_type(
    code: str,
    name: str,
    description: str = "",
    apply_loading: bool = True,
    apply_discharging: bool = True,
    condition_type: str = "NONE",
    sort_order: Optional[int] = None,
    primary_keywords: Optional[List[str]] = None,
    secondary_keywords: Optional[List[str]] = None,
    exclude_keywords: Optional[List[str]] = None,
    apply_to_existing_vessels: bool = True,
    created_by: str = "admin",
) -> Dict[str, Any]:
    """Tạo mới 1 Mã chuẩn chứng từ động, tự tạo bộ keyword_rules và bổ sung vào các tàu đang mở phù hợp."""
    norm_code = normalize_doc_code(code)
    if not norm_code or len(norm_code) < 2 or len(norm_code) > 50 or not re.fullmatch(r"[A-Z0-9_]+", norm_code):
        raise ValueError("Mã chuẩn không hợp lệ (chỉ gồm chữ in hoa A-Z, số 0-9 và dấu gạch dưới '_', tối thiểu 2 ký tự).")
    if norm_code in RESERVED_DOC_CODES:
        raise ValueError(f"Mã '{norm_code}' là mã hệ thống đặc biệt, không thể sử dụng.")

    clean_name = re.sub(r"\s+", " ", (name or "").strip())
    if not clean_name:
        raise ValueError("Tên chứng từ không được để trống.")
    clean_desc = re.sub(r"\s+", " ", (description or "").strip())

    load_int = 1 if apply_loading else 0
    disch_int = 1 if apply_discharging else 0
    if load_int == 0 and disch_int == 0:
        raise ValueError("Bắt buộc chọn ít nhất 1 phạm vi áp dụng (Cảng xếp hàng hoặc Cảng dỡ hàng).")

    cond_up = str(condition_type or "NONE").strip().upper()
    if cond_up not in VALID_CONDITION_TYPES:
        raise ValueError("Điều kiện áp dụng không hợp lệ (NONE, AGRICULTURAL hoặc ANIMAL).")

    p_clean = _clean_keyword_list(primary_keywords or [])
    s_clean = _clean_keyword_list(secondary_keywords or [])
    e_clean = _clean_keyword_list(exclude_keywords or [])
    now_str = now_utc_iso()

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT code FROM document_types WHERE code = ?", (norm_code,))
    if cursor.fetchone():
        conn.close()
        raise ValueError(f"Mã chuẩn '{norm_code}' đã tồn tại trong hệ thống.")

    if sort_order is None:
        max_so_row = cursor.execute("SELECT COALESCE(MAX(sort_order), 210) AS mx FROM document_types").fetchone()
        eff_sort_order = int(max_so_row["mx"] or 210) + 10
    else:
        eff_sort_order = int(sort_order)

    cursor.execute(
        """
        INSERT INTO document_types (
            code, name, description, apply_loading, apply_discharging,
            condition_type, sort_order, is_system, is_active, created_by, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, 0, 1, ?, ?)
        """,
        (
            norm_code,
            clean_name,
            clean_desc,
            load_int,
            disch_int,
            cond_up,
            eff_sort_order,
            created_by or "admin",
            now_str,
        ),
    )
    cursor.execute(
        """
        INSERT INTO keyword_rules (doc_type, primary_keywords, secondary_keywords, exclude_keywords, updated_at, updated_by)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(doc_type) DO UPDATE SET
            primary_keywords = excluded.primary_keywords,
            secondary_keywords = excluded.secondary_keywords,
            exclude_keywords = excluded.exclude_keywords,
            updated_at = excluded.updated_at,
            updated_by = excluded.updated_by
        """,
        (
            norm_code,
            json.dumps(p_clean, ensure_ascii=False),
            json.dumps(s_clean, ensure_ascii=False),
            json.dumps(e_clean, ensure_ascii=False),
            now_str,
            created_by or "admin",
        ),
    )

    affected_vessel_ids: List[int] = []
    if apply_to_existing_vessels:
        dt_meta = {
            "apply_loading": load_int,
            "apply_discharging": disch_int,
            "condition_type": cond_up,
        }
        cursor.execute(
            "SELECT id, port_operation, is_agricultural, is_animal_product FROM vessels WHERE deleted_at IS NULL"
        )
        for v_row in cursor.fetchall():
            if not _vessel_matches_doc_type(
                v_row["port_operation"],
                bool(v_row["is_agricultural"]),
                bool(v_row["is_animal_product"]),
                dt_meta,
            ):
                continue
            vid = int(v_row["id"])
            cursor.execute(
                "SELECT id FROM checklist_items WHERE vessel_id = ? AND doc_type = ?",
                (vid, norm_code),
            )
            if not cursor.fetchone():
                cursor.execute(
                    """
                    INSERT INTO checklist_items (
                        vessel_id, doc_type, doc_name, is_required,
                        requires_count_match, expected_count, actual_count,
                        file_count, status, note, is_manual_verified
                    ) VALUES (?, ?, ?, 1, 0, 0, 0, 0, 'MISSING', '✕ Chưa nộp', 0)
                    """,
                    (vid, norm_code, clean_name),
                )
                affected_vessel_ids.append(vid)

    conn.commit()
    conn.close()
    invalidate_keyword_rules_cache()

    for vid in affected_vessel_ids:
        recalculate_vessel_status(vid)

    created_item = next((x for x in get_all_document_types() if x["code"] == norm_code), {})
    return {
        "doc_type": created_item,
        "affected_vessels_count": len(affected_vessel_ids),
    }


def update_document_type(
    code: str,
    name: str,
    description: str = "",
    apply_loading: bool = True,
    apply_discharging: bool = True,
    condition_type: str = "NONE",
    sort_order: Optional[int] = None,
    primary_keywords: Optional[List[str]] = None,
    secondary_keywords: Optional[List[str]] = None,
    exclude_keywords: Optional[List[str]] = None,
    apply_to_existing_vessels: bool = True,
    updated_by: str = "admin",
) -> Dict[str, Any]:
    """Cập nhật thông tin & phạm vi Cảng xếp/dỡ của 1 mã chuẩn; khi đồng bộ tàu cũ, tuyệt đối KHÔNG gỡ dòng đã có file."""
    norm_code = (code or "").strip().upper()
    clean_name = re.sub(r"\s+", " ", (name or "").strip())
    if not clean_name:
        raise ValueError("Tên chứng từ không được để trống.")
    clean_desc = re.sub(r"\s+", " ", (description or "").strip())

    load_int = 1 if apply_loading else 0
    disch_int = 1 if apply_discharging else 0
    if load_int == 0 and disch_int == 0:
        raise ValueError("Bắt buộc chọn ít nhất 1 phạm vi áp dụng (Cảng xếp hàng hoặc Cảng dỡ hàng).")

    cond_up = str(condition_type or "NONE").strip().upper()
    if cond_up not in VALID_CONDITION_TYPES:
        raise ValueError("Điều kiện áp dụng không hợp lệ (NONE, AGRICULTURAL hoặc ANIMAL).")

    now_str = now_utc_iso()
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM document_types WHERE code = ?", (norm_code,))
    existing = cursor.fetchone()
    if not existing:
        conn.close()
        raise KeyError(f"Không tìm thấy mã chứng từ '{norm_code}'.")

    eff_sort_order = int(sort_order) if sort_order is not None else int(existing["sort_order"] or 100)
    cursor.execute(
        """
        UPDATE document_types
        SET name = ?, description = ?, apply_loading = ?, apply_discharging = ?,
            condition_type = ?, sort_order = ?, updated_at = ?
        WHERE code = ?
        """,
        (clean_name, clean_desc, load_int, disch_int, cond_up, eff_sort_order, now_str, norm_code),
    )
    cursor.execute(
        "UPDATE checklist_items SET doc_name = ? WHERE doc_type = ?",
        (clean_name, norm_code),
    )

    if primary_keywords is not None or secondary_keywords is not None or exclude_keywords is not None:
        cursor.execute("SELECT primary_keywords, secondary_keywords, exclude_keywords FROM keyword_rules WHERE doc_type = ?", (norm_code,))
        cur_kr = cursor.fetchone()
        p_val = _clean_keyword_list(primary_keywords) if primary_keywords is not None else (json.loads(cur_kr["primary_keywords"]) if cur_kr else [])
        s_val = _clean_keyword_list(secondary_keywords) if secondary_keywords is not None else (json.loads(cur_kr["secondary_keywords"]) if cur_kr else [])
        e_val = _clean_keyword_list(exclude_keywords) if exclude_keywords is not None else (json.loads(cur_kr["exclude_keywords"]) if cur_kr else [])
        cursor.execute(
            """
            INSERT INTO keyword_rules (doc_type, primary_keywords, secondary_keywords, exclude_keywords, updated_at, updated_by)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(doc_type) DO UPDATE SET
                primary_keywords = excluded.primary_keywords,
                secondary_keywords = excluded.secondary_keywords,
                exclude_keywords = excluded.exclude_keywords,
                updated_at = excluded.updated_at,
                updated_by = excluded.updated_by
            """,
            (
                norm_code,
                json.dumps(p_val, ensure_ascii=False),
                json.dumps(s_val, ensure_ascii=False),
                json.dumps(e_val, ensure_ascii=False),
                now_str,
                updated_by or "admin",
            ),
        )

    affected_vessel_ids: List[int] = []
    preserved_with_files_count = 0
    if apply_to_existing_vessels:
        dt_meta = {
            "apply_loading": load_int,
            "apply_discharging": disch_int,
            "condition_type": cond_up,
        }
        cursor.execute(
            "SELECT id, port_operation, is_agricultural, is_animal_product FROM vessels WHERE deleted_at IS NULL"
        )
        for v_row in cursor.fetchall():
            vid = int(v_row["id"])
            should_have = _vessel_matches_doc_type(
                v_row["port_operation"],
                bool(v_row["is_agricultural"]),
                bool(v_row["is_animal_product"]),
                dt_meta,
            )
            cursor.execute(
                "SELECT id FROM checklist_items WHERE vessel_id = ? AND doc_type = ?",
                (vid, norm_code),
            )
            has_row = cursor.fetchone()
            if should_have and not has_row:
                cursor.execute(
                    """
                    INSERT INTO checklist_items (
                        vessel_id, doc_type, doc_name, is_required,
                        requires_count_match, expected_count, actual_count,
                        file_count, status, note, is_manual_verified
                    ) VALUES (?, ?, ?, 1, 0, 0, 0, 0, 'MISSING', '✕ Chưa nộp', 0)
                    """,
                    (vid, norm_code, clean_name),
                )
                affected_vessel_ids.append(vid)
            elif not should_have and has_row:
                # CHỈ gỡ dòng checklist ở tàu không còn phù hợp nếu dòng đó CHƯA có file nào được nộp!
                cursor.execute(
                    "SELECT COUNT(*) AS cnt FROM uploaded_files WHERE vessel_id = ? AND doc_type = ? AND deleted_at IS NULL",
                    (vid, norm_code),
                )
                active_f_cnt = int(cursor.fetchone()["cnt"] or 0)
                if active_f_cnt == 0:
                    cursor.execute(
                        "DELETE FROM checklist_items WHERE vessel_id = ? AND doc_type = ?",
                        (vid, norm_code),
                    )
                    affected_vessel_ids.append(vid)
                else:
                    preserved_with_files_count += 1

    conn.commit()
    conn.close()
    invalidate_keyword_rules_cache()

    for vid in affected_vessel_ids:
        recalculate_vessel_status(vid)

    updated_item = next((x for x in get_all_document_types() if x["code"] == norm_code), {})
    return {
        "doc_type": updated_item,
        "affected_vessels_count": len(affected_vessel_ids),
        "preserved_with_files_count": preserved_with_files_count,
    }


def delete_document_type(code: str) -> Dict[str, Any]:
    """
    Xóa mã chứng từ tự tạo (is_system == 0):
    - Chặn xóa 21 mã mặc định hệ thống (is_system == 1).
    - Chặn xóa nếu đang có file chưa xóa mềm gắn với mã này (báo rõ số lượng file).
    - Xóa mã khỏi document_types, keyword_rules và dọn các dòng checklist rỗng tương ứng.
    """
    norm_code = (code or "").strip().upper()
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM document_types WHERE code = ?", (norm_code,))
    existing = cursor.fetchone()
    if not existing:
        conn.close()
        raise KeyError(f"Không tìm thấy mã chứng từ '{norm_code}'.")

    if int(existing["is_system"] or 0) == 1:
        conn.close()
        raise ValueError(f"Không thể xóa mã chuẩn mặc định của hệ thống ('{norm_code}').")

    cursor.execute(
        "SELECT COUNT(*) AS cnt FROM uploaded_files WHERE doc_type = ? AND deleted_at IS NULL",
        (norm_code,),
    )
    in_use_cnt = int(cursor.fetchone()["cnt"] or 0)
    if in_use_cnt > 0:
        conn.close()
        raise ValueError(
            f"Không thể xóa mã '{norm_code}' vì hiện có {in_use_cnt} chứng từ đang sử dụng mã này. "
            f"Vui lòng chuyển loại hoặc xóa các chứng từ đó trước."
        )

    cursor.execute("SELECT DISTINCT vessel_id FROM checklist_items WHERE doc_type = ?", (norm_code,))
    affected_vids = [int(r["vessel_id"]) for r in cursor.fetchall()]

    cursor.execute("DELETE FROM checklist_items WHERE doc_type = ?", (norm_code,))
    cursor.execute("DELETE FROM keyword_rules WHERE doc_type = ?", (norm_code,))
    cursor.execute("DELETE FROM document_types WHERE code = ?", (norm_code,))
    conn.commit()
    conn.close()
    invalidate_keyword_rules_cache()

    for vid in affected_vids:
        recalculate_vessel_status(vid)

    return {
        "deleted_code": norm_code,
        "deleted_name": existing["name"],
        "affected_vessels_count": len(affected_vids),
    }


def get_all_keyword_rules() -> List[Dict[str, Any]]:
    """Trả về danh sách bộ từ khóa nhận diện cho toàn bộ mã chuẩn động (21 mã hệ thống + mã tự tạo)."""
    return get_all_document_types(include_inactive=False)


def update_keyword_rule(
    doc_type: str,
    primary_keywords: List[str],
    secondary_keywords: List[str],
    exclude_keywords: List[str],
    updated_by: str,
) -> Dict[str, Any]:
    """Lưu cập nhật 3 nhóm từ khóa (Primary / Secondary / Exclude) cho 1 loại chứng từ và làm mới cache ngay lập tức."""
    code = (doc_type or "").strip().upper()
    active_codes = set(get_active_standard_doc_codes())
    if code not in active_codes:
        raise ValueError(f"Mã chứng từ không hợp lệ: {code}")

    p_clean = _clean_keyword_list(primary_keywords)
    s_clean = _clean_keyword_list(secondary_keywords)
    e_clean = _clean_keyword_list(exclude_keywords)
    now_str = now_utc_iso()

    conn = get_connection()
    conn.execute(
        """
        INSERT INTO keyword_rules (doc_type, primary_keywords, secondary_keywords, exclude_keywords, updated_at, updated_by)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(doc_type) DO UPDATE SET
            primary_keywords = excluded.primary_keywords,
            secondary_keywords = excluded.secondary_keywords,
            exclude_keywords = excluded.exclude_keywords,
            updated_at = excluded.updated_at,
            updated_by = excluded.updated_by
        """,
        (
            code,
            json.dumps(p_clean, ensure_ascii=False),
            json.dumps(s_clean, ensure_ascii=False),
            json.dumps(e_clean, ensure_ascii=False),
            now_str,
            updated_by or "admin",
        ),
    )
    conn.commit()
    conn.close()
    invalidate_keyword_rules_cache()

    for item in get_all_keyword_rules():
        if item["doc_type"] == code:
            return item
    return {}


def reset_keyword_rule(doc_type: str, updated_by: str = "system") -> Dict[str, Any]:
    """Khôi phục mặc định 3 nhóm từ khóa cho 1 loại chứng từ."""
    code = (doc_type or "").strip().upper()
    active_codes = set(get_active_standard_doc_codes())
    if code not in active_codes:
        raise ValueError(f"Mã chứng từ không hợp lệ: {code}")
    defaults = get_default_keyword_rules().get(
        code, {"primary_keywords": [], "secondary_keywords": [], "exclude_keywords": []}
    )
    now_str = now_utc_iso()
    conn = get_connection()
    conn.execute(
        """
        INSERT INTO keyword_rules (doc_type, primary_keywords, secondary_keywords, exclude_keywords, updated_at, updated_by)
        VALUES (?, ?, ?, ?, ?, 'system')
        ON CONFLICT(doc_type) DO UPDATE SET
            primary_keywords = excluded.primary_keywords,
            secondary_keywords = excluded.secondary_keywords,
            exclude_keywords = excluded.exclude_keywords,
            updated_at = excluded.updated_at,
            updated_by = 'system'
        """,
        (
            code,
            json.dumps(defaults["primary_keywords"], ensure_ascii=False),
            json.dumps(defaults["secondary_keywords"], ensure_ascii=False),
            json.dumps(defaults["exclude_keywords"], ensure_ascii=False),
            now_str,
        ),
    )
    conn.commit()
    conn.close()
    invalidate_keyword_rules_cache()
    for item in get_all_keyword_rules():
        if item["doc_type"] == code:
            return item
    return {}


def reset_all_keyword_rules(updated_by: str = "system") -> List[Dict[str, Any]]:
    """Khôi phục toàn bộ 21 bộ từ khóa hệ thống về mặc định (giữ nguyên từ khóa của các mã tự tạo)."""
    defaults = get_default_keyword_rules()
    now_str = now_utc_iso()
    conn = get_connection()
    for code in ALL_STANDARD_DOC_CODES:
        cfg = defaults.get(code, {"primary_keywords": [], "secondary_keywords": [], "exclude_keywords": []})
        conn.execute(
            """
            INSERT INTO keyword_rules (doc_type, primary_keywords, secondary_keywords, exclude_keywords, updated_at, updated_by)
            VALUES (?, ?, ?, ?, ?, 'system')
            ON CONFLICT(doc_type) DO UPDATE SET
                primary_keywords = excluded.primary_keywords,
                secondary_keywords = excluded.secondary_keywords,
                exclude_keywords = excluded.exclude_keywords,
                updated_at = excluded.updated_at,
                updated_by = 'system'
            """,
            (
                code,
                json.dumps(cfg["primary_keywords"], ensure_ascii=False),
                json.dumps(cfg["secondary_keywords"], ensure_ascii=False),
                json.dumps(cfg["exclude_keywords"], ensure_ascii=False),
                now_str,
            ),
        )
    conn.commit()
    conn.close()
    invalidate_keyword_rules_cache()
    return get_all_keyword_rules()
