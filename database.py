import os
import re
import json
import sqlite3
from datetime import datetime, timezone, timedelta
from typing import List, Dict, Any, Optional

from auth import hash_password
from parser_engine import sanitize_token

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "port_checklist.db")
STORAGE_ROOT = os.path.join(BASE_DIR, "storage")
SUPPLEMENTARY_SUBFOLDER = "Hồ sơ bổ sung"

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


def get_checklist_codes_for_vessel(
    port_operation: str,
    is_agricultural: bool = False,
    is_animal_product: bool = False,
) -> List[str]:
    """
    Sinh danh sách mã chứng từ chuẩn theo loại cảng & hàng kiểm dịch:
    - LOADING_PORT: 15 mục mặc định; thêm PHYTOSANITARY / VETERINARY_CERT ở cuối (tối đa 17 mục).
    - DISCHARGING_PORT: 19 mục mặc định; chèn PHYTOSANITARY / VETERINARY_CERT ngay sau BILL_OF_LADING (tối đa 21 mục).
    """
    op = normalize_port_operation(port_operation)
    if op == "DISCHARGING_PORT":
        head = list(DISCHARGING_PORT_CODES[:5])
        tail = list(DISCHARGING_PORT_CODES[5:])
        cond: List[str] = []
        if is_agricultural:
            cond.append("PHYTOSANITARY")
        if is_animal_product:
            cond.append("VETERINARY_CERT")
        return head + cond + tail
    codes = list(LOADING_PORT_CODES)
    if is_agricultural:
        codes.append("PHYTOSANITARY")
    if is_animal_product:
        codes.append("VETERINARY_CERT")
    return codes


def _build_checklist_meta(
    port_operation: str,
    is_agricultural: bool = False,
    is_animal_product: bool = False,
) -> List[Dict[str, Any]]:
    codes = get_checklist_codes_for_vessel(port_operation, is_agricultural, is_animal_product)
    return [
        {
            "doc_type": code,
            "doc_name": DOC_TYPE_INFO[code]["vn_name"],
            "en_name": DOC_TYPE_INFO[code]["en_name"],
            "purpose_vi": DOC_TYPE_INFO[code]["purpose_vi"],
            "purpose_en": DOC_TYPE_INFO[code]["purpose_en"],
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
) -> None:
    """Đồng bộ bảng checklist_items theo (port_operation, is_agricultural, is_animal_product), bảo toàn is_manual_verified."""
    cursor.execute("SELECT doc_type, is_manual_verified FROM checklist_items WHERE vessel_id = ?", (vessel_id,))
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

    target_items = _build_checklist_meta(port_operation, is_agricultural, is_animal_product)
    target_codes = [it["doc_type"] for it in target_items]
    existing_codes = [r["doc_type"] for r in old_rows]

    if existing_codes == target_codes:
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
        expected_codes = get_checklist_codes_for_vessel(norm_op, is_agri, is_animal)
        if existing_codes != expected_codes:
            _sync_vessel_checklist_rows(cursor, vid, norm_op, is_agri, is_animal)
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
            alert_enabled INTEGER DEFAULT 1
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
            FOREIGN KEY (vessel_id) REFERENCES vessels(id) ON DELETE CASCADE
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

    conn.commit()
    conn.close()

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


def get_file_record_internal(file_id: int) -> Optional[Dict[str, Any]]:
    """Lấy bản ghi file đầy đủ kèm đường dẫn vật lý (có hỗ trợ sub_folder Hồ sơ bổ sung)."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM uploaded_files WHERE id = ?", (file_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return None
    f_dict = dict(row)
    cursor.execute(
        "SELECT storage_folder, vessel_name, voyage_no, eta_date, gdrive_folder_id FROM vessels WHERE id = ?",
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

    for item in _build_checklist_meta(v_op_code, bool(is_agri_int), bool(is_animal_int)):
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
    cursor.execute("SELECT * FROM vessels WHERE id = ?", (vessel_id,))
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
    cursor.execute("SELECT id, alert_before_hours, alert_enabled FROM vessels WHERE id = ?", (vessel_id,))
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
            WHERE vessel_id = ? AND doc_type = ? AND LOWER(file_ext) = ? AND is_wrong_vessel = 0
            """,
            (vessel_id, doc_type, ext_norm),
        )
    else:
        cursor.execute(
            "SELECT COUNT(*) AS cnt FROM uploaded_files WHERE vessel_id = ? AND doc_type = ? AND is_wrong_vessel = 0",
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

    cursor.execute("SELECT * FROM vessels WHERE id = ?", (vessel_id,))
    vessel = cursor.fetchone()
    if not vessel:
        conn.close()
        return {}

    cursor.execute("SELECT * FROM uploaded_files WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    files = [dict(r) for r in cursor.fetchall()]

    cursor.execute("SELECT * FROM checklist_items WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    checklist_items = [dict(r) for r in cursor.fetchall()]
    active_codes = {item["doc_type"] for item in checklist_items}

    total_files = len(files)
    all_wrong_vessel_files = [f for f in files if f["is_wrong_vessel"] == 1]
    wrong_mismatch_files = [f for f in all_wrong_vessel_files if f.get("error_code") != "UNVERIFIED_VESSEL"]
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


def _sanitize_file_for_response(r: sqlite3.Row) -> Dict[str, Any]:
    """Chuyển đổi bản ghi file sang JSON-safe dict, tuyệt đối không lộ đường dẫn vật lý."""
    f_dict = dict(r)
    f_dict.pop("file_path", None)
    try:
        f_dict["extracted_codes"] = json.loads(f_dict.pop("extracted_codes_json", "[]") or "[]")
    except Exception:
        f_dict["extracted_codes"] = []
    info = DOC_TYPE_INFO.get(f_dict["doc_type"], {})
    f_dict["doc_type_name"] = info.get("en_name", info.get("name", f_dict["doc_type"]))
    f_dict["doc_type_vn_name"] = info.get("vn_name", f_dict["doc_type"])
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


def get_vessel_detail(vessel_id: int) -> Dict[str, Any]:
    """Lấy thông tin chi tiết của 1 tàu kèm Checklist động, Hồ sơ bổ sung & cấu hình Báo thức ETA."""
    conn = get_connection()
    cursor = conn.cursor()

    cursor.execute("SELECT * FROM vessels WHERE id = ?", (vessel_id,))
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

    cursor.execute("SELECT * FROM checklist_items WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    checklist = [dict(r) for r in cursor.fetchall()]

    cursor.execute("SELECT * FROM uploaded_files WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    files = [_sanitize_file_for_response(r) for r in cursor.fetchall()]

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
        d_info = DOC_TYPE_INFO.get(d_type, {})
        item["doc_name"] = d_info.get("vn_name", item["doc_name"])
        item["doc_name_en"] = d_info.get("en_name", d_info.get("name", item["doc_name"]))
        item["purpose_vi"] = d_info.get("purpose_vi", "")
        item["purpose_en"] = d_info.get("purpose_en", "")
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
    cursor.execute("SELECT id FROM vessels ORDER BY id ASC")
    ids = [r["id"] for r in cursor.fetchall()]
    conn.close()
    return [get_vessel_detail(vid) for vid in ids]
