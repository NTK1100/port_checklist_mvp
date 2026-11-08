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

STANDARD_PRE_ARRIVAL_CODES: List[str] = [
    "SHIP_PARTICULARS",
    "LOA",
    "SI",
    "CREW_LIST",
    "SPECIAL_DECLARATION",
    "HEALTH_DECLARATION",
    "NOA",
    "STOWAGE_PLAN",
    "CARGO_MANIFEST",
    "BILL_OF_LADING",
]

DOC_TYPE_INFO: Dict[str, Dict[str, str]] = {
    "SHIP_PARTICULARS": {
        "code": "SHIP_PARTICULARS",
        "name": "Ship’s Particulars",
        "en_name": "Ship’s Particulars",
        "vn_name": "Bản khai thông tin tàu (Ship’s Particulars)",
    },
    "LOA": {
        "code": "LOA",
        "name": "Letter of Appointment (LOA)",
        "en_name": "Letter of Appointment (LOA)",
        "vn_name": "Giấy ủy quyền Đại lý (LOA – Letter Appointment)",
    },
    "SI": {
        "code": "SI",
        "name": "Shipping Instruction (SI)",
        "en_name": "Shipping Instruction (SI)",
        "vn_name": "Shipping Instruction - SI",
    },
    "CREW_LIST": {
        "code": "CREW_LIST",
        "name": "Crew List & Crew Effect Declaration",
        "en_name": "Crew List & Crew Effect Declaration",
        "vn_name": "Danh sách thuyền viên & Bản khai hành lý (Crew List & Crew Effect Declaration)",
    },
    "SPECIAL_DECLARATION": {
        "code": "SPECIAL_DECLARATION",
        "name": "Special Declarations (Arms, Cash, etc.)",
        "en_name": "Special Declarations (Arms, Cash, etc.)",
        "vn_name": "Bản khai các danh mục đặc biệt (Vũ khí, Tiền Mặt....)",
    },
    "HEALTH_DECLARATION": {
        "code": "HEALTH_DECLARATION",
        "name": "Maritime Declaration of Health",
        "en_name": "Maritime Declaration of Health",
        "vn_name": "Thông báo tình trạng y tế tàu (Maritime Declaration of Health)",
    },
    "NOA": {
        "code": "NOA",
        "name": "Notice of Arrival (NOA)",
        "en_name": "Notice of Arrival (NOA)",
        "vn_name": "Thông báo tàu đến (NOA – Notice of Arrival)",
    },
    "STOWAGE_PLAN": {
        "code": "STOWAGE_PLAN",
        "name": "Stowage Plan & Hatch Cover/Hold Plan",
        "en_name": "Stowage Plan & Hatch Cover/Hold Plan",
        "vn_name": "Sơ đồ xếp hàng (SP - Stowage Plan) & Sơ đồ các hầm hàng (Hatch Cover/Hold Plan)",
    },
    "CARGO_MANIFEST": {
        "code": "CARGO_MANIFEST",
        "name": "Cargo Manifest",
        "en_name": "Cargo Manifest",
        "vn_name": "Bản lược khai hàng hóa (Cargo Manifest)",
    },
    "BILL_OF_LADING": {
        "code": "BILL_OF_LADING",
        "name": "Bill of Lading (B/L)",
        "en_name": "Bill of Lading (B/L)",
        "vn_name": "Vận đơn đường biển (B/L – Bill of Lading)",
    },
    "SUPPLEMENTARY": {
        "code": "SUPPLEMENTARY",
        "name": "Supplementary Docs",
        "en_name": "Supplementary Docs",
        "vn_name": "Hồ sơ bổ sung",
    },
    "UNCLASSIFIED": {
        "code": "UNCLASSIFIED",
        "name": "Out-of-Checklist Document",
        "en_name": "Out-of-Checklist Document",
        "vn_name": "Chứng từ ngoài checklist tiêu chuẩn",
    },
}


def _build_pre_arrival_checklist() -> List[Dict[str, Any]]:
    return [
        {
            "doc_type": code,
            "doc_name": DOC_TYPE_INFO[code]["vn_name"],
            "en_name": DOC_TYPE_INFO[code]["en_name"],
            "requires_count_match": 0,
        }
        for code in STANDARD_PRE_ARRIVAL_CODES
    ]


VESSEL_TYPES: Dict[str, Dict[str, Any]] = {
    "BULK_CARRIER": {
        "code": "BULK_CARRIER",
        "label": "Tàu hàng rời",
        "en_label": "Bulk Carrier",
        "checklist": _build_pre_arrival_checklist(),
    },
    "EQUIPMENT_CARGO": {
        "code": "EQUIPMENT_CARGO",
        "label": "Tàu hàng thiết bị",
        "en_label": "Equipment Cargo Vessel",
        "checklist": _build_pre_arrival_checklist(),
    },
    "BAGGED_CARGO": {
        "code": "BAGGED_CARGO",
        "label": "Tàu hàng đóng bao",
        "en_label": "Bagged Cargo Vessel",
        "checklist": _build_pre_arrival_checklist(),
    },
}

DEFAULT_USERS = [
    {
        "username": "admin",
        "full_name": "Quản trị viên Hệ thống",
        "password": "Admin@123",
        "role": "ADMIN",
    },
    {
        "username": "ops_kien",
        "full_name": "Nguyễn Trung Kiên (Chuyên viên Chứng từ)",
        "password": "Ops@123",
        "role": "OPS",
    },
    {
        "username": "viewer",
        "full_name": "Ban Giám đốc / Cảng vụ",
        "password": "View@123",
        "role": "VIEWER",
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
            # Chuỗi cũ không có hậu tố múi giờ: giả định mặc định đang ở GMT+7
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


def _migrate_legacy_data_if_needed() -> None:
    """
    Nâng cấp mượt dữ liệu DB cũ (từ các phiên bản trước hoặc khi khôi phục port_checklist_backup.db từ Drive):
    1. Chuyển đổi 3 loại tàu cũ sang 3 loại tàu mới (BULK_CARRIER, EQUIPMENT_CARGO, BAGGED_CARGO).
    2. Chuyển đổi mã chứng từ cũ (MANIFEST -> CARGO_MANIFEST, BL -> BILL_OF_LADING, khác -> SUPPLEMENTARY).
    3. Đồng bộ checklist_items sang đầy đủ 10 chứng từ Pre-Arrival chuẩn.
    """
    conn = get_connection()
    cursor = conn.cursor()

    # 1. Cập nhật uploaded_files doc_type cũ trước khi đồng bộ checklist
    cursor.execute("UPDATE uploaded_files SET doc_type = 'CARGO_MANIFEST' WHERE doc_type = 'MANIFEST'")
    cursor.execute("UPDATE uploaded_files SET doc_type = 'BILL_OF_LADING' WHERE doc_type = 'BL'")
    cursor.execute(
        "UPDATE uploaded_files SET doc_type = 'SUPPLEMENTARY' WHERE doc_type IN ('VGM', 'PORT_CLEARANCE', 'MATES_RECEIPT')"
    )

    # 2. Kiểm tra từng tàu
    cursor.execute("SELECT id, vessel_type, vessel_type_label FROM vessels")
    vessel_rows = [dict(r) for r in cursor.fetchall()]
    vessels_to_recalc: List[int] = []

    for v in vessel_rows:
        vid = v["id"]
        norm_type = normalize_vessel_type(v["vessel_type"])
        v_info = VESSEL_TYPES[norm_type]
        if v["vessel_type"] != norm_type or v["vessel_type_label"] != v_info["label"]:
            cursor.execute(
                "UPDATE vessels SET vessel_type = ?, vessel_type_label = ? WHERE id = ?",
                (norm_type, v_info["label"], vid),
            )

        cursor.execute("SELECT doc_type, is_manual_verified FROM checklist_items WHERE vessel_id = ?", (vid,))
        chk_rows = [dict(r) for r in cursor.fetchall()]
        existing_types = [r["doc_type"] for r in chk_rows]

        if existing_types != STANDARD_PRE_ARRIVAL_CODES:
            verified_map: Dict[str, int] = {}
            for r in chk_rows:
                dt = r["doc_type"]
                if dt == "MANIFEST":
                    dt = "CARGO_MANIFEST"
                elif dt == "BL":
                    dt = "BILL_OF_LADING"
                verified_map[dt] = max(verified_map.get(dt, 0), int(r.get("is_manual_verified") or 0))

            cursor.execute("DELETE FROM checklist_items WHERE vessel_id = ?", (vid,))
            for item in v_info["checklist"]:
                mv = verified_map.get(item["doc_type"], 0)
                cursor.execute(
                    """
                    INSERT INTO checklist_items (
                        vessel_id, doc_type, doc_name, is_required,
                        requires_count_match, expected_count, actual_count,
                        file_count, status, note, is_manual_verified
                    ) VALUES (?, ?, ?, 1, 0, 0, 0, 0, 'MISSING', '✕ Chưa nộp', ?)
                    """,
                    (vid, item["doc_type"], item["doc_name"], mv),
                )
            vessels_to_recalc.append(vid)

    conn.commit()
    conn.close()

    for vid in vessels_to_recalc:
        recalculate_vessel_status(vid)


def init_db() -> None:
    """Khởi tạo các bảng SQLite, migrate cột/dữ liệu mới và seed 3 user mặc định."""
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
            created_at TEXT NOT NULL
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
            uploaded_by TEXT DEFAULT 'ops_kien',
            uploaded_at TEXT NOT NULL,
            FOREIGN KEY (vessel_id) REFERENCES vessels(id) ON DELETE CASCADE
        )
    """)

    cursor.execute("PRAGMA table_info(vessels)")
    vessel_cols = {row["name"] for row in cursor.fetchall()}
    if "gdrive_folder_id" not in vessel_cols:
        cursor.execute("ALTER TABLE vessels ADD COLUMN gdrive_folder_id TEXT DEFAULT ''")
    if "gdrive_folder_url" not in vessel_cols:
        cursor.execute("ALTER TABLE vessels ADD COLUMN gdrive_folder_url TEXT DEFAULT ''")

    cursor.execute("PRAGMA table_info(checklist_items)")
    chk_cols = {row["name"] for row in cursor.fetchall()}
    if "is_manual_verified" not in chk_cols:
        cursor.execute("ALTER TABLE checklist_items ADD COLUMN is_manual_verified INTEGER DEFAULT 0")

    cursor.execute("PRAGMA table_info(uploaded_files)")
    existing_cols = {row["name"] for row in cursor.fetchall()}
    if "uploaded_by" not in existing_cols:
        cursor.execute("ALTER TABLE uploaded_files ADD COLUMN uploaded_by TEXT DEFAULT 'ops_kien'")
    if "gdrive_file_id" not in existing_cols:
        cursor.execute("ALTER TABLE uploaded_files ADD COLUMN gdrive_file_id TEXT DEFAULT ''")
    if "gdrive_view_url" not in existing_cols:
        cursor.execute("ALTER TABLE uploaded_files ADD COLUMN gdrive_view_url TEXT DEFAULT ''")
    if "sync_status" not in existing_cols:
        cursor.execute("ALTER TABLE uploaded_files ADD COLUMN sync_status TEXT DEFAULT 'LOCAL'")
    if "sub_folder" not in existing_cols:
        cursor.execute("ALTER TABLE uploaded_files ADD COLUMN sub_folder TEXT DEFAULT ''")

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


# ==================== INTERNAL STORAGE PATH HELPERS (NO PATH DISCLOSURE TO CLIENT) ====================

def get_vessel_storage_abs_path(vessel_id: int) -> Optional[str]:
    """Chỉ dùng nội bộ trên Backend để lấy thư mục vật lý của tàu, tuyệt đối không trả về qua API."""
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT storage_folder FROM vessels WHERE id = ?", (vessel_id,))
    row = cursor.fetchone()
    conn.close()
    if not row:
        return None
    rel = row["storage_folder"].replace("./", "").strip("/")
    abs_p = os.path.abspath(os.path.join(BASE_DIR, rel))
    if not abs_p.startswith(os.path.abspath(STORAGE_ROOT)):
        return None
    os.makedirs(abs_p, exist_ok=True)
    return abs_p


def get_vessel_folder_meta_internal(vessel_id: int) -> Dict[str, str]:
    """Lấy tên thư mục chuẩn (VD: 2026-10-26_MV_BINH_HOA) và gdrive_folder_id phục vụ đồng bộ Google Drive."""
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
        rel_folder = v_row["storage_folder"].replace("./", "").strip("/")
        abs_vessel = os.path.abspath(os.path.join(BASE_DIR, rel_folder))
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
) -> Dict[str, Any]:
    """Tạo tàu mới với 1 trong 3 loại tàu và tự sinh đủ 10 chứng từ Pre-Arrival."""
    v_type_code = normalize_vessel_type(vessel_type)
    v_type_info = VESSEL_TYPES[v_type_code]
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
            expected_bl_count, status_color, status_summary, created_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, 0, 'RED', 'Chưa có chứng từ', ?)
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
        ),
    )
    vessel_id = cursor.lastrowid

    for item in v_type_info["checklist"]:
        cursor.execute(
            """
            INSERT INTO checklist_items (
                vessel_id, doc_type, doc_name, is_required,
                requires_count_match, expected_count, actual_count,
                file_count, status, note
            ) VALUES (?, ?, ?, 1, 0, 0, 0, 0, 'MISSING', '✕ Chưa nộp')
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
) -> Dict[str, Any]:
    """Cập nhật Tên tàu, Giờ ETA và Loại tàu (kèm đổi tên thư mục lưu trữ nếu thay đổi)."""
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
        SET vessel_name = ?, eta = ?, eta_date = ?, vessel_type = ?, vessel_type_label = ?, storage_folder = ?
        WHERE id = ?
        """,
        (v_name_clean, eta_clean, eta_date, v_type_code, v_type_info["label"], new_rel_storage_folder, vessel_id),
    )

    conn.commit()
    conn.close()

    detail = recalculate_vessel_status(vessel_id)
    detail["_old_folder_name"] = old_folder_meta["folder_name"]
    detail["_new_folder_name"] = new_folder_name
    return detail


def get_next_sequence_number(
    vessel_id: int,
    doc_type: str,
    file_ext: str = "",
    conn: Optional[sqlite3.Connection] = None,
) -> int:
    """
    Tính số thứ tự cho file mới theo (vessel_id, doc_type, file_ext).
    """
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
    Tính toán lại trạng thái Checklist (không đếm B/L, bỏ ngoặc B/L):
    - Chưa có file: MISSING -> '✕ Chưa nộp' (RED)
    - Có file chờ xác nhận (sai tàu): INCOMPLETE -> '— Chờ xác nhận' (ORANGE)
    - Có file hợp lệ / đã xác nhận: COMPLETED -> '✓ Đạt' (GREEN)
    - Hồ sơ bổ sung (SUPPLEMENTARY): tách riêng ở dòng cuối màu #0284C7 (Sky-600).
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

    total_files = len(files)
    all_wrong_vessel_files = [f for f in files if f["is_wrong_vessel"] == 1]
    unclassified_files = [f for f in files if f["doc_type"] == "UNCLASSIFIED"]
    pending_row_files = [f for f in files if f["is_wrong_vessel"] == 1 and f["doc_type"] != "UNCLASSIFIED"]
    valid_standard_files = [
        f for f in files if f["is_wrong_vessel"] == 0 and f["doc_type"] not in ("UNCLASSIFIED", "SUPPLEMENTARY")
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

    # Trạng thái tổng thể của tàu
    if total_files == 0:
        status_color = "RED"
        status_summary = "Cần xử lý · Chưa có chứng từ"
    elif len(all_wrong_vessel_files) > 0:
        status_color = "RED"
        status_summary = f"Cần xử lý · {len(all_wrong_vessel_files)} chứng từ sai tên tàu"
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
    """
    Quy toàn bộ cột ĐỐI CHIẾU về 3 trạng thái sạch sẽ (KHÔNG hiển thị số đếm B/L):
    1. Chưa nộp: RED '✕ Chưa nộp' / '✕ Missing'
    2. Chờ xác nhận: ORANGE '— Chờ xác nhận' / '— Pending Confirm'
    3. Đạt: GREEN '✓ Đạt' / '✓ Verified'
    """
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
    """
    Lấy thông tin chi tiết của 1 tàu kèm 10 hạng mục Pre-Arrival Checklist & danh sách Hồ sơ bổ sung.
    """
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

    cursor.execute("SELECT * FROM checklist_items WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    checklist = [dict(r) for r in cursor.fetchall()]

    cursor.execute("SELECT * FROM uploaded_files WHERE vessel_id = ? ORDER BY id ASC", (vessel_id,))
    files = [_sanitize_file_for_response(r) for r in cursor.fetchall()]

    conn.close()

    unclassified_files = [f for f in files if f["doc_type"] == "UNCLASSIFIED"]
    wrong_vessel_files = [f for f in files if f["is_wrong_vessel"] == 1 and f["doc_type"] != "UNCLASSIFIED"]
    supplementary_files = [f for f in files if f["doc_type"] == "SUPPLEMENTARY" and f["is_wrong_vessel"] == 0]

    for item in checklist:
        d_type = item["doc_type"]
        d_info = DOC_TYPE_INFO.get(d_type, {})
        item["doc_name"] = d_info.get("vn_name", item["doc_name"])
        item["doc_name_en"] = d_info.get("en_name", d_info.get("name", item["doc_name"]))
        item["files"] = [f for f in files if f["doc_type"] == d_type and f["is_wrong_vessel"] == 0]
        item["pending_files"] = [f for f in wrong_vessel_files if f["doc_type"] == d_type]
        m_info = _build_standardized_match_info(item, item["pending_files"])
        item["match_state"] = m_info["match_state"]
        item["match_label"] = m_info["match_label"]
        item["match_label_en"] = m_info["match_label_en"]

    completed_items = sum(1 for item in checklist if item["status"] == "COMPLETED" and len(item["files"]) > 0 and len(item["pending_files"]) == 0)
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
