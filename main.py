import os
import io
import math
import json
import base64
import shutil
import asyncio
from datetime import datetime, timezone, timedelta
from typing import List, Optional, Dict, Any, Tuple
from xml.sax.saxutils import escape as _xml_escape

import fitz  # PyMuPDF
import docx
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook
from openpyxl.styles import Font as XlFont, PatternFill, Alignment, Border, Side
from reportlab.lib import colors as rl_colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT, TA_CENTER
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (
    SimpleDocTemplate,
    Table,
    TableStyle,
    Paragraph,
    Spacer,
    PageBreak,
    KeepTogether,
)
from fastapi import FastAPI, UploadFile, File, Form, Query, HTTPException, Depends, Response, BackgroundTasks, status
from fastapi.responses import FileResponse, JSONResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from starlette.middleware.gzip import GZipMiddleware
from pydantic import BaseModel

from auth import (
    COOKIE_NAME,
    TOKEN_TTL_SECONDS,
    ALLOWED_UPLOAD_EXTS,
    hash_password,
    verify_password,
    create_session_token,
    validate_file_security,
    sanitize_filename,
    get_current_user,
    require_roles,
)
from database import (
    init_db,
    get_connection,
    create_vessel,
    update_vessel_info,
    get_vessel_detail,
    get_all_vessels,
    recalculate_vessel_status,
    get_next_sequence_number,
    get_vessel_storage_abs_path,
    get_vessel_folder_meta_internal,
    get_file_record_internal,
    get_user_by_username,
    get_user_by_id,
    list_all_users,
    count_active_admins,
    delete_user_by_id,
    log_audit_event,
    get_audit_logs,
    now_utc_iso,
    format_timestamp_tz,
    sanitize_sub_folder,
    SUPPLEMENTARY_SUBFOLDER,
    TRASH_RETENTION_DAYS,
    STANDARD_PRE_ARRIVAL_CODES,
    ALL_STANDARD_DOC_CODES,
    LOADING_PORT_CODES,
    DISCHARGING_PORT_CODES,
    PORT_OPERATIONS,
    VESSEL_TYPES,
    DOC_TYPE_INFO,
    update_vessel_alarm,
    soft_delete_vessel,
    soft_delete_file,
    soft_clear_vessel_files,
    purge_expired_trash,
    get_trash_contents,
    restore_vessel_from_trash,
    restore_file_from_trash,
    permanently_delete_vessel,
    permanently_delete_file,
    empty_trash,
    get_all_keyword_rules,
    update_keyword_rule,
    reset_keyword_rule,
    reset_all_keyword_rules,
    get_all_document_types,
    get_document_type_map,
    get_active_standard_doc_codes,
    get_checklist_codes_for_vessel,
    create_document_type,
    update_document_type,
    delete_document_type,
    STORAGE_ROOT,
    DB_PATH,
)
from parser_engine import parse_and_validate_file, build_standardized_filename, sanitize_token
from generate_samples import (
    seed_initial_vessels,
    generate_all_sample_files,
    generate_sample_file_for_vessel,
    SAMPLE_DIR,
    SAMPLE_DESCRIPTIONS,
    WRONG_VESSEL_TEST_FILES,
    create_pdf_file,
)
from gdrive_bridge_client import (
    is_bridge_enabled,
    get_bridge_status,
    set_bridge_config,
    enforce_env_bridge_priority,
    validate_bridge_url,
    test_bridge_url_live,
    ping_bridge,
    load_db_from_gdrive,
    load_db_from_gdrive_detailed,
    sync_db_to_gdrive,
    schedule_debounced_db_sync,
    bg_create_vessel_folder_and_sync,
    bg_rename_vessel_folder_and_sync,
    bg_upload_doc_and_sync,
    bg_rename_doc_and_sync,
    bg_delete_doc_and_sync,
    bg_batch_delete_docs_and_sync,
    bg_clear_vessel_folder_and_sync,
    bg_delete_vessel_folder_and_sync,
    bg_batch_delete_vessel_folders_and_sync,
    bg_restore_vessel_folder_and_sync,
    bg_restore_doc_and_sync,
    bg_permanent_delete_and_sync,
    fetch_vessel_folder_from_gdrive,
    rename_doc_on_gdrive_sync,
    download_doc_from_gdrive_if_missing,
)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_DIR = os.path.join(BASE_DIR, "static")
FONTS_DIR = os.path.join(BASE_DIR, "fonts")

os.makedirs(STATIC_DIR, exist_ok=True)
os.makedirs(STORAGE_ROOT, exist_ok=True)
os.makedirs(SAMPLE_DIR, exist_ok=True)
os.makedirs(FONTS_DIR, exist_ok=True)

app = FastAPI(
    title="PortCall Docs",
    version="4.1.0",
)
app.add_middleware(GZipMiddleware, minimum_size=500)


# ==================== PYDANTIC SCHEMAS ====================

class LoginRequest(BaseModel):
    username: str
    password: str


class VesselCreateItem(BaseModel):
    vessel_name: str
    eta: str
    vessel_type: str
    voyage_no: Optional[str] = ""
    port_operation: Optional[str] = "LOADING_PORT"
    port_name: Optional[str] = ""
    cargo_info: Optional[str] = ""
    sub_agent: Optional[str] = ""
    boarding_agent: Optional[str] = ""
    is_agricultural: Optional[bool] = False
    is_animal_product: Optional[bool] = False
    alert_before_hours: Optional[float] = 24.0
    alert_enabled: Optional[bool] = True


class VesselBatchCreateRequest(BaseModel):
    vessels: List[VesselCreateItem]


class VesselBatchDeleteRequest(BaseModel):
    vessel_ids: List[int]


class VesselUpdateRequest(BaseModel):
    vessel_name: str
    eta: str
    vessel_type: Optional[str] = None
    port_operation: Optional[str] = None
    port_name: Optional[str] = None
    cargo_info: Optional[str] = None
    sub_agent: Optional[str] = None
    boarding_agent: Optional[str] = None
    is_agricultural: Optional[bool] = None
    is_animal_product: Optional[bool] = None
    alert_before_hours: Optional[float] = None
    alert_enabled: Optional[bool] = None


class VesselAlarmUpdateRequest(BaseModel):
    alert_before_hours: Optional[float] = None
    alert_enabled: Optional[bool] = None


class ClassifyFileRequest(BaseModel):
    doc_type: str
    confirm_override: Optional[bool] = True
    replace_existing: Optional[bool] = False
    mark_checklist_completed: Optional[bool] = False


class ChecklistVerifyRequest(BaseModel):
    verified: bool = True
    doc_type_override: Optional[str] = None


class BatchDeleteFilesRequest(BaseModel):
    file_ids: List[int]


class BatchConfirmFilesRequest(BaseModel):
    file_ids: List[int]
    doc_type: Optional[str] = None
    doc_types_map: Optional[Dict[str, str]] = None


class SimulateSampleRequest(BaseModel):
    filenames: List[str]
    replace_existing: Optional[bool] = False


class UserCreateRequest(BaseModel):
    username: str
    full_name: str
    password: str
    role: str = "SGCL"


class UserUpdateRequest(BaseModel):
    role: Optional[str] = None
    is_active: Optional[bool] = None
    full_name: Optional[str] = None
    password: Optional[str] = None


class GDriveBridgeConfigRequest(BaseModel):
    bridge_url: str
    secret_key: Optional[str] = None


class GDriveSyncDirectionRequest(BaseModel):
    direction: Optional[str] = "PUSH"


class KeywordRuleUpdateRequest(BaseModel):
    primary_keywords: List[str] = []
    secondary_keywords: List[str] = []
    exclude_keywords: List[str] = []


class DocumentTypeCreateRequest(BaseModel):
    code: str
    name: str
    description: Optional[str] = ""
    apply_loading: bool = True
    apply_discharging: bool = True
    condition_type: str = "NONE"
    sort_order: Optional[int] = None
    primary_keywords: List[str] = []
    secondary_keywords: List[str] = []
    exclude_keywords: List[str] = []
    apply_to_existing_vessels: bool = True


class DocumentTypeUpdateRequest(BaseModel):
    name: str
    description: Optional[str] = ""
    apply_loading: bool = True
    apply_discharging: bool = True
    condition_type: str = "NONE"
    sort_order: Optional[int] = None
    primary_keywords: Optional[List[str]] = None
    secondary_keywords: Optional[List[str]] = None
    exclude_keywords: Optional[List[str]] = None
    apply_to_existing_vessels: bool = True


def _mime_for_ext(ext: str) -> str:
    ext = (ext or "").lower()
    if ext == ".pdf":
        return "application/pdf"
    if ext == ".docx":
        return "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    if ext == ".xlsx":
        return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    if ext in (".jpg", ".jpeg"):
        return "image/jpeg"
    if ext == ".png":
        return "image/png"
    return "application/octet-stream"


def _resolve_vietnamese_fonts() -> Dict[str, Optional[str]]:
    reg_candidates = [
        os.path.join(FONTS_DIR, "DejaVuSans.ttf"),
        os.path.join(FONTS_DIR, "VietnameseSans-Regular.ttf"),
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/segoeui.ttf",
    ]
    bold_candidates = [
        os.path.join(FONTS_DIR, "DejaVuSans-Bold.ttf"),
        os.path.join(FONTS_DIR, "VietnameseSans-Bold.ttf"),
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "C:/Windows/Fonts/arialbd.ttf",
        "C:/Windows/Fonts/segoeuib.ttf",
    ]
    reg_path = next((p for p in reg_candidates if os.path.exists(p)), None)
    bold_path = next((p for p in bold_candidates if os.path.exists(p)), reg_path)
    return {"regular": reg_path, "bold": bold_path}


def _tz_label(tz_offset: float) -> str:
    if tz_offset == 0:
        return "UTC"
    if float(tz_offset).is_integer():
        sign = "+" if tz_offset >= 0 else ""
        return f"GMT{sign}{int(tz_offset)}"
    sign = "+" if tz_offset >= 0 else "-"
    abs_val = abs(tz_offset)
    hrs = int(abs_val)
    mins = int(round((abs_val - hrs) * 60))
    return f"GMT{sign}{hrs}:{mins:02d}"


def _now_str_tz(tz_offset: float) -> str:
    target_tz = timezone(timedelta(hours=float(tz_offset)))
    return datetime.now(timezone.utc).astimezone(target_tz).strftime("%Y-%m-%d %H:%M:%S")


# ==================== STARTUP & STATIC ====================

@app.get("/health", include_in_schema=False)
async def health_check():
    """Endpoint chống ngủ đông siêu nhẹ cho Render Health Check & Cron (< 5ms, không chạm DB/Drive)."""
    return {"status": "ok"}


@app.on_event("startup")
def on_startup() -> None:
    """
    Khởi động nhanh cho Render Free (0.1 CPU / 512MB RAM):
    1. BẮT BUỘC ưu tiên biến môi trường GDRIVE_BRIDGE_URL làm nguồn số 1.
    2. Nếu Bridge đang bật, gọi LOAD_DB với timeout tối đa 12s (1 lần) để không bao giờ treo Health Check.
    3. Khởi tạo/migrate schema bảng DB & dọn thùng rác quá hạn 30 ngày.
    4. Chỉ sinh bộ file mẫu nếu thư mục sample_files_for_demo còn thiếu file (giảm tải CPU lúc cold-start).
    """
    enforce_env_bridge_priority()

    db_restore_state = "DISABLED"
    if is_bridge_enabled():
        db_restore_state = load_db_from_gdrive_detailed(DB_PATH, attempts=1, timeout=12)
        enforce_env_bridge_priority()

    init_db()
    try:
        purge_expired_trash(TRASH_RETENTION_DAYS)
    except Exception as exc:
        print(f"[Startup] Cảnh báo dọn thùng rác hết hạn: {exc}")

    try:
        missing_samples = any(
            not os.path.exists(os.path.join(SAMPLE_DIR, fname))
            for fname in SAMPLE_DESCRIPTIONS.keys()
        )
        if missing_samples:
            generate_all_sample_files()
    except Exception as exc:
        print(f"[Startup] Cảnh báo không thể tạo file mẫu: {exc}")

    conn = get_connection()
    row = conn.execute("SELECT COUNT(*) AS cnt FROM vessels").fetchone()
    vessel_cnt = row["cnt"] if row else 0
    conn.close()

    if db_restore_state in ("DISABLED", "NOT_FOUND") and vessel_cnt == 0:
        seed_initial_vessels(reset_existing=False)
        if db_restore_state == "NOT_FOUND":
            schedule_debounced_db_sync()
    elif db_restore_state == "RESTORED":
        print(f"[Startup] Đã khôi phục DB thực từ Google Drive ({vessel_cnt} tàu) — bỏ qua bước seed dữ liệu mẫu.")
    elif db_restore_state == "ERROR":
        print(f"[Startup] Cảnh báo: Không thể kết nối Google Drive lúc khởi động — giữ nguyên DB hiện hành ({vessel_cnt} tàu).")


@app.middleware("http")
async def add_no_cache_for_html(request, call_next):
    response = await call_next(request)
    if request.url.path in ("/", "/static/index.html") or request.url.path.endswith(".html"):
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
        response.headers["Pragma"] = "no-cache"
        response.headers["Expires"] = "0"
    return response


app.mount("/static", StaticFiles(directory=STATIC_DIR), name="static")


@app.get("/", include_in_schema=False)
def serve_spa():
    index_path = os.path.join(STATIC_DIR, "index.html")
    if not os.path.exists(index_path):
        return JSONResponse({"message": "Frontend index.html is being prepared."})
    return FileResponse(
        index_path,
        headers={
            "Cache-Control": "no-store, no-cache, must-revalidate, max-age=0",
            "Pragma": "no-cache",
            "Expires": "0",
        },
    )


# ==================== AUTHENTICATION API ====================

@app.post("/api/auth/login")
def login(payload: LoginRequest, response: Response):
    username = payload.username.strip()
    user = get_user_by_username(username)
    if not user or not verify_password(payload.password, user["password_hash"]):
        raise HTTPException(
            status_code=status.HTTP_401_UNAUTHORIZED,
            detail="Tên đăng nhập hoặc mật khẩu không chính xác.",
        )

    if not user.get("is_active"):
        raise HTTPException(
            status_code=status.HTTP_403_FORBIDDEN,
            detail="Tài khoản của bạn đã bị khóa bởi Quản trị viên.",
        )

    token = create_session_token(user["username"], user["role"])
    response.set_cookie(
        key=COOKIE_NAME,
        value=token,
        httponly=True,
        samesite="lax",
        max_age=TOKEN_TTL_SECONDS,
        path="/",
    )

    log_audit_event(
        username=user["username"],
        role=user["role"],
        action="LOGIN",
        details=f"Đăng nhập hệ thống ({user['full_name']})",
    )

    return {
        "message": "Đăng nhập thành công.",
        "user": {
            "id": user["id"],
            "username": user["username"],
            "full_name": user["full_name"],
            "role": user["role"],
            "is_active": bool(user["is_active"]),
        },
    }


@app.post("/api/auth/logout")
def logout(response: Response):
    response.delete_cookie(key=COOKIE_NAME, path="/")
    return {"message": "Đã đăng xuất."}


@app.get("/api/auth/me")
def get_me(current_user: Dict[str, Any] = Depends(get_current_user)):
    return {"user": current_user}


# ==================== USER MANAGEMENT (ADMIN ONLY) & AUDIT LOGS (ADMIN + SGCL) ====================

@app.get("/api/users")
def api_list_users(current_user: Dict[str, Any] = Depends(require_roles("ADMIN"))):
    return {"users": list_all_users()}


@app.post("/api/users")
def api_create_user(
    payload: UserCreateRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    uname = payload.username.strip().lower()
    if not uname or len(uname) < 3:
        raise HTTPException(status_code=400, detail="Username phải có ít nhất 3 ký tự.")
    role_up = (payload.role or "SGCL").strip().upper()
    if role_up not in ("ADMIN", "SGCL"):
        raise HTTPException(status_code=400, detail="Role không hợp lệ (Chỉ hỗ trợ ADMIN hoặc SGCL).")
    if not payload.password or len(payload.password) < 6:
        raise HTTPException(status_code=400, detail="Mật khẩu phải có ít nhất 6 ký tự.")
    if get_user_by_username(uname):
        raise HTTPException(status_code=400, detail=f"Tài khoản '{uname}' đã tồn tại.")

    now_str = now_utc_iso()
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        """
        INSERT INTO users (username, full_name, password_hash, role, is_active, created_at)
        VALUES (?, ?, ?, ?, 1, ?)
        """,
        (uname, payload.full_name.strip() or uname, hash_password(payload.password), role_up, now_str),
    )
    conn.commit()
    conn.close()

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="USER_MGMT",
        details=f"Tạo tài khoản mới '{uname}' với quyền {role_up}",
    )
    background_tasks.add_task(schedule_debounced_db_sync)

    return {"message": f"Đã tạo tài khoản '{uname}'.", "users": list_all_users()}


@app.put("/api/users/{user_id}")
def api_update_user(
    user_id: int,
    payload: UserUpdateRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    target = get_user_by_id(user_id)
    if not target:
        raise HTTPException(status_code=404, detail="Không tìm thấy tài khoản.")

    if target["id"] == current_user["id"]:
        if payload.is_active is False:
            raise HTTPException(status_code=400, detail="Không thể tự khóa tài khoản đang đăng nhập.")
        if payload.role and payload.role.strip().upper() != "ADMIN":
            raise HTTPException(status_code=400, detail="Không thể tự hạ quyền Quản trị viên của chính mình.")

    req_role = payload.role.strip().upper() if payload.role else ""
    if payload.role and req_role not in ("ADMIN", "SGCL"):
        raise HTTPException(status_code=400, detail="Role không hợp lệ (Chỉ hỗ trợ ADMIN hoặc SGCL).")

    new_role = req_role if req_role in ("ADMIN", "SGCL") else target["role"]
    new_active = (1 if payload.is_active else 0) if payload.is_active is not None else target["is_active"]
    new_fullname = payload.full_name.strip() if payload.full_name else target["full_name"]
    new_pw_hash = hash_password(payload.password) if (payload.password and len(payload.password) >= 6) else target["password_hash"]

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        """
        UPDATE users
        SET role = ?, is_active = ?, full_name = ?, password_hash = ?
        WHERE id = ?
        """,
        (new_role, new_active, new_fullname, new_pw_hash, user_id),
    )
    conn.commit()
    conn.close()

    changes = []
    if new_role != target["role"]:
        changes.append(f"Role: {target['role']} -> {new_role}")
    if new_active != target["is_active"]:
        changes.append("Trạng thái: " + ("Mở khóa" if new_active == 1 else "Khóa tài khoản"))
    if payload.password:
        changes.append("Đặt lại mật khẩu")

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="USER_MGMT",
        details=f"Cập nhật tài khoản '{target['username']}' ({', '.join(changes) or 'Cập nhật thông tin'})",
    )
    background_tasks.add_task(schedule_debounced_db_sync)

    return {"message": f"Đã cập nhật tài khoản '{target['username']}'.", "users": list_all_users()}


@app.delete("/api/users/{user_id}")
def api_delete_user(
    user_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    """
    Xóa vĩnh viễn tài khoản người dùng (CHỈ ADMIN) với 3 quy tắc khóa an toàn:
    1. Chặn tự xóa tài khoản đang đăng nhập.
    2. Chặn xóa tài khoản ADMIN đang hoạt động cuối cùng trong hệ thống.
    3. Không xóa cascade dữ liệu nghiệp vụ (giữ nguyên uploaded_files & audit_logs cũ), ghi log DELETE_USER và đồng bộ Drive.
    """
    target = get_user_by_id(user_id)
    if not target:
        raise HTTPException(status_code=404, detail="Không tìm thấy tài khoản.")

    if target["id"] == current_user["id"]:
        raise HTTPException(status_code=400, detail="Không thể tự xóa tài khoản đang đăng nhập.")

    if (target.get("role") or "").upper() == "ADMIN" and int(target.get("is_active", 0)) == 1:
        if count_active_admins() <= 1:
            raise HTTPException(status_code=400, detail="Không thể xóa Quản trị viên hoạt động cuối cùng của hệ thống")

    delete_user_by_id(user_id)

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="DELETE_USER",
        details=f"Admin '{current_user['username']}' đã xóa vĩnh viễn tài khoản '{target['username']}' ({target['full_name']} · {target['role']})",
    )
    background_tasks.add_task(schedule_debounced_db_sync)

    return {"message": f"Đã xóa vĩnh viễn tài khoản '{target['username']}'.", "users": list_all_users()}


@app.get("/api/audit-logs")
def api_get_audit_logs(current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL"))):
    return {"logs": get_audit_logs(limit=250)}


# ==================== GOOGLE DRIVE BRIDGE ADMIN API ====================

@app.get("/api/gdrive/status")
def api_get_gdrive_status(
    refresh: bool = Query(False),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    st = get_bridge_status()
    if is_bridge_enabled() and (refresh or not st.get("drive_owner_email") or st.get("ocr_capability_ready") is None):
        ping_bridge()
        st = get_bridge_status()
    return st


@app.post("/api/admin/gdrive-config")
def api_save_gdrive_config(
    payload: GDriveBridgeConfigRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    raw_url = (payload.bridge_url or "").strip()
    try:
        clean_url = validate_bridge_url(raw_url)
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    if not clean_url:
        set_bridge_config("", payload.secret_key)
        log_audit_event(
            username=current_user["username"],
            role=current_user["role"],
            action="USER_MGMT",
            details="Chuyển cấu hình lưu trữ về chế độ cục bộ (Local Storage)",
        )
        return {
            "message": "Đã chuyển về chế độ lưu trữ cục bộ (Local Storage).",
            "gdrive": get_bridge_status(),
        }

    ping_res = test_bridge_url_live(clean_url, payload.secret_key, timeout=10)
    if not ping_res.get("ok"):
        raise HTTPException(
            status_code=400,
            detail=f"Không thể kết nối tới Google Apps Script Bridge: {ping_res.get('error')}",
        )

    set_bridge_config(clean_url, payload.secret_key, ping_result=ping_res)
    st = get_bridge_status()
    owner_hint = f" (Chủ sở hữu Drive: {st['drive_owner_email']})" if st.get("drive_owner_email") else ""

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="USER_MGMT",
        details=f"Kết nối và kích hoạt Google Drive Bridge thành công{owner_hint}",
    )
    background_tasks.add_task(schedule_debounced_db_sync)

    return {
        "message": f"Đã kết nối Google Drive Bridge thành công{owner_hint}!",
        "gdrive": st,
        "ping": {"status": "ok", **ping_res},
    }


@app.post("/api/admin/gdrive-sync")
def api_manual_gdrive_sync(
    payload: Optional[GDriveSyncDirectionRequest] = None,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    if not is_bridge_enabled():
        raise HTTPException(status_code=400, detail="Chưa cấu hình GDRIVE_BRIDGE_URL.")
    direction = (payload.direction if payload and payload.direction else "PUSH").upper()
    if direction == "PULL":
        state = load_db_from_gdrive_detailed(DB_PATH)
        if state == "ERROR":
            raise HTTPException(
                status_code=502,
                detail="Không thể kết nối Google Drive để tải Database. Đã giữ nguyên dữ liệu hiện hành.",
            )
        if state == "NOT_FOUND":
            sync_db_to_gdrive(DB_PATH, force=True)
            return {
                "message": "Chưa có bản backup trên Drive; đã tự động tạo bản backup mới từ dữ liệu hiện hành.",
                "gdrive": get_bridge_status(),
            }
        init_db()
        return {
            "message": "Đã khôi phục Database từ Google Drive thành công.",
            "gdrive": get_bridge_status(),
        }

    res = sync_db_to_gdrive(DB_PATH, force=True)
    if not res.get("ok"):
        raise HTTPException(status_code=400, detail=f"Đồng bộ thất bại: {res.get('error')}")
    return {
        "message": "Đã đồng bộ Database lên thư mục ẩn Google Drive thành công.",
        "gdrive": get_bridge_status(),
    }


# ==================== INTERNAL FILE PROCESSING HELPER ====================

def _preserve_unique_supplementary_filename(sub_dir: str, original_filename: str, replace_existing: bool = False) -> str:
    clean = sanitize_filename(original_filename)
    if replace_existing:
        return clean
    candidate = clean
    stem, ext = os.path.splitext(clean)
    idx = 2
    while os.path.exists(os.path.join(sub_dir, candidate)):
        candidate = f"{stem}_({idx}){ext}"
        idx += 1
    return candidate


def _process_and_store_single_file(
    vessel: Dict[str, Any],
    temp_file_path: str,
    original_filename: str,
    uploaded_by: str,
    replace_existing: bool = False,
    preset_gdrive_file_id: str = "",
    preset_gdrive_view_url: str = "",
    preset_sub_folder: str = "",
) -> Dict[str, Any]:
    """
    Đọc nội dung chứng từ, tự động phân loại theo 10 chứng từ Pre-Arrival & đối chiếu tên tàu:
    - Nếu file nằm trong subfolder "Hồ sơ bổ sung" (từ Drive sync): lưu thành SUPPLEMENTARY giữ nguyên tên gốc.
    - Nếu file bị cảnh báo WRONG_VESSEL hoặc UNCLASSIFIED (ngoài checklist):
      * Giữ ở trạng thái STAGED_WARNING (KHÔNG tự động đẩy lên Drive).
    - Nếu file hợp lệ thuộc 10 chứng từ chuẩn:
      * Đặt tên chuẩn [{MA_CHUAN}]_{Ten_Tau}.{ext} (chỉ thêm _(2) khi trùng loại + trùng định dạng).
    """
    vessel_id = vessel["id"]
    vessel_name = vessel["vessel_name"]

    abs_vessel_folder = get_vessel_storage_abs_path(vessel_id)
    if not abs_vessel_folder:
        raise HTTPException(status_code=500, detail="Không thể khởi tạo vùng lưu trữ cho tàu.")

    ext = os.path.splitext(original_filename)[1].lower() or ".pdf"
    sub_folder = sanitize_sub_folder(preset_sub_folder)

    conn = get_connection()
    cursor = conn.cursor()

    replaced_gdrive_items: List[Dict[str, str]] = []
    has_same_ext_conflict = False

    if sub_folder == SUPPLEMENTARY_SUBFOLDER:
        doc_type = "SUPPLEMENTARY"
        parsed = {
            "doc_type": "SUPPLEMENTARY",
            "detected_method": "DRIVE_SUPPLEMENTARY",
            "detected_keyword": SUPPLEMENTARY_SUBFOLDER,
            "detected_vessel_name": "",
            "is_wrong_vessel": 0,
            "error_code": "",
            "error_message": "",
            "extracted_count": 0,
            "extracted_codes": [],
            "extracted_text_preview": "",
        }
        is_warning = False
        sub_dir = os.path.join(abs_vessel_folder, SUPPLEMENTARY_SUBFOLDER)
        os.makedirs(sub_dir, exist_ok=True)
        stored_filename = sanitize_filename(original_filename)
        final_abs_path = os.path.join(sub_dir, stored_filename)
    else:
        parsed = parse_and_validate_file(
            file_path=temp_file_path,
            original_filename=original_filename,
            current_vessel_name=vessel_name,
        )
        doc_type = parsed["doc_type"]
        is_warning = bool(parsed["is_wrong_vessel"] == 1 or doc_type == "UNCLASSIFIED")

        if not is_warning:
            cursor.execute(
                """
                SELECT id, stored_filename, file_path, gdrive_file_id, sub_folder
                FROM uploaded_files
                WHERE vessel_id = ? AND doc_type = ? AND LOWER(file_ext) = ? AND is_wrong_vessel = 0 AND deleted_at IS NULL
                ORDER BY id ASC
                """,
                (vessel_id, doc_type, ext),
            )
            existing_same_ext_files = [dict(r) for r in cursor.fetchall()]

            if existing_same_ext_files and replace_existing:
                folder_meta = get_vessel_folder_meta_internal(vessel_id)
                for old_f in existing_same_ext_files:
                    old_abs = os.path.join(abs_vessel_folder, os.path.basename(old_f["stored_filename"]))
                    if os.path.exists(old_abs) and os.path.abspath(old_abs) != os.path.abspath(temp_file_path):
                        try:
                            os.remove(old_abs)
                        except Exception:
                            pass
                    cursor.execute("DELETE FROM uploaded_files WHERE id = ?", (old_f["id"],))
                    replaced_gdrive_items.append(
                        {
                            "gdrive_file_id": old_f.get("gdrive_file_id") or "",
                            "vessel_folder_name": folder_meta["folder_name"],
                            "stored_filename": old_f["stored_filename"],
                            "sub_folder": old_f.get("sub_folder") or "",
                        }
                    )
                seq_num = 1
            else:
                if existing_same_ext_files:
                    has_same_ext_conflict = True
                seq_num = get_next_sequence_number(vessel_id, doc_type, file_ext=ext, conn=conn)

            stored_filename = build_standardized_filename(doc_type, vessel_name, seq_num, ext)
        else:
            seq_num = get_next_sequence_number(vessel_id, doc_type, file_ext=ext, conn=conn)
            stored_filename = build_standardized_filename(doc_type, vessel_name, seq_num, ext)

        final_abs_path = os.path.join(abs_vessel_folder, stored_filename)
        while os.path.exists(final_abs_path) and os.path.abspath(final_abs_path) != os.path.abspath(temp_file_path):
            seq_num += 1
            stored_filename = build_standardized_filename(doc_type, vessel_name, seq_num, ext)
            final_abs_path = os.path.join(abs_vessel_folder, stored_filename)

    if os.path.abspath(temp_file_path) != os.path.abspath(final_abs_path):
        shutil.move(temp_file_path, final_abs_path)

    file_size = os.path.getsize(final_abs_path) if os.path.exists(final_abs_path) else 0
    now_str = now_utc_iso()

    if is_warning:
        initial_sync_status = "STAGED_WARNING"
    elif preset_gdrive_file_id:
        initial_sync_status = "SYNCED"
    else:
        initial_sync_status = "PENDING_SYNC" if is_bridge_enabled() else "LOCAL"

    cursor.execute(
        """
        INSERT INTO uploaded_files (
            vessel_id, original_filename, stored_filename, file_path,
            file_ext, file_size, doc_type, detected_method, detected_keyword,
            detected_vessel_name, is_wrong_vessel, error_code, error_message,
            extracted_count, extracted_codes_json, extracted_text_preview,
            uploaded_by, uploaded_at, gdrive_file_id, gdrive_view_url, sync_status, sub_folder
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """,
        (
            vessel_id,
            original_filename,
            stored_filename,
            os.path.join(sub_folder, stored_filename) if sub_folder else stored_filename,
            ext,
            file_size,
            doc_type,
            parsed["detected_method"],
            parsed["detected_keyword"],
            parsed["detected_vessel_name"],
            parsed["is_wrong_vessel"],
            parsed["error_code"],
            parsed["error_message"],
            0,
            "[]",
            parsed["extracted_text_preview"],
            uploaded_by,
            now_str,
            preset_gdrive_file_id,
            preset_gdrive_view_url,
            initial_sync_status,
            sub_folder,
        ),
    )
    file_id = cursor.lastrowid
    conn.commit()
    conn.close()

    return {
        "id": file_id,
        "original_filename": original_filename,
        "stored_filename": stored_filename,
        "abs_path": final_abs_path,
        "sub_folder": sub_folder,
        "ext": ext,
        "doc_type": doc_type,
        "is_wrong_vessel": parsed["is_wrong_vessel"],
        "is_warning": is_warning,
        "has_same_ext_conflict": has_same_ext_conflict,
        "base_standard_filename": build_standardized_filename(doc_type, vessel_name, 1, ext) if (not is_warning and doc_type != "SUPPLEMENTARY") else "",
        "replaced_gdrive_items": replaced_gdrive_items,
        "error_code": parsed.get("error_code", ""),
        "error_message": parsed["error_message"],
        "ocr_engine": parsed.get("ocr_engine", ""),
        "ocr_failed": bool(parsed.get("ocr_failed")),
        "ocr_error": parsed.get("ocr_error", ""),
        "uploaded_by": uploaded_by,
        "uploaded_at": now_str,
        "sync_status": initial_sync_status,
    }


# ==================== VESSELS & FILES API (PROTECTED BY RBAC) ====================

@app.get("/api/config")
def get_system_config(current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL"))):
    samples = []
    if os.path.exists(SAMPLE_DIR):
        for fname in sorted(os.listdir(SAMPLE_DIR)):
            fpath = os.path.join(SAMPLE_DIR, fname)
            if os.path.isfile(fpath) and fname in SAMPLE_DESCRIPTIONS:
                samples.append(
                    {
                        "filename": fname,
                        "size": os.path.getsize(fpath),
                        "ext": os.path.splitext(fname)[1].lower(),
                        "description": SAMPLE_DESCRIPTIONS.get(fname, "Chứng từ mẫu"),
                    }
                )

    dynamic_doc_types_list = get_all_document_types()
    dynamic_doc_type_map = get_document_type_map(include_special=True)
    dynamic_all_codes = [d["code"] for d in dynamic_doc_types_list]
    dynamic_loading_codes = get_checklist_codes_for_vessel("LOADING_PORT")
    dynamic_discharging_codes = get_checklist_codes_for_vessel("DISCHARGING_PORT")

    return {
        "vessel_types": VESSEL_TYPES,
        "port_operations": PORT_OPERATIONS,
        "doc_types": dynamic_doc_type_map,
        "document_types": dynamic_doc_types_list,
        "standard_doc_codes": dynamic_all_codes,
        "loading_doc_codes": dynamic_loading_codes,
        "discharging_doc_codes": dynamic_discharging_codes,
        "all_standard_doc_codes": dynamic_all_codes,
        "sample_files": samples,
        "gdrive": get_bridge_status(),
        "gdrive_status": get_bridge_status(),
    }


@app.get("/api/vessels")
def list_vessels(current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL"))):
    vessels = get_all_vessels()
    trash_info = get_trash_contents()
    stats = {
        "total": len(vessels),
        "red": sum(1 for v in vessels if v["status_color"] == "RED"),
        "orange": sum(1 for v in vessels if v["status_color"] == "ORANGE"),
        "green": sum(1 for v in vessels if v["status_color"] == "GREEN"),
        "total_files": sum(len(v.get("files", [])) for v in vessels),
        "trash_count": trash_info["total_count"],
    }
    return {
        "vessels": vessels,
        "stats": stats,
        "trash_count": trash_info["total_count"],
        "gdrive_status": get_bridge_status(),
    }


# ---------- STATIC BATCH ROUTES REGISTERED BEFORE /{vessel_id} ----------

@app.post("/api/vessels/batch")
def create_vessels_batch(
    payload: VesselBatchCreateRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    if not payload.vessels:
        raise HTTPException(status_code=400, detail="Danh sách tàu cần tạo không được để trống.")

    created = []
    for item in payload.vessels:
        if not item.vessel_name or not item.vessel_name.strip():
            continue
        clean_eta = (item.eta or now_utc_iso()).strip()
        v = create_vessel(
            vessel_name=item.vessel_name,
            eta=clean_eta,
            vessel_type=item.vessel_type or "BULK_CARRIER",
            voyage_no=item.voyage_no or "",
            port_operation=item.port_operation or "LOADING_PORT",
            port_name=item.port_name or "",
            cargo_info=item.cargo_info or "",
            sub_agent=item.sub_agent or "",
            boarding_agent=item.boarding_agent or "",
            is_agricultural=bool(item.is_agricultural),
            is_animal_product=bool(item.is_animal_product),
            alert_before_hours=24.0 if item.alert_before_hours is None else float(item.alert_before_hours),
            alert_enabled=True if item.alert_enabled is None else bool(item.alert_enabled),
        )
        created.append(v)
        folder_meta = get_vessel_folder_meta_internal(v["id"])
        background_tasks.add_task(bg_create_vessel_folder_and_sync, v["id"], folder_meta["folder_name"])

    if not created:
        raise HTTPException(status_code=400, detail="Vui lòng nhập tên tàu hợp lệ.")

    names_str = ", ".join(
        f"{v['vessel_name']} ({v.get('port_operation_label', '')})" for v in created
    )
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="CREATE_VESSEL",
        details=f"Tạo {len(created)} lịch tàu: {names_str}",
    )

    return {
        "message": f"Đã tạo {len(created)} lịch tàu.",
        "created_vessels": created,
    }


@app.post("/api/vessels/batch-delete")
def batch_delete_vessels(
    payload: VesselBatchDeleteRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """Đưa hàng loạt tàu đã tích chọn vào Thùng rác (Soft Delete đồng bộ Google Drive Trash)."""
    if not payload.vessel_ids:
        raise HTTPException(status_code=400, detail="Chưa chọn tàu nào để xóa.")

    deleted_names: List[str] = []
    drive_folders: List[Dict[str, str]] = []

    for vid in payload.vessel_ids:
        res = soft_delete_vessel(vid, deleted_by=current_user["username"])
        if not res:
            continue
        deleted_names.append(res["vessel_name"])
        drive_folders.append(
            {
                "gdrive_folder_id": res["gdrive_folder_id"],
                "folder_name": res["folder_name"],
            }
        )

    if deleted_names:
        log_audit_event(
            username=current_user["username"],
            role=current_user["role"],
            action="SOFT_DELETE",
            details=f"Chuyển {len(deleted_names)} tàu vào Thùng rác: {', '.join(deleted_names[:10])}",
        )
        background_tasks.add_task(bg_batch_delete_vessel_folders_and_sync, drive_folders)

    return {
        "message": f"Đã chuyển {len(deleted_names)} tàu vào Thùng rác (có thể khôi phục trong 30 ngày).",
        "deleted_count": len(deleted_names),
        "trash_count": get_trash_contents()["total_count"],
    }


def _report_i18n(lang: str) -> Dict[str, str]:
    is_en = (lang or "vi").lower() == "en"
    return {
        "title": "VESSEL PORT-CALL DOCUMENT CHECKLIST" if is_en else "PHIẾU KIỂM TRA HỒ SƠ TÀU CẬP CẢNG",
        "batch_title": "MULTI-VESSEL PORT-CALL SUMMARY REPORT" if is_en else "BÁO CÁO TỔNG HỢP HỒ SƠ NHIỀU TÀU CẬP CẢNG",
        "subtitle": "SGCL PORT-CALL PRE-ARRIVAL VERIFICATION REPORT · PORTCALL DOCS",
        "vessel_name": "Vessel Name:" if is_en else "Tên tàu:",
        "vessel_type": "Cargo Type:" if is_en else "Loại hàng:",
        "port_op": "Port Operation:" if is_en else "Loại cảng:",
        "port_name": "Port Name:" if is_en else "Cảng cập:",
        "cargo_info": "Cargo & Unit:" if is_en else "Hàng hóa & ĐVT:",
        "sub_agent": "Sub-Agent:" if is_en else "Đại lý tiếp nhận:",
        "sgcl_direct": "SGCL Direct" if is_en else "SGCL trực tiếp",
        "boarding_agent": "Boarding Agent:" if is_en else "NV hiện trường:",
        "agricultural": "Quarantine Cargo:" if is_en else "Hàng đặc thù (Kiểm dịch):",
        "agri_phyto": "Phytosanitary (Agricultural)" if is_en else "Kiểm dịch thực vật (Nông sản)",
        "agri_animal": "Veterinary (Animal Products)" if is_en else "Kiểm dịch động vật (Động vật)",
        "agri_none": "None" if is_en else "Không",
        "agri_yes": "Yes (Phytosanitary Required)" if is_en else "Có (Kiểm dịch thực vật)",
        "agri_no": "No" if is_en else "Không",
        "alarm_label": "ETA Alarm:" if is_en else "Báo thức ETA:",
        "alarm_off": "Off" if is_en else "Tắt",
        "eta": "ETA:" if is_en else "Giờ dự kiến đến (ETA):",
        "overall_status": "Overall Status:" if is_en else "Trạng thái tổng thể:",
        "progress": "Progress:" if is_en else "Tiến độ:",
        "items_unit": "docs" if is_en else "hạng mục",
        "inspector": "Inspector:" if is_en else "Người kiểm tra:",
        "exported_at": "Exported:" if is_en else "Ngày xuất:",
        "col_code": "DOC CODE" if is_en else "MÃ CHUẨN",
        "col_name": "DOCUMENT TYPE" if is_en else "LOẠI CHỨNG TỪ",
        "col_match": "VERIFICATION" if is_en else "ĐỐI CHIẾU",
        "col_files": "SUBMITTED FILES" if is_en else "CHỨNG TỪ ĐÃ NỘP",
        "col_uploader": "UPLOADED BY & TIME" if is_en else "NGƯỜI TẢI & THỜI GIAN",
        "missing": "✕ Missing" if is_en else "✕ Chưa nộp",
        "pending": "— Pending Confirm" if is_en else "— Chờ xác nhận",
        "verified": "✓ Verified" if is_en else "✓ Đạt",
        "supp_code": "SUPPLEMENTARY" if is_en else "HỒ SƠ BỔ SUNG",
        "supp_name": "Supplementary Docs (Drive Subfolder)" if is_en else "Hồ sơ bổ sung (Ngoài checklist)",
        "supp_saved": "✓ Supplementary Saved" if is_en else "✓ Đã lưu bổ sung",
        "supp_none": "— Optional" if is_en else "— Tùy chọn",
        "not_submitted": "Not submitted" if is_en else "Chưa nộp",
        "status_green": "✓ Complete (100% Checklist Verified)" if is_en else "✓ Đạt (Đủ hồ sơ 100%)",
        "status_orange": "— Incomplete (Missing / Pending Docs)" if is_en else "— Thiếu chứng từ (Đang bổ sung)",
        "status_red": "✕ Action Needed (Missing / Vessel Mismatch)" if is_en else "✕ Cần xử lý (Chưa nộp / Cảnh báo tàu)",
        "warnings_hdr": "CROSS-VALIDATION & STAGED ALERTS:" if is_en else "CẢNH BÁO KIỂM TRA CHÉO & CHỜ XÁC NHẬN:",
        "sig_agent": "SGCL AGENCY REPRESENTATIVE" if is_en else "ĐẠI DIỆN ĐẠI LÝ SGCL",
        "sig_ops": "DOCUMENTATION / BOARDING OFFICER" if is_en else "CHUYÊN VIÊN / NV HIỆN TRƯỜNG",
        "sig_note": "(Signature & Full Name)" if is_en else "(Ký, ghi rõ họ tên)",
    }


def _vessel_report_meta(
    vessel: Dict[str, Any],
    tr: Dict[str, str],
    lang: str,
    tz_offset: float,
) -> Dict[str, str]:
    is_en = (lang or "vi").lower() == "en"
    vtype_txt = vessel.get("vessel_type_en_label") if is_en else vessel.get("vessel_type_label")
    port_op_txt = vessel.get("port_operation_en_label") if is_en else vessel.get("port_operation_label")
    hours_val = float(vessel.get("alert_before_hours") if vessel.get("alert_before_hours") is not None else 24.0)
    hours_str = str(int(hours_val)) if hours_val.is_integer() else str(round(hours_val, 1))
    if vessel.get("alert_enabled", True):
        alarm_txt = f"{hours_str}h before ETA" if is_en else f"Trước {hours_str}h"
    else:
        alarm_txt = tr["alarm_off"]
    q_parts: List[str] = []
    if vessel.get("is_agricultural"):
        q_parts.append(tr["agri_phyto"])
    if vessel.get("is_animal_product"):
        q_parts.append(tr["agri_animal"])
    quarantine_txt = " · ".join(q_parts) if q_parts else tr["agri_none"]
    return {
        "vtype": vtype_txt or "",
        "port_op": port_op_txt or "",
        "port_name": vessel.get("port_name") or "—",
        "cargo_info": vessel.get("cargo_info") or "—",
        "sub_agent": vessel.get("sub_agent") or tr["sgcl_direct"],
        "boarding_agent": vessel.get("boarding_agent") or "—",
        "agri": quarantine_txt,
        "quarantine": quarantine_txt,
        "alarm": alarm_txt,
        "eta_disp": format_timestamp_tz(vessel["eta"], tz_offset),
    }


def _item_match_text_i18n(item: Dict[str, Any], tr: Dict[str, str]) -> str:
    m_state = item.get("match_state", "RED")
    if m_state == "GREEN":
        return tr["verified"]
    if m_state == "ORANGE":
        return tr["pending"]
    return tr["missing"]


def _overall_status_text(color: str, tr: Dict[str, str]) -> str:
    if color == "GREEN":
        return tr["status_green"]
    if color == "ORANGE":
        return tr["status_orange"]
    return tr["status_red"]


def _set_docx_table_fixed_widths(
    table: Any,
    col_widths_inches: List[float],
    cell_pad_dxa: int = 90,
) -> None:
    """Cấu hình bảng Word độ rộng cột cố định, tự xuống dòng trong ô và có đệm trái/phải."""
    table.autofit = False
    tbl_pr = table._tbl.tblPr
    tbl_layout = tbl_pr.find(qn("w:tblLayout"))
    if tbl_layout is None:
        tbl_layout = OxmlElement("w:tblLayout")
        tbl_pr.append(tbl_layout)
    tbl_layout.set(qn("w:type"), "fixed")

    tbl_w = tbl_pr.find(qn("w:tblW"))
    if tbl_w is None:
        tbl_w = OxmlElement("w:tblW")
        tbl_pr.append(tbl_w)
    tbl_w.set(qn("w:w"), str(int(round(sum(col_widths_inches) * 1440))))
    tbl_w.set(qn("w:type"), "dxa")

    tbl_mar = tbl_pr.find(qn("w:tblCellMar"))
    if tbl_mar is not None:
        tbl_pr.remove(tbl_mar)
    tbl_mar = OxmlElement("w:tblCellMar")
    for side, val in (("top", 60), ("bottom", 60), ("left", cell_pad_dxa), ("right", cell_pad_dxa)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tbl_mar.append(node)
    tbl_pr.append(tbl_mar)

    for idx, width_in in enumerate(col_widths_inches):
        if idx < len(table.columns):
            table.columns[idx].width = Inches(width_in)
    for row in table.rows:
        for idx, width_in in enumerate(col_widths_inches):
            if idx < len(row.cells):
                row.cells[idx].width = Inches(width_in)


def _calc_excel_row_height(
    texts_and_widths: List[Tuple[Any, float]],
    line_height: float = 15.5,
    min_height: float = 22.0,
) -> float:
    """Tính chiều cao dòng Excel theo số dòng tự xuống chữ để không bao giờ bị cắt chữ."""
    max_lines = 1
    for raw_val, col_w in texts_and_widths:
        txt = str(raw_val or "")
        if not txt:
            continue
        eff_w = max(8.0, float(col_w) - 3.0)
        lines_cnt = 0
        for part in txt.splitlines() or [""]:
            lines_cnt += max(1, math.ceil(len(part) / eff_w))
        if lines_cnt > max_lines:
            max_lines = lines_cnt
    return max(min_height, round(max_lines * line_height + 6.0, 1))


def _populate_excel_vessel_sheet(
    ws: Any,
    vessel: Dict[str, Any],
    current_user: Dict[str, Any],
    lang: str = "vi",
    tz_offset: float = 7.0,
) -> None:
    """Điền đầy đủ Metadata (wrap_text + merge rộng) & Checklist vào 1 sheet Excel chuẩn."""
    is_en = (lang or "vi").lower() == "en"
    tr = _report_i18n(lang)
    tz_str = _tz_label(tz_offset)
    now_str = _now_str_tz(tz_offset)
    meta = _vessel_report_meta(vessel, tr, lang, tz_offset)

    col_widths = [24, 42, 26, 42, 32]
    for i, w in enumerate(col_widths, start=1):
        ws.column_dimensions[chr(64 + i)].width = w

    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    meta_label_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    header_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    ws.merge_cells("A1:E1")
    ws["A1"] = f"{tr['title']} - {vessel['vessel_name']}"
    ws["A1"].font = XlFont(name="Arial", size=13, bold=True, color="0F172A")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 28

    meta_rows = [
        (tr["vessel_name"], vessel["vessel_name"], tr["vessel_type"], meta["vtype"]),
        (tr["port_op"], meta["port_op"], tr["port_name"], meta["port_name"]),
        (tr["cargo_info"], meta["cargo_info"], tr["agricultural"], meta["agri"]),
        (tr["sub_agent"], meta["sub_agent"], tr["boarding_agent"], meta["boarding_agent"]),
        (
            f"{tr['eta']} ({tz_str})",
            f"{meta['eta_disp']} ({meta['alarm']})",
            tr["progress"],
            f"{vessel['completed_checklist_count']}/{vessel['total_checklist_count']} {tr['items_unit']}",
        ),
        (
            tr["overall_status"],
            _overall_status_text(vessel["status_color"], tr),
            tr["inspector"],
            f"{current_user['full_name']} ({current_user['username']}) · {now_str} ({tz_str})",
        ),
    ]
    st_hex = "10B981" if vessel["status_color"] == "GREEN" else ("F59E0B" if vessel["status_color"] == "ORANGE" else "EF4444")

    for offset_idx, (la, va, lc, vc) in enumerate(meta_rows):
        rr = 3 + offset_idx
        ws.merge_cells(start_row=rr, start_column=4, end_row=rr, end_column=5)
        ws.cell(row=rr, column=1, value=la)
        ws.cell(row=rr, column=2, value=va)
        ws.cell(row=rr, column=3, value=lc)
        ws.cell(row=rr, column=4, value=vc)

        for ci in range(1, 6):
            cell = ws.cell(row=rr, column=ci)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if ci in (1, 3):
                cell.font = XlFont(name="Arial", size=10, bold=True, color="334155")
                cell.fill = meta_label_fill
            elif rr == 8 and ci == 2:
                cell.font = XlFont(name="Arial", size=10, bold=True, color=st_hex)
            elif rr == 3 and ci == 2:
                cell.font = XlFont(name="Arial", size=10, bold=True, color="0F172A")
            else:
                cell.font = XlFont(name="Arial", size=10, color="0F172A")

        ws.row_dimensions[rr].height = _calc_excel_row_height(
            [(la, col_widths[0]), (va, col_widths[1]), (lc, col_widths[2]), (vc, col_widths[3] + col_widths[4])]
        )

    headers = [tr["col_code"], tr["col_name"], tr["col_match"], tr["col_files"], f"{tr['col_uploader']} ({tz_str})"]
    for col_idx, h_text in enumerate(headers, start=1):
        cell = ws.cell(row=10, column=col_idx, value=h_text)
        cell.font = XlFont(name="Arial", size=10, bold=True, color="0F172A")
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws.row_dimensions[10].height = 26

    row_num = 11
    for item in vessel.get("checklist", []):
        row_files = item.get("files", []) + item.get("pending_files", [])
        m_state = item.get("match_state", "RED")
        m_label = _item_match_text_i18n(item, tr)
        doc_title = (item.get("doc_name_en") if is_en else item.get("doc_name")) or ""

        files_txt = "\n".join(f["stored_filename"] for f in row_files) if row_files else tr["not_submitted"]
        uploader_txt = (
            "\n".join(
                f"{f.get('uploaded_by', 'sgcl')} ({format_timestamp_tz(f.get('uploaded_at', ''), tz_offset)})"
                for f in row_files
            )
            if row_files
            else "—"
        )

        c1 = ws.cell(row=row_num, column=1, value=item["doc_type"])
        c2 = ws.cell(row=row_num, column=2, value=doc_title)
        c3 = ws.cell(row=row_num, column=3, value=m_label)
        c4 = ws.cell(row=row_num, column=4, value=files_txt)
        c5 = ws.cell(row=row_num, column=5, value=uploader_txt)

        color_hex = "10B981" if m_state == "GREEN" else ("F59E0B" if m_state == "ORANGE" else "EF4444")
        c1.font = XlFont(name="Arial", size=10, bold=True)
        c2.font = XlFont(name="Arial", size=10)
        c3.font = XlFont(name="Arial", size=10, bold=True, color=color_hex)
        c4.font = XlFont(name="Arial", size=9.5)
        c5.font = XlFont(name="Arial", size=9.5)

        for c in (c1, c2, c3, c4, c5):
            c.border = thin_border
            c.alignment = Alignment(vertical="top", wrap_text=True)

        ws.row_dimensions[row_num].height = _calc_excel_row_height(
            [
                (item["doc_type"], col_widths[0]),
                (doc_title, col_widths[1]),
                (m_label, col_widths[2]),
                (files_txt, col_widths[3]),
                (uploader_txt, col_widths[4]),
            ]
        )
        row_num += 1

    supp_files = vessel.get("supplementary_files", [])
    supp_fill = PatternFill(start_color="F0F9FF", end_color="F0F9FF", fill_type="solid")
    supp_status_txt = tr["supp_saved"] if supp_files else tr["supp_none"]
    supp_files_txt = "\n".join(f["stored_filename"] for f in supp_files) if supp_files else "—"
    supp_upl_txt = (
        "\n".join(
            f"{f.get('uploaded_by', 'sgcl')} ({format_timestamp_tz(f.get('uploaded_at', ''), tz_offset)})"
            for f in supp_files
        )
        if supp_files
        else "—"
    )

    cs1 = ws.cell(row=row_num, column=1, value=tr["supp_code"])
    cs2 = ws.cell(row=row_num, column=2, value=tr["supp_name"])
    cs3 = ws.cell(row=row_num, column=3, value=supp_status_txt)
    cs4 = ws.cell(row=row_num, column=4, value=supp_files_txt)
    cs5 = ws.cell(row=row_num, column=5, value=supp_upl_txt)

    cs1.font = XlFont(name="Arial", size=10, bold=True, color="0284C7")
    cs2.font = XlFont(name="Arial", size=10, color="0284C7")
    cs3.font = XlFont(name="Arial", size=10, bold=True, color="0284C7")
    cs4.font = XlFont(name="Arial", size=9.5, color="0F172A")
    cs5.font = XlFont(name="Arial", size=9.5, color="0F172A")
    for c in (cs1, cs2, cs3, cs4, cs5):
        c.fill = supp_fill
        c.border = thin_border
        c.alignment = Alignment(vertical="top", wrap_text=True)

    ws.row_dimensions[row_num].height = _calc_excel_row_height(
        [
            (tr["supp_code"], col_widths[0]),
            (tr["supp_name"], col_widths[1]),
            (supp_status_txt, col_widths[2]),
            (supp_files_txt, col_widths[3]),
            (supp_upl_txt, col_widths[4]),
        ]
    )


def _render_vessel_docx_section(
    doc: docx.Document,
    vessel: Dict[str, Any],
    current_user: Dict[str, Any],
    lang: str = "vi",
    tz_offset: float = 7.0,
) -> None:
    is_en = (lang or "vi").lower() == "en"
    tr = _report_i18n(lang)
    tz_str = _tz_label(tz_offset)
    now_str = _now_str_tz(tz_offset)
    meta = _vessel_report_meta(vessel, tr, lang, tz_offset)

    for sec in doc.sections:
        sec.left_margin = Inches(0.6)
        sec.right_margin = Inches(0.6)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)

    title_p = doc.add_paragraph()
    title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_title = title_p.add_run(f"{tr['title']}\n")
    r_title.bold = True
    r_title.font.size = Pt(14)
    r_sub = title_p.add_run(tr["subtitle"])
    r_sub.font.size = Pt(9)
    r_sub.font.color.rgb = RGBColor(100, 116, 139)

    # Bảng Metadata 2 cột cố định (50% - 50%), wrap text sạch sẽ, không dùng \t dễ đè chữ
    meta_table = doc.add_table(rows=7, cols=2)
    meta_table.style = "Table Grid"
    meta_pairs = [
        ((tr["vessel_name"], vessel["vessel_name"], True, None), (tr["vessel_type"], meta["vtype"], False, None)),
        ((tr["port_op"], meta["port_op"], False, None), (tr["port_name"], meta["port_name"], False, None)),
        ((tr["cargo_info"], meta["cargo_info"], False, None), (tr["agricultural"], meta["agri"], False, None)),
        ((tr["sub_agent"], meta["sub_agent"], False, None), (tr["boarding_agent"], meta["boarding_agent"], False, None)),
        (
            (tr["eta"], f"{meta['eta_disp']} ({tz_str}) · {tr['alarm_label']} {meta['alarm']}", False, None),
            (tr["progress"], f"{vessel['completed_checklist_count']}/{vessel['total_checklist_count']} {tr['items_unit']}", False, None),
        ),
        (
            (tr["overall_status"], _overall_status_text(vessel["status_color"], tr), True, vessel["status_color"]),
            (tr["exported_at"], f"{now_str} ({tz_str})", False, None),
        ),
    ]
    for r_idx, (left_item, right_item) in enumerate(meta_pairs):
        for c_idx, (lbl, val, is_b, color_key) in enumerate((left_item, right_item)):
            cell = meta_table.rows[r_idx].cells[c_idx]
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            rl = p.add_run(f"{lbl} ")
            rl.bold = True
            rl.font.size = Pt(9.5)
            rv = p.add_run(str(val))
            rv.bold = is_b
            rv.font.size = Pt(9.5)
            if color_key == "GREEN":
                rv.font.color.rgb = RGBColor(16, 185, 129)
            elif color_key == "ORANGE":
                rv.font.color.rgb = RGBColor(217, 119, 6)
            elif color_key == "RED":
                rv.font.color.rgb = RGBColor(220, 38, 38)

    insp_cell = meta_table.rows[6].cells[0].merge(meta_table.rows[6].cells[1])
    pi = insp_cell.paragraphs[0]
    pi.paragraph_format.space_before = Pt(1)
    pi.paragraph_format.space_after = Pt(1)
    ri_lbl = pi.add_run(f"{tr['inspector']} ")
    ri_lbl.bold = True
    ri_lbl.font.size = Pt(9.5)
    ri_val = pi.add_run(f"{current_user['full_name']} ({current_user['username']} · {current_user['role']})")
    ri_val.font.size = Pt(9.5)

    _set_docx_table_fixed_widths(meta_table, [3.5, 3.5], cell_pad_dxa=100)

    spacer_p = doc.add_paragraph()
    spacer_p.paragraph_format.space_before = Pt(2)
    spacer_p.paragraph_format.space_after = Pt(2)

    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    headers_text = [tr["col_code"], tr["col_name"], tr["col_match"], f"{tr['col_files']} ({tz_str})"]
    for idx, h_txt in enumerate(headers_text):
        hdr[idx].text = h_txt
        for run in hdr[idx].paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(9)

    for item in vessel.get("checklist", []):
        row_cells = table.add_row().cells
        row_cells[0].text = item["doc_type"]
        row_cells[1].text = (item.get("doc_name_en") if is_en else item.get("doc_name")) or ""
        for rc_p in row_cells[0].paragraphs + row_cells[1].paragraphs:
            for r in rc_p.runs:
                r.font.size = Pt(9)

        m_label = _item_match_text_i18n(item, tr)
        m_state = item.get("match_state", "RED")
        r_m = row_cells[2].paragraphs[0].add_run(m_label)
        r_m.bold = True
        r_m.font.size = Pt(9)
        if m_state == "GREEN":
            r_m.font.color.rgb = RGBColor(16, 185, 129)
        elif m_state == "ORANGE":
            r_m.font.color.rgb = RGBColor(217, 119, 6)
        else:
            r_m.font.color.rgb = RGBColor(220, 38, 38)

        row_files = item.get("files", []) + item.get("pending_files", [])
        if not row_files:
            row_cells[3].text = tr["not_submitted"]
        else:
            file_lines = [
                f"{f['stored_filename']} ({f['original_filename']} · {f.get('uploaded_by', 'sgcl')} · {format_timestamp_tz(f.get('uploaded_at', ''), tz_offset)})"
                for f in row_files
            ]
            row_cells[3].text = "\n".join(file_lines)
        for rc_p in row_cells[3].paragraphs:
            for r in rc_p.runs:
                r.font.size = Pt(8.5)

    supp_files = vessel.get("supplementary_files", [])
    s_cells = table.add_row().cells
    rs0 = s_cells[0].paragraphs[0].add_run(tr["supp_code"])
    rs0.bold = True
    rs0.font.size = Pt(9)
    rs0.font.color.rgb = RGBColor(2, 132, 199)
    rs1 = s_cells[1].paragraphs[0].add_run(tr["supp_name"])
    rs1.font.size = Pt(9)
    rs1.font.color.rgb = RGBColor(2, 132, 199)
    rs2 = s_cells[2].paragraphs[0].add_run(tr["supp_saved"] if supp_files else tr["supp_none"])
    rs2.bold = True
    rs2.font.size = Pt(9)
    rs2.font.color.rgb = RGBColor(2, 132, 199)
    if supp_files:
        s_cells[3].text = "\n".join(
            f"{f['stored_filename']} ({f.get('uploaded_by', 'sgcl')} · {format_timestamp_tz(f.get('uploaded_at', ''), tz_offset)})"
            for f in supp_files
        )
    else:
        s_cells[3].text = "—"
    for rc_p in s_cells[3].paragraphs:
        for r in rc_p.runs:
            r.font.size = Pt(8.5)

    _set_docx_table_fixed_widths(table, [1.35, 2.15, 1.30, 2.20], cell_pad_dxa=90)

    unclass_files = vessel.get("unclassified_files", [])
    if unclass_files:
        wp = doc.add_paragraph()
        w_run = wp.add_run(f"\n{tr['warnings_hdr']}\n")
        w_run.bold = True
        w_run.font.color.rgb = RGBColor(217, 119, 6)
        for uf in unclass_files:
            wp.add_run(f"• {uf['original_filename']}: {uf['error_message']}\n")

    sig_table = doc.add_table(rows=1, cols=2)
    s_cells_sig = sig_table.rows[0].cells
    p_left = s_cells_sig[0].paragraphs[0]
    p_left.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_left.add_run(f"\n{tr['sig_agent']}\n").bold = True
    p_left.add_run(f"{tr['sig_note']}\n\n\n")

    p_right = s_cells_sig[1].paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_right.add_run(f"\n{tr['sig_ops']}\n").bold = True
    p_right.add_run(f"{tr['sig_note']}\n\n\n")
    p_right.add_run(current_user["full_name"]).bold = True
    _set_docx_table_fixed_widths(sig_table, [3.5, 3.5], cell_pad_dxa=90)


@app.get("/api/vessels/batch-export/xlsx")
def batch_export_vessels_xlsx(
    ids: str = Query(..., description="Comma-separated vessel IDs"),
    lang: str = Query("vi"),
    tz_offset: float = Query(7.0),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    id_list = [int(x.strip()) for x in ids.split(",") if x.strip().isdigit()]
    vessels = [get_vessel_detail(vid) for vid in id_list]
    vessels = [v for v in vessels if v]
    if not vessels:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu hợp lệ để xuất báo cáo.")

    is_en = (lang or "vi").lower() == "en"
    tr = _report_i18n(lang)
    tz_str = _tz_label(tz_offset)
    now_str = _now_str_tz(tz_offset)

    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary" if is_en else "Tong_Hop"

    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )
    header_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")

    sum_col_widths = [6, 22, 18, 22, 20, 30, 24, 22, 26, 22, 34]
    for i, w in enumerate(sum_col_widths, start=1):
        ws_sum.column_dimensions[chr(64 + i)].width = w

    ws_sum.merge_cells("A1:K1")
    ws_sum["A1"] = tr["batch_title"]
    ws_sum["A1"].font = XlFont(name="Arial", size=13, bold=True, color="0F172A")
    ws_sum["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws_sum.row_dimensions[1].height = 28

    ws_sum["A2"] = f"{tr['exported_at']} {now_str} ({tz_str}) · {current_user['full_name']}"
    ws_sum["A2"].font = XlFont(name="Arial", size=9.5, color="475569")

    sum_headers = (
        [
            "#",
            "Vessel Name",
            "Port Op",
            "Port Name",
            "Cargo Type",
            "Cargo & Unit",
            "Sub-Agent",
            "Boarding Agent",
            "Quarantine",
            f"ETA ({tz_str})",
            "Status & Progress",
        ]
        if is_en
        else [
            "STT",
            "Tên tàu",
            "Loại cảng",
            "Cảng cập",
            "Loại hàng",
            "Hàng hóa & ĐVT",
            "Đại lý tiếp nhận",
            "NV hiện trường",
            "Kiểm dịch",
            f"ETA ({tz_str})",
            "Trạng thái & Tiến độ",
        ]
    )
    for c_idx, h in enumerate(sum_headers, start=1):
        cell = ws_sum.cell(row=4, column=c_idx, value=h)
        cell.font = XlFont(name="Arial", size=10, bold=True, color="0F172A")
        cell.fill = header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_sum.row_dimensions[4].height = 26

    for idx, v in enumerate(vessels, start=1):
        r = 4 + idx
        meta = _vessel_report_meta(v, tr, lang, tz_offset)
        vals = [
            idx,
            v["vessel_name"],
            meta["port_op"],
            meta["port_name"],
            meta["vtype"],
            meta["cargo_info"],
            meta["sub_agent"],
            meta["boarding_agent"],
            meta["agri"],
            f"{meta['eta_disp']} ({meta['alarm']})",
            f"{v['completed_checklist_count']}/{v['total_checklist_count']} · {_overall_status_text(v['status_color'], tr)}",
        ]
        st_hex = "10B981" if v["status_color"] == "GREEN" else ("F59E0B" if v["status_color"] == "ORANGE" else "EF4444")
        for c_idx, val in enumerate(vals, start=1):
            cell = ws_sum.cell(row=r, column=c_idx, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if c_idx == 11:
                cell.font = XlFont(name="Arial", size=10, bold=True, color=st_hex)
            else:
                cell.font = XlFont(name="Arial", size=10)
        ws_sum.row_dimensions[r].height = _calc_excel_row_height(list(zip(vals, sum_col_widths)))

    used_titles = {ws_sum.title}
    for v in vessels:
        base_title = sanitize_token(v["vessel_name"])[:25] or f"VESSEL_{v['id']}"
        title = base_title
        suffix = 2
        while title in used_titles:
            title = f"{base_title[:22]}_{suffix}"
            suffix += 1
        used_titles.add(title)
        ws = wb.create_sheet(title=title)
        _populate_excel_vessel_sheet(ws, v, current_user, lang=lang, tz_offset=tz_offset)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    filename = f"Bao_Cao_Nhieu_Tau_{now_str[:10]}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/api/vessels/batch-export/pdf")
def batch_export_vessels_pdf(
    ids: str = Query(..., description="Comma-separated vessel IDs"),
    lang: str = Query("vi"),
    tz_offset: float = Query(7.0),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    id_list = [int(x.strip()) for x in ids.split(",") if x.strip().isdigit()]
    vessels = [get_vessel_detail(vid) for vid in id_list]
    vessels = [v for v in vessels if v]
    if not vessels:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu hợp lệ để xuất báo cáo.")

    pdf_bytes = _build_vessels_pdf_bytes(vessels, current_user, lang=lang, tz_offset=tz_offset)
    filename = f"Bao_Cao_Nhieu_Tau_{_now_str_tz(tz_offset)[:10]}.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/api/vessels/batch-export/docx")
def batch_export_vessels_docx(
    ids: str = Query(..., description="Comma-separated vessel IDs"),
    lang: str = Query("vi"),
    tz_offset: float = Query(7.0),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """Xuất báo cáo tổng hợp & chi tiết nhiều tàu ra định dạng Word (.docx)."""
    id_list = [int(x.strip()) for x in ids.split(",") if x.strip().isdigit()]
    vessels = [get_vessel_detail(vid) for vid in id_list]
    vessels = [v for v in vessels if v]
    if not vessels:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu hợp lệ để xuất báo cáo.")

    is_en = (lang or "vi").lower() == "en"
    tr = _report_i18n(lang)
    tz_str = _tz_label(tz_offset)
    now_str = _now_str_tz(tz_offset)

    doc = docx.Document()
    for sec in doc.sections:
        sec.left_margin = Inches(0.55)
        sec.right_margin = Inches(0.55)
        sec.top_margin = Inches(0.55)
        sec.bottom_margin = Inches(0.55)

    head_p = doc.add_paragraph()
    head_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rh = head_p.add_run(f"{tr['batch_title']}\n")
    rh.bold = True
    rh.font.size = Pt(14)
    rs = head_p.add_run(f"{tr['exported_at']} {now_str} ({tz_str}) · {current_user['full_name']}")
    rs.font.size = Pt(9.5)
    rs.font.color.rgb = RGBColor(100, 116, 139)

    sum_headers = (
        ["#", "Vessel Name", "Port Op & Port", "Cargo & Phito", "Agents", f"ETA ({tz_str})", "Status"]
        if is_en
        else ["STT", "Tên tàu", "Loại cảng & Cảng", "Hàng hóa & Phito", "Đại lý / NV", f"ETA ({tz_str})", "Trạng thái"]
    )
    sum_table = doc.add_table(rows=1, cols=7)
    sum_table.style = "Table Grid"
    for idx, h_txt in enumerate(sum_headers):
        cell = sum_table.rows[0].cells[idx]
        cell.text = h_txt
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.size = Pt(8.5)

    for idx, v in enumerate(vessels, start=1):
        rc = sum_table.add_row().cells
        meta = _vessel_report_meta(v, tr, lang, tz_offset)
        rc[0].text = str(idx)
        rc[1].text = f"{v['vessel_name']}\n({meta['vtype']})"
        rc[2].text = f"{meta['port_op']}\n{meta['port_name']}"
        rc[3].text = f"{meta['cargo_info']}\nPhito: {meta['agri']}"
        rc[4].text = f"{meta['sub_agent']}\n{meta['boarding_agent']}"
        rc[5].text = f"{meta['eta_disp']}\n({meta['alarm']})"
        r_st = rc[6].paragraphs[0].add_run(
            f"{v['completed_checklist_count']}/{v['total_checklist_count']} · {_overall_status_text(v['status_color'], tr)}"
        )
        r_st.bold = True
        r_st.font.size = Pt(8.5)
        if v["status_color"] == "GREEN":
            r_st.font.color.rgb = RGBColor(16, 185, 129)
        elif v["status_color"] == "ORANGE":
            r_st.font.color.rgb = RGBColor(217, 119, 6)
        else:
            r_st.font.color.rgb = RGBColor(220, 38, 38)
        for ci in range(6):
            for rp in rc[ci].paragraphs:
                for rr in rp.runs:
                    rr.font.size = Pt(8.5)

    _set_docx_table_fixed_widths(sum_table, [0.45, 1.15, 1.05, 1.25, 1.10, 0.95, 1.20], cell_pad_dxa=75)

    for v in vessels:
        doc.add_page_break()
        _render_vessel_docx_section(doc, v, current_user, lang=lang, tz_offset=tz_offset)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    filename = f"Bao_Cao_Nhieu_Tau_{now_str[:10]}.docx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/api/vessels/{vessel_id}")
def get_single_vessel(
    vessel_id: int,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    vessel = get_vessel_detail(vessel_id)
    if not vessel:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")
    return vessel


@app.put("/api/vessels/{vessel_id}")
def edit_vessel_endpoint(
    vessel_id: int,
    payload: VesselUpdateRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """Cập nhật đầy đủ thông tin tàu, cảng xếp/dỡ, nông sản Phito, báo thức ETA & tự đồng bộ Checklist."""
    existing = get_vessel_detail(vessel_id)
    if not existing:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")
    if not payload.vessel_name or not payload.vessel_name.strip():
        raise HTTPException(status_code=400, detail="Tên tàu không được để trống.")

    folder_meta = get_vessel_folder_meta_internal(vessel_id)
    updated = update_vessel_info(
        vessel_id=vessel_id,
        vessel_name=payload.vessel_name,
        eta=payload.eta,
        vessel_type=payload.vessel_type,
        port_operation=payload.port_operation,
        port_name=payload.port_name,
        cargo_info=payload.cargo_info,
        sub_agent=payload.sub_agent,
        boarding_agent=payload.boarding_agent,
        is_agricultural=payload.is_agricultural,
        is_animal_product=payload.is_animal_product,
        alert_before_hours=payload.alert_before_hours,
        alert_enabled=payload.alert_enabled,
    )
    old_folder_name = updated.pop("_old_folder_name", folder_meta["folder_name"])
    new_folder_name = updated.pop("_new_folder_name", folder_meta["folder_name"])

    eta_fmt_vn = format_timestamp_tz(updated["eta"], 7.0)
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="CREATE_VESSEL",
        details=(
            f"Cập nhật thông tin tàu: {updated['vessel_name']} ({updated['port_operation_label']} · "
            f"{updated.get('port_name') or '—'} · ETA: {eta_fmt_vn} GMT+7)"
        ),
    )
    background_tasks.add_task(
        bg_rename_vessel_folder_and_sync,
        vessel_id,
        folder_meta["gdrive_folder_id"],
        old_folder_name,
        new_folder_name,
    )
    return {
        "message": f"Đã cập nhật thông tin tàu {updated['vessel_name']}.",
        "vessel": updated,
    }


@app.patch("/api/vessels/{vessel_id}/alarm")
def update_vessel_alarm_endpoint(
    vessel_id: int,
    payload: VesselAlarmUpdateRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """Chỉnh nhanh cấu hình báo thức trước giờ tàu cập cảng (ETA Alarm)."""
    existing = get_vessel_detail(vessel_id)
    if not existing:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    if payload.alert_before_hours is not None and (payload.alert_before_hours < 0 or payload.alert_before_hours > 720):
        raise HTTPException(status_code=400, detail="Số giờ cảnh báo phải nằm trong khoảng 0 đến 720 giờ.")

    updated = update_vessel_alarm(
        vessel_id=vessel_id,
        alert_before_hours=payload.alert_before_hours,
        alert_enabled=payload.alert_enabled,
    )
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="CREATE_VESSEL",
        details=(
            f"Cập nhật báo thức ETA tàu {updated['vessel_name']}: "
            f"{'Bật (' + str(updated['alert_before_hours']) + 'h trước ETA)' if updated['alert_enabled'] else 'Đã tắt'}"
        ),
    )
    background_tasks.add_task(schedule_debounced_db_sync)
    return {
        "message": f"Đã cập nhật cảnh báo ETA cho tàu {updated['vessel_name']}.",
        "vessel": updated,
    }


@app.get("/api/files/{file_id}/download")
def download_file_by_id(
    file_id: int,
    inline: bool = Query(False),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    rec = get_file_record_internal(file_id)
    if not rec or not rec.get("abs_file_path"):
        raise HTTPException(status_code=404, detail="Không tìm thấy chứng từ.")

    abs_file = rec["abs_file_path"]
    if not abs_file.startswith(os.path.abspath(STORAGE_ROOT)):
        raise HTTPException(status_code=403, detail="Truy cập file bị từ chối.")

    if not os.path.exists(abs_file) and rec.get("gdrive_file_id"):
        download_doc_from_gdrive_if_missing(rec["gdrive_file_id"], abs_file)

    if not os.path.exists(abs_file):
        raise HTTPException(status_code=404, detail="File chứng từ không tồn tại trên bộ nhớ đệm.")

    ext = (rec.get("file_ext") or "").lower()
    media_type = _mime_for_ext(ext)
    if inline:
        return FileResponse(
            path=abs_file,
            media_type=media_type,
            headers={"Content-Disposition": f'inline; filename="{rec["stored_filename"]}"'},
        )
    return FileResponse(
        path=abs_file,
        filename=rec["stored_filename"],
        media_type=media_type,
    )


# ==================== EXPORT INSPECTION REPORT (PDF / DOCX / XLSX) ====================

def _pdf_esc(val: Any) -> str:
    """Escape các ký tự XML (&, <, >) trước khi chèn vào ReportLab Paragraph."""
    return _xml_escape(str("" if val is None else val))


def _register_reportlab_fonts() -> Tuple[str, str]:
    """Đăng ký bộ font Unicode Tiếng Việt (DejaVuSans / Bold) cho ReportLab."""
    registered = set(pdfmetrics.getRegisteredFontNames())
    if "DejaVuSans" in registered and "DejaVuSans-Bold" in registered:
        return "DejaVuSans", "DejaVuSans-Bold"

    font_paths = _resolve_vietnamese_fonts()
    reg_path = font_paths.get("regular")
    bold_path = font_paths.get("bold") or reg_path
    if reg_path and os.path.exists(reg_path):
        try:
            if "DejaVuSans" not in registered:
                pdfmetrics.registerFont(TTFont("DejaVuSans", reg_path))
            if bold_path and os.path.exists(bold_path) and "DejaVuSans-Bold" not in registered:
                pdfmetrics.registerFont(TTFont("DejaVuSans-Bold", bold_path))
                pdfmetrics.registerFontFamily("DejaVuSans", normal="DejaVuSans", bold="DejaVuSans-Bold")
                return "DejaVuSans", "DejaVuSans-Bold"
            return "DejaVuSans", "DejaVuSans"
        except Exception as exc:
            print(f"[ExportPDF] Không thể nạp font DejaVuSans: {exc}")
    return "Helvetica", "Helvetica-Bold"


def _build_vessels_pdf_bytes(
    vessels: List[Dict[str, Any]],
    current_user: Dict[str, Any],
    lang: str = "vi",
    tz_offset: float = 7.0,
) -> bytes:
    """
    Xuất PDF bằng ReportLab Table + Paragraph tự động xuống dòng (word-wrap):
    - Bảng Metadata 2 cột tỷ lệ cố định 50% - 50%, padding tối thiểu 7pt mỗi bên, tuyệt đối không đè chữ.
    - Hỗ trợ đầy đủ Tiếng Việt Unicode (DejaVuSans) và ngắt trang tự động khi bảng dài.
    """
    is_en = (lang or "vi").lower() == "en"
    tr = _report_i18n(lang)
    tz_str = _tz_label(tz_offset)
    now_str = _now_str_tz(tz_offset)
    f_reg, f_bold = _register_reportlab_fonts()

    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf,
        pagesize=A4,
        leftMargin=36,
        rightMargin=36,
        topMargin=28,
        bottomMargin=30,
    )
    usable_w = A4[0] - 72  # ~523.27 pt

    st_banner_title = ParagraphStyle(
        "BannerTitle",
        fontName=f_bold,
        fontSize=12.5,
        leading=16.5,
        textColor=rl_colors.HexColor("#0F172A"),
        alignment=TA_LEFT,
    )
    st_banner_sub = ParagraphStyle(
        "BannerSub",
        fontName=f_reg,
        fontSize=7.8,
        leading=11.0,
        textColor=rl_colors.HexColor("#64748B"),
        alignment=TA_LEFT,
    )
    st_meta = ParagraphStyle(
        "MetaCell",
        fontName=f_reg,
        fontSize=8.4,
        leading=12.0,
        textColor=rl_colors.HexColor("#0F172A"),
        splitLongWords=1,
    )
    st_tbl_hdr = ParagraphStyle(
        "TblHeader",
        fontName=f_bold,
        fontSize=7.8,
        leading=10.5,
        textColor=rl_colors.HexColor("#1E293B"),
        splitLongWords=1,
    )
    st_cell = ParagraphStyle(
        "TblCell",
        fontName=f_reg,
        fontSize=8.0,
        leading=11.5,
        textColor=rl_colors.HexColor("#0F172A"),
        splitLongWords=1,
    )
    st_cell_bold = ParagraphStyle(
        "TblCellBold",
        fontName=f_bold,
        fontSize=7.7,
        leading=11.0,
        textColor=rl_colors.HexColor("#0F172A"),
        splitLongWords=1,
    )
    st_file = ParagraphStyle(
        "TblFile",
        fontName=f_reg,
        fontSize=7.5,
        leading=10.8,
        textColor=rl_colors.HexColor("#1E293B"),
        splitLongWords=1,
    )
    st_muted = ParagraphStyle(
        "TblMuted",
        fontName=f_reg,
        fontSize=7.8,
        leading=11.0,
        textColor=rl_colors.HexColor("#64748B"),
        splitLongWords=1,
    )
    st_warn_hdr = ParagraphStyle(
        "WarnHdr",
        fontName=f_bold,
        fontSize=8.5,
        leading=12.0,
        textColor=rl_colors.HexColor("#D97706"),
    )
    st_warn_item = ParagraphStyle(
        "WarnItem",
        fontName=f_reg,
        fontSize=7.8,
        leading=11.2,
        textColor=rl_colors.HexColor("#B45309"),
        leftIndent=8,
        splitLongWords=1,
    )
    st_sig = ParagraphStyle(
        "SigCenter",
        fontName=f_reg,
        fontSize=8.6,
        leading=12.5,
        textColor=rl_colors.HexColor("#0F172A"),
        alignment=TA_CENTER,
    )

    story: List[Any] = []
    for v_idx, vessel in enumerate(vessels):
        if v_idx > 0:
            story.append(PageBreak())

        meta = _vessel_report_meta(vessel, tr, lang, tz_offset)

        # 1. Banner Tiêu đề
        banner_tbl = Table(
            [[
                [
                    Paragraph(f"<b>{_pdf_esc(tr['title'])}</b>", st_banner_title),
                    Paragraph(_pdf_esc(tr["subtitle"]), st_banner_sub),
                ]
            ]],
            colWidths=[usable_w],
        )
        banner_tbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), rl_colors.HexColor("#F8FAFC")),
                    ("BOX", (0, 0), (-1, -1), 1.0, rl_colors.HexColor("#0F172A")),
                    ("LEFTPADDING", (0, 0), (-1, -1), 10),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 10),
                    ("TOPPADDING", (0, 0), (-1, -1), 8),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                ]
            )
        )
        story.append(banner_tbl)
        story.append(Spacer(1, 8))

        # 2. Bảng Metadata 2 cột tỷ lệ 50% - 50%, padding >= 6pt mỗi phía, wrap text hoàn toàn tự động
        st_hex = (
            "#10B981"
            if vessel["status_color"] == "GREEN"
            else ("#D97706" if vessel["status_color"] == "ORANGE" else "#DC2626")
        )
        eta_val_txt = f"{meta['eta_disp']} ({tz_str}) · {meta['alarm']}"
        prog_val_txt = f"{vessel['completed_checklist_count']}/{vessel['total_checklist_count']} {tr['items_unit']}"
        status_val_txt = _overall_status_text(vessel["status_color"], tr)
        inspector_txt = f"{current_user['full_name']} ({current_user['username']} · {current_user['role']})"
        export_time_txt = f"{now_str} ({tz_str})"

        meta_data = [
            [
                Paragraph(f"<b>{_pdf_esc(tr['vessel_name'])}</b> <b>{_pdf_esc(vessel['vessel_name'])}</b>", st_meta),
                Paragraph(f"<b>{_pdf_esc(tr['vessel_type'])}</b> {_pdf_esc(meta['vtype'])}", st_meta),
            ],
            [
                Paragraph(f"<b>{_pdf_esc(tr['port_op'])}</b> {_pdf_esc(meta['port_op'])}", st_meta),
                Paragraph(f"<b>{_pdf_esc(tr['port_name'])}</b> {_pdf_esc(meta['port_name'])}", st_meta),
            ],
            [
                Paragraph(f"<b>{_pdf_esc(tr['cargo_info'])}</b> {_pdf_esc(meta['cargo_info'])}", st_meta),
                Paragraph(f"<b>{_pdf_esc(tr['agricultural'])}</b> {_pdf_esc(meta['agri'])}", st_meta),
            ],
            [
                Paragraph(f"<b>{_pdf_esc(tr['sub_agent'])}</b> {_pdf_esc(meta['sub_agent'])}", st_meta),
                Paragraph(f"<b>{_pdf_esc(tr['boarding_agent'])}</b> {_pdf_esc(meta['boarding_agent'])}", st_meta),
            ],
            [
                Paragraph(f"<b>{_pdf_esc(tr['eta'])}</b> {_pdf_esc(eta_val_txt)}", st_meta),
                Paragraph(f"<b>{_pdf_esc(tr['progress'])}</b> {_pdf_esc(prog_val_txt)}", st_meta),
            ],
            [
                Paragraph(
                    f"<b>{_pdf_esc(tr['overall_status'])}</b> <font color='{st_hex}'><b>{_pdf_esc(status_val_txt)}</b></font>",
                    st_meta,
                ),
                Paragraph(f"<b>{_pdf_esc(tr['exported_at'])}</b> {_pdf_esc(export_time_txt)}", st_meta),
            ],
            [
                Paragraph(f"<b>{_pdf_esc(tr['inspector'])}</b> {_pdf_esc(inspector_txt)}", st_meta),
                "",
            ],
        ]
        meta_col_w = usable_w / 2.0
        meta_tbl = Table(meta_data, colWidths=[meta_col_w, meta_col_w])
        meta_tbl.setStyle(
            TableStyle(
                [
                    ("SPAN", (0, 6), (1, 6)),
                    ("BACKGROUND", (0, 0), (-1, -1), rl_colors.HexColor("#F8FAFC")),
                    ("GRID", (0, 0), (-1, -1), 0.5, rl_colors.HexColor("#E2E8F0")),
                    ("BOX", (0, 0), (-1, -1), 0.75, rl_colors.HexColor("#CBD5E1")),
                    ("LEFTPADDING", (0, 0), (-1, -1), 7),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 7),
                    ("TOPPADDING", (0, 0), (-1, -1), 4.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]
            )
        )
        story.append(meta_tbl)
        story.append(Spacer(1, 9))

        # 3. Bảng 4 cột Checklist tự động giãn dòng & lặp tiêu đề khi sang trang mới
        chk_col_widths = [usable_w * 0.20, usable_w * 0.30, usable_w * 0.18, usable_w * 0.32]
        chk_rows: List[List[Any]] = [
            [
                Paragraph(_pdf_esc(tr["col_code"]), st_tbl_hdr),
                Paragraph(_pdf_esc(tr["col_name"]), st_tbl_hdr),
                Paragraph(_pdf_esc(tr["col_match"]), st_tbl_hdr),
                Paragraph(_pdf_esc(f"{tr['col_files']} ({tz_str})"), st_tbl_hdr),
            ]
        ]

        for item in vessel.get("checklist", []):
            row_files = item.get("files", []) + item.get("pending_files", [])
            m_state = item.get("match_state", "RED")
            m_label = _item_match_text_i18n(item, tr)
            c_hex = "#10B981" if m_state == "GREEN" else ("#D97706" if m_state == "ORANGE" else "#DC2626")
            doc_label = (item.get("doc_name_en") if is_en else item.get("doc_name")) or ""

            if not row_files:
                files_para = Paragraph(_pdf_esc(tr["not_submitted"]), st_muted)
            else:
                file_html_lines = []
                for f in row_files:
                    prefix = "⚠ " if f.get("is_wrong_vessel") == 1 else ""
                    file_html_lines.append(_pdf_esc(f"{prefix}{f['stored_filename']}"))
                files_para = Paragraph("<br/>".join(file_html_lines), st_file)

            chk_rows.append(
                [
                    Paragraph(f"<b>{_pdf_esc(item['doc_type'])}</b>", st_cell_bold),
                    Paragraph(_pdf_esc(doc_label), st_cell),
                    Paragraph(f"<font color='{c_hex}'><b>{_pdf_esc(m_label)}</b></font>", st_cell),
                    files_para,
                ]
            )

        # Dòng HỒ SƠ BỔ SUNG (#0284C7)
        supp_files = vessel.get("supplementary_files", [])
        supp_status_txt = ("✓ Supp. Saved" if is_en else tr["supp_saved"]) if supp_files else tr["supp_none"]
        supp_files_para = (
            Paragraph("<br/>".join(_pdf_esc(f["stored_filename"]) for f in supp_files), st_file)
            if supp_files
            else Paragraph("—", st_muted)
        )
        supp_row_idx = len(chk_rows)
        chk_rows.append(
            [
                Paragraph(f"<font color='#0284C7'><b>{_pdf_esc(tr['supp_code'])}</b></font>", st_cell_bold),
                Paragraph(f"<font color='#0284C7'><b>{_pdf_esc(tr['supp_name'])}</b></font>", st_cell),
                Paragraph(f"<font color='#0284C7'><b>{_pdf_esc(supp_status_txt)}</b></font>", st_cell),
                supp_files_para,
            ]
        )

        chk_tbl = Table(chk_rows, colWidths=chk_col_widths, repeatRows=1)
        chk_tbl.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, 0), rl_colors.HexColor("#F1F5F9")),
                    ("BACKGROUND", (0, supp_row_idx), (-1, supp_row_idx), rl_colors.HexColor("#F0F9FF")),
                    ("GRID", (0, 0), (-1, -1), 0.55, rl_colors.HexColor("#CBD5E1")),
                    ("LINEABOVE", (0, supp_row_idx), (-1, supp_row_idx), 1.0, rl_colors.HexColor("#BAE6FD")),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                    ("TOPPADDING", (0, 0), (-1, -1), 4.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4.5),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]
            )
        )
        story.append(chk_tbl)

        unclass_files = vessel.get("unclassified_files", [])
        if unclass_files:
            story.append(Spacer(1, 8))
            story.append(Paragraph(_pdf_esc(tr["warnings_hdr"]), st_warn_hdr))
            for uf in unclass_files:
                story.append(
                    Paragraph(_pdf_esc(f"— {uf['original_filename']}: {uf['error_message']}"), st_warn_item)
                )

        # 4. Bảng Chữ ký 2 cột cân đối
        sig_tbl = Table(
            [[
                Paragraph(
                    f"<b>{_pdf_esc(tr['sig_agent'])}</b><br/>"
                    f"<font color='#64748B' size='7.8'>{_pdf_esc(tr['sig_note'])}</font><br/><br/><br/>",
                    st_sig,
                ),
                Paragraph(
                    f"<b>{_pdf_esc(tr['sig_ops'])}</b><br/>"
                    f"<font color='#64748B' size='7.8'>{_pdf_esc(tr['sig_note'])}</font><br/><br/><br/>"
                    f"<b>{_pdf_esc(current_user['full_name'])}</b>",
                    st_sig,
                ),
            ]],
            colWidths=[meta_col_w, meta_col_w],
        )
        sig_tbl.setStyle(
            TableStyle(
                [
                    ("LEFTPADDING", (0, 0), (-1, -1), 8),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
                    ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ]
            )
        )
        story.append(KeepTogether([Spacer(1, 14), sig_tbl]))

    doc.build(story)
    return buf.getvalue()


@app.get("/api/vessels/{vessel_id}/export/pdf")
def export_vessel_checklist_pdf(
    vessel_id: int,
    lang: str = Query("vi"),
    tz_offset: float = Query(7.0),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """Xuất Phiếu Kiểm Tra Hồ Sơ Tàu Cập Cảng ra PDF (đa ngôn ngữ VI/EN & múi giờ)."""
    vessel = get_vessel_detail(vessel_id)
    if not vessel:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    pdf_bytes = _build_vessels_pdf_bytes([vessel], current_user, lang=lang, tz_offset=tz_offset)

    safe_vname = sanitize_token(vessel["vessel_name"])
    filename = f"Phieu_Kiem_Tra_{safe_vname}.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/api/vessels/{vessel_id}/export/docx")
def export_vessel_checklist_docx(
    vessel_id: int,
    lang: str = Query("vi"),
    tz_offset: float = Query(7.0),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    vessel = get_vessel_detail(vessel_id)
    if not vessel:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    doc = docx.Document()
    _render_vessel_docx_section(doc, vessel, current_user, lang=lang, tz_offset=tz_offset)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)

    safe_vname = sanitize_token(vessel["vessel_name"])
    filename = f"Phieu_Kiem_Tra_{safe_vname}.docx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/api/vessels/{vessel_id}/export/xlsx")
def export_vessel_checklist_xlsx(
    vessel_id: int,
    lang: str = Query("vi"),
    tz_offset: float = Query(7.0),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """Xuất Phiếu Kiểm Tra Hồ Sơ Tàu Cập Cảng ra bảng Excel (.xlsx)."""
    vessel = get_vessel_detail(vessel_id)
    if not vessel:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    is_en = (lang or "vi").lower() == "en"
    wb = Workbook()
    ws = wb.active
    ws.title = "Checklist" if is_en else "Phieu_Kiem_Tra"
    _populate_excel_vessel_sheet(ws, vessel, current_user, lang=lang, tz_offset=tz_offset)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    safe_vname = sanitize_token(vessel["vessel_name"])
    filename = f"Phieu_Kiem_Tra_{safe_vname}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# ==================== SINGLE VESSEL MUTATION ENDPOINTS ====================

@app.delete("/api/vessels/{vessel_id}")
def delete_vessel(
    vessel_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    res = soft_delete_vessel(vessel_id, deleted_by=current_user["username"])
    if not res:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="SOFT_DELETE",
        details=f"Chuyển tàu {res['vessel_name']} ({res['file_count']} chứng từ) vào Thùng rác",
    )
    background_tasks.add_task(
        bg_delete_vessel_folder_and_sync,
        res["gdrive_folder_id"],
        res["folder_name"],
    )

    return {
        "message": f"Đã chuyển tàu {res['vessel_name']} vào Thùng rác (lưu giữ 30 ngày).",
        "trash_count": get_trash_contents()["total_count"],
    }


@app.delete("/api/vessels/{vessel_id}/clear-files")
def clear_vessel_files(
    vessel_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    folder_meta = get_vessel_folder_meta_internal(vessel_id)
    res = soft_clear_vessel_files(vessel_id, deleted_by=current_user["username"])
    if not res:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="SOFT_DELETE",
        details=f"Chuyển toàn bộ {res['trashed_count']} hồ sơ của tàu {res['vessel_name']} vào Thùng rác",
    )

    updated_vessel = recalculate_vessel_status(vessel_id)
    background_tasks.add_task(
        bg_clear_vessel_folder_and_sync,
        folder_meta["gdrive_folder_id"],
        folder_meta["folder_name"],
    )

    return {
        "message": f"Đã chuyển {res['trashed_count']} hồ sơ của tàu {res['vessel_name']} vào Thùng rác.",
        "vessel": updated_vessel,
        "trash_count": get_trash_contents()["total_count"],
    }


@app.post("/api/vessels/{vessel_id}/checklist/{doc_type}/verify")
def verify_checklist_item_manual(
    vessel_id: int,
    doc_type: str,
    payload: ChecklistVerifyRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """
    Xác nhận Đạt cho dòng Checklist khi đang có file chờ xác nhận (sai/thiếu tên tàu).
    Không cho phép xác nhận Đạt khi dòng chứng từ hoàn toàn chưa có file nào được nộp!
    """
    vessel = get_vessel_detail(vessel_id)
    if not vessel:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    target_type = doc_type.strip().upper()
    active_std_codes = set(get_active_standard_doc_codes())
    if target_type not in active_std_codes:
        raise HTTPException(status_code=400, detail="Mã chứng từ checklist không hợp lệ.")

    folder_meta = get_vessel_folder_meta_internal(vessel_id)
    abs_vessel_folder = get_vessel_storage_abs_path(vessel_id)

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT * FROM uploaded_files WHERE vessel_id = ? AND doc_type = ? AND deleted_at IS NULL ORDER BY id ASC",
        (vessel_id, target_type),
    )
    row_files = [dict(r) for r in cursor.fetchall()]

    if not row_files:
        conn.close()
        raise HTTPException(status_code=400, detail="Chưa có chứng từ nào được nộp cho hạng mục này.")

    pending_files = [rf for rf in row_files if rf["is_wrong_vessel"] == 1]

    for pf in pending_files:
        old_abs = os.path.join(abs_vessel_folder, os.path.basename(pf["stored_filename"]))
        ext = (pf["file_ext"] or ".pdf").lower()
        cursor.execute(
            """
            SELECT COUNT(*) AS cnt FROM uploaded_files
            WHERE vessel_id = ? AND doc_type = ? AND LOWER(file_ext) = ? AND is_wrong_vessel = 0 AND deleted_at IS NULL AND id != ?
            """,
            (vessel_id, target_type, ext, pf["id"]),
        )
        seq_num = (cursor.fetchone()["cnt"] or 0) + 1
        new_stored = build_standardized_filename(target_type, vessel["vessel_name"], seq_num, ext)
        new_abs = os.path.join(abs_vessel_folder, new_stored)
        while os.path.exists(new_abs) and os.path.abspath(new_abs) != os.path.abspath(old_abs):
            seq_num += 1
            new_stored = build_standardized_filename(target_type, vessel["vessel_name"], seq_num, ext)
            new_abs = os.path.join(abs_vessel_folder, new_stored)

        if os.path.exists(old_abs) and os.path.abspath(old_abs) != os.path.abspath(new_abs):
            shutil.move(old_abs, new_abs)

        cursor.execute(
            """
            UPDATE uploaded_files
            SET stored_filename = ?, file_path = ?, is_wrong_vessel = 0,
                error_code = '', error_message = '', detected_method = 'MANUAL_CONFIRMED',
                sync_status = ?
            WHERE id = ?
            """,
            (
                new_stored,
                new_stored,
                "PENDING_SYNC" if (not pf.get("gdrive_file_id") and is_bridge_enabled()) else pf.get("sync_status", "LOCAL"),
                pf["id"],
            ),
        )
        background_tasks.add_task(
            bg_rename_doc_and_sync,
            pf["id"],
            vessel_id,
            pf.get("gdrive_file_id", ""),
            new_stored,
            folder_meta["folder_name"],
            new_abs,
            _mime_for_ext(ext),
            False,
            "",
        )

    cursor.execute(
        "UPDATE checklist_items SET is_manual_verified = ? WHERE vessel_id = ? AND doc_type = ?",
        (1 if payload.verified else 0, vessel_id, target_type),
    )
    conn.commit()
    conn.close()

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="UPLOAD_FILE",
        details=f"Tàu {vessel['vessel_name']}: Xác nhận Đạt (✓) hạng mục {target_type} ({len(pending_files)} file chờ duyệt)",
    )

    updated_vessel = recalculate_vessel_status(vessel_id)
    background_tasks.add_task(schedule_debounced_db_sync)

    return {
        "message": f"Đã xác nhận ✓ Đạt cho hạng mục {target_type}.",
        "vessel": updated_vessel,
    }


@app.post("/api/vessels/{vessel_id}/upload")
async def upload_files_to_vessel(
    vessel_id: int,
    background_tasks: BackgroundTasks,
    files: List[UploadFile] = File(...),
    replace_existing: bool = Form(False),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    vessel = get_vessel_detail(vessel_id)
    if not vessel:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    abs_vessel_folder = get_vessel_storage_abs_path(vessel_id)
    if not abs_vessel_folder:
        raise HTTPException(status_code=500, detail="Không thể truy cập vùng lưu trữ của tàu.")

    folder_meta = get_vessel_folder_meta_internal(vessel_id)
    processed_results = []
    conflicts = []

    for upload_file in files:
        content = await upload_file.read()
        clean_orig_name = validate_file_security(upload_file.filename or "document.pdf", content)

        temp_name = f"__tmp_{datetime.now(timezone.utc).strftime('%H%M%S%f')}_{clean_orig_name}"
        temp_path = os.path.join(abs_vessel_folder, temp_name)

        with open(temp_path, "wb") as f_out:
            f_out.write(content)

        res = await asyncio.to_thread(
            _process_and_store_single_file,
            vessel=vessel,
            temp_file_path=temp_path,
            original_filename=clean_orig_name,
            uploaded_by=current_user["username"],
            replace_existing=replace_existing,
        )
        processed_results.append(res)

        if res.get("replaced_gdrive_items"):
            background_tasks.add_task(bg_batch_delete_docs_and_sync, res["replaced_gdrive_items"])

        if res.get("has_same_ext_conflict"):
            conflicts.append(
                {
                    "file_id": res["id"],
                    "stored_filename": res["stored_filename"],
                    "base_standard_filename": res["base_standard_filename"],
                    "doc_type": res["doc_type"],
                    "ext": res["ext"],
                }
            )

        log_audit_event(
            username=current_user["username"],
            role=current_user["role"],
            action="UPLOAD_FILE",
            details=(
                f"Tàu {vessel['vessel_name']}: Tải lên '{clean_orig_name}' -> "
                f"'{res['stored_filename']}' ({res['doc_type']})"
                + (" [TẠM GIỮ CHỜ XÁC NHẬN - KHÔNG LƯU DRIVE]" if res["is_warning"] else "")
            ),
        )

        if not res["is_warning"]:
            background_tasks.add_task(
                bg_upload_doc_and_sync,
                res["id"],
                vessel_id,
                folder_meta["folder_name"],
                res["abs_path"],
                res["stored_filename"],
                _mime_for_ext(res["ext"]),
                res.get("sub_folder", ""),
            )
        else:
            background_tasks.add_task(schedule_debounced_db_sync)

    updated_vessel = recalculate_vessel_status(vessel_id)
    return {
        "message": f"Đã xử lý {len(processed_results)} chứng từ.",
        "processed_files": processed_results,
        "conflicts": conflicts,
        "vessel": updated_vessel,
    }


@app.post("/api/vessels/{vessel_id}/simulate-sample")
def simulate_sample_upload(
    vessel_id: int,
    payload: SimulateSampleRequest,
    background_tasks: BackgroundTasks = BackgroundTasks(),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    vessel = get_vessel_detail(vessel_id)
    if not vessel:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    abs_vessel_folder = get_vessel_storage_abs_path(vessel_id)
    if not abs_vessel_folder:
        raise HTTPException(status_code=500, detail="Không thể truy cập vùng lưu trữ của tàu.")

    folder_meta = get_vessel_folder_meta_internal(vessel_id)
    processed_results = []
    conflicts = []

    for fname in payload.filenames:
        if fname == "__UNCLASSIFIED_DEMO__":
            orig_name = "phu_luc_hop_dong_bo_sung.pdf"
            temp_path = os.path.join(abs_vessel_folder, f"__tmp_{datetime.now(timezone.utc).strftime('%H%M%S%f')}_{orig_name}")
            generate_sample_file_for_vessel(orig_name, temp_path, vessel_name=vessel["vessel_name"])
            res = _process_and_store_single_file(
                vessel=vessel,
                temp_file_path=temp_path,
                original_filename=orig_name,
                uploaded_by=current_user["username"],
                replace_existing=bool(payload.replace_existing),
            )
            processed_results.append(res)
            log_audit_event(
                username=current_user["username"],
                role=current_user["role"],
                action="UPLOAD_FILE",
                details=f"Tàu {vessel['vessel_name']}: Nạp file mẫu ngoài checklist '{orig_name}'",
            )
            background_tasks.add_task(schedule_debounced_db_sync)
            continue

        clean_fname = sanitize_filename(fname)
        temp_path = os.path.join(abs_vessel_folder, f"__tmp_{datetime.now(timezone.utc).strftime('%H%M%S%f')}_{clean_fname}")

        if clean_fname in WRONG_VESSEL_TEST_FILES:
            sample_src = os.path.join(SAMPLE_DIR, clean_fname)
            if not os.path.exists(sample_src):
                raise HTTPException(status_code=404, detail=f"Không tìm thấy chứng từ mẫu '{clean_fname}'.")
            with open(sample_src, "rb") as f_in:
                content = f_in.read()
            validate_file_security(clean_fname, content)
            with open(temp_path, "wb") as f_out:
                f_out.write(content)
        elif clean_fname in SAMPLE_DESCRIPTIONS:
            generate_sample_file_for_vessel(clean_fname, temp_path, vessel_name=vessel["vessel_name"])
        else:
            sample_src = os.path.join(SAMPLE_DIR, clean_fname)
            if not os.path.exists(sample_src):
                raise HTTPException(status_code=404, detail=f"Không tìm thấy chứng từ mẫu '{clean_fname}'.")
            with open(sample_src, "rb") as f_in:
                content = f_in.read()
            validate_file_security(clean_fname, content)
            with open(temp_path, "wb") as f_out:
                f_out.write(content)

        res = _process_and_store_single_file(
            vessel=vessel,
            temp_file_path=temp_path,
            original_filename=clean_fname,
            uploaded_by=current_user["username"],
            replace_existing=bool(payload.replace_existing),
        )
        processed_results.append(res)

        if res.get("has_same_ext_conflict"):
            conflicts.append(
                {
                    "file_id": res["id"],
                    "stored_filename": res["stored_filename"],
                    "base_standard_filename": res["base_standard_filename"],
                    "doc_type": res["doc_type"],
                    "ext": res["ext"],
                }
            )

        log_audit_event(
            username=current_user["username"],
            role=current_user["role"],
            action="UPLOAD_FILE",
            details=(
                f"Tàu {vessel['vessel_name']}: Nạp chứng từ '{clean_fname}' -> "
                f"'{res['stored_filename']}' ({res['doc_type']})"
                + (" [TẠM GIỮ CHỜ XÁC NHẬN - KHÔNG LƯU DRIVE]" if res["is_warning"] else "")
            ),
        )
        if not res["is_warning"]:
            background_tasks.add_task(
                bg_upload_doc_and_sync,
                res["id"],
                vessel_id,
                folder_meta["folder_name"],
                res["abs_path"],
                res["stored_filename"],
                _mime_for_ext(res["ext"]),
                res.get("sub_folder", ""),
            )
        else:
            background_tasks.add_task(schedule_debounced_db_sync)

    updated_vessel = recalculate_vessel_status(vessel_id)
    return {
        "message": f"Đã nạp {len(processed_results)} chứng từ mẫu.",
        "processed_files": processed_results,
        "conflicts": conflicts,
        "vessel": updated_vessel,
    }


@app.put("/api/files/{file_id}/classify")
def manual_classify_and_confirm_file(
    file_id: int,
    payload: ClassifyFileRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """
    Xác nhận chứng từ:
    - Nếu chọn 1 trong 10 chứng từ Pre-Arrival chuẩn: đổi tên [{MA_CHUAN}]_{Ten_Tau}.{ext} và đẩy lên thư mục tàu trên Drive.
    - Nếu chọn SUPPLEMENTARY ('Hồ sơ bổ sung'):
      * Tạo thư mục con 'Hồ sơ bổ sung' bên trong thư mục tàu (local & Google Drive).
      * GIỮ NGUYÊN TÊN FILE GỐC (không đổi tên file) và đẩy lên Google Drive!
    """
    new_doc_type = payload.doc_type.strip().upper()
    dynamic_dt_map = get_document_type_map(include_special=True)
    active_std_codes = set(get_active_standard_doc_codes())
    if new_doc_type not in dynamic_dt_map or new_doc_type == "UNCLASSIFIED":
        raise HTTPException(status_code=400, detail="Loại chứng từ chọn không hợp lệ.")

    rec = get_file_record_internal(file_id)
    if not rec:
        raise HTTPException(status_code=404, detail="Không tìm thấy chứng từ.")

    vessel_id = rec["vessel_id"]
    abs_vessel_folder = rec["abs_vessel_folder"]
    old_abs_path = rec["abs_file_path"]
    ext = (rec["file_ext"] or os.path.splitext(rec["original_filename"])[1] or ".pdf").lower()
    folder_meta = get_vessel_folder_meta_internal(vessel_id)

    conn = get_connection()
    cursor = conn.cursor()
    deleted_drive_items: List[Dict[str, str]] = []

    if new_doc_type == "SUPPLEMENTARY":
        target_sub_folder = SUPPLEMENTARY_SUBFOLDER
        sub_dir = os.path.join(abs_vessel_folder, SUPPLEMENTARY_SUBFOLDER)
        os.makedirs(sub_dir, exist_ok=True)
        exact_orig_name = sanitize_filename(rec["original_filename"])

        cursor.execute(
            """
            SELECT id, stored_filename, gdrive_file_id, sub_folder
            FROM uploaded_files
            WHERE vessel_id = ? AND doc_type = 'SUPPLEMENTARY' AND LOWER(stored_filename) = LOWER(?) AND deleted_at IS NULL AND id != ?
            """,
            (vessel_id, exact_orig_name, file_id),
        )
        dup_supp = [dict(r) for r in cursor.fetchall()]

        if dup_supp and payload.replace_existing:
            for old_f in dup_supp:
                old_p = os.path.join(sub_dir, os.path.basename(old_f["stored_filename"]))
                if os.path.exists(old_p) and os.path.abspath(old_p) != os.path.abspath(old_abs_path):
                    try:
                        os.remove(old_p)
                    except Exception:
                        pass
                cursor.execute("DELETE FROM uploaded_files WHERE id = ?", (old_f["id"],))
                deleted_drive_items.append(
                    {
                        "gdrive_file_id": old_f.get("gdrive_file_id") or "",
                        "vessel_folder_name": folder_meta["folder_name"],
                        "stored_filename": old_f["stored_filename"],
                        "sub_folder": old_f.get("sub_folder") or SUPPLEMENTARY_SUBFOLDER,
                    }
                )
            new_stored_filename = exact_orig_name
        elif dup_supp:
            new_stored_filename = _preserve_unique_supplementary_filename(sub_dir, exact_orig_name, False)
        else:
            new_stored_filename = exact_orig_name

        new_abs_path = os.path.join(sub_dir, new_stored_filename)
        if os.path.exists(old_abs_path) and os.path.abspath(old_abs_path) != os.path.abspath(new_abs_path):
            shutil.move(old_abs_path, new_abs_path)

        rel_file_path = os.path.join(SUPPLEMENTARY_SUBFOLDER, new_stored_filename)
        detected_method = "MANUAL_SUPPLEMENTARY"
        detected_kw = SUPPLEMENTARY_SUBFOLDER
        final_is_wrong = 0
        final_err_code = ""
        final_err_msg = ""
        det_vessel = rec.get("detected_vessel_name") or ""
    else:
        target_sub_folder = ""
        cursor.execute(
            """
            SELECT id, stored_filename, gdrive_file_id, sub_folder
            FROM uploaded_files
            WHERE vessel_id = ? AND doc_type = ? AND LOWER(file_ext) = ? AND is_wrong_vessel = 0 AND deleted_at IS NULL AND id != ?
            ORDER BY id ASC
            """,
            (vessel_id, new_doc_type, ext, file_id),
        )
        existing_same_ext = [dict(r) for r in cursor.fetchall()]

        if existing_same_ext and payload.replace_existing:
            for old_f in existing_same_ext:
                old_p = os.path.join(abs_vessel_folder, os.path.basename(old_f["stored_filename"]))
                if os.path.exists(old_p) and os.path.abspath(old_p) != os.path.abspath(old_abs_path):
                    try:
                        os.remove(old_p)
                    except Exception:
                        pass
                cursor.execute("DELETE FROM uploaded_files WHERE id = ?", (old_f["id"],))
                deleted_drive_items.append(
                    {
                        "gdrive_file_id": old_f.get("gdrive_file_id") or "",
                        "vessel_folder_name": folder_meta["folder_name"],
                        "stored_filename": old_f["stored_filename"],
                        "sub_folder": old_f.get("sub_folder") or "",
                    }
                )
            seq_num = 1
        else:
            seq_num = len(existing_same_ext) + 1

        new_stored_filename = build_standardized_filename(new_doc_type, rec["vessel_name"], seq_num, ext)
        new_abs_path = os.path.join(abs_vessel_folder, new_stored_filename)
        while os.path.exists(new_abs_path) and os.path.abspath(new_abs_path) != os.path.abspath(old_abs_path):
            seq_num += 1
            new_stored_filename = build_standardized_filename(new_doc_type, rec["vessel_name"], seq_num, ext)
            new_abs_path = os.path.join(abs_vessel_folder, new_stored_filename)

        if os.path.exists(old_abs_path) and os.path.abspath(old_abs_path) != os.path.abspath(new_abs_path):
            shutil.move(old_abs_path, new_abs_path)

        target_parse_path = new_abs_path if os.path.exists(new_abs_path) else old_abs_path
        parsed = parse_and_validate_file(
            file_path=target_parse_path,
            original_filename=rec["original_filename"],
            current_vessel_name=rec["vessel_name"],
            forced_doc_type=new_doc_type,
        )
        rel_file_path = new_stored_filename
        detected_method = "MANUAL_CONFIRMED"
        detected_kw = f"User Confirmed: {new_doc_type}"
        det_vessel = parsed["detected_vessel_name"]
        final_is_wrong = 0 if payload.confirm_override else parsed["is_wrong_vessel"]
        final_err_code = "" if payload.confirm_override else parsed["error_code"]
        final_err_msg = "" if payload.confirm_override else parsed["error_message"]

    cursor.execute(
        """
        UPDATE uploaded_files
        SET stored_filename = ?,
            file_path = ?,
            doc_type = ?,
            sub_folder = ?,
            detected_method = ?,
            detected_keyword = ?,
            detected_vessel_name = ?,
            is_wrong_vessel = ?,
            error_code = ?,
            error_message = ?,
            sync_status = ?
        WHERE id = ?
        """,
        (
            new_stored_filename,
            rel_file_path,
            new_doc_type,
            target_sub_folder,
            detected_method,
            detected_kw,
            det_vessel,
            final_is_wrong,
            final_err_code,
            final_err_msg,
            "PENDING_SYNC" if is_bridge_enabled() else "LOCAL",
            file_id,
        ),
    )

    if payload.mark_checklist_completed and new_doc_type in active_std_codes:
        cursor.execute(
            "UPDATE checklist_items SET is_manual_verified = 1 WHERE vessel_id = ? AND doc_type = ?",
            (vessel_id, new_doc_type),
        )

    conn.commit()
    conn.close()

    if deleted_drive_items:
        background_tasks.add_task(bg_batch_delete_docs_and_sync, deleted_drive_items)

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="UPLOAD_FILE",
        details=(
            f"Xác nhận '{rec['original_filename']}' -> "
            + (f"Hồ sơ bổ sung/{new_stored_filename}" if target_sub_folder else f"'{new_stored_filename}' ({new_doc_type})")
        ),
    )

    updated_vessel = recalculate_vessel_status(vessel_id)
    background_tasks.add_task(
        bg_rename_doc_and_sync,
        file_id,
        vessel_id,
        rec.get("gdrive_file_id", ""),
        new_stored_filename,
        folder_meta["folder_name"],
        new_abs_path,
        _mime_for_ext(ext),
        bool(payload.replace_existing),
        target_sub_folder,
    )

    return {
        "message": (
            f"Đã lưu '{new_stored_filename}' vào Hồ sơ bổ sung & đồng bộ Drive."
            if new_doc_type == "SUPPLEMENTARY"
            else f"Đã xác nhận '{new_stored_filename}' và đồng bộ lên Google Drive."
        ),
        "vessel": updated_vessel,
    }


@app.post("/api/files/{file_id}/replace-existing")
def replace_existing_same_ext_file(
    file_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    rec = get_file_record_internal(file_id)
    if not rec:
        raise HTTPException(status_code=404, detail="Không tìm thấy chứng từ.")

    vessel_id = rec["vessel_id"]
    doc_type = rec["doc_type"]
    ext = (rec["file_ext"] or ".pdf").lower()
    abs_vessel_folder = rec["abs_vessel_folder"]
    current_abs_path = rec["abs_file_path"]
    folder_meta = get_vessel_folder_meta_internal(vessel_id)

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        """
        SELECT id, stored_filename, gdrive_file_id, sub_folder
        FROM uploaded_files
        WHERE vessel_id = ? AND doc_type = ? AND LOWER(file_ext) = ? AND deleted_at IS NULL AND id != ?
        """,
        (vessel_id, doc_type, ext, file_id),
    )
    older_files = [dict(r) for r in cursor.fetchall()]

    deleted_drive_items: List[Dict[str, str]] = []
    for old_f in older_files:
        sub_dir_part = sanitize_sub_folder(old_f.get("sub_folder") or "")
        old_base_dir = os.path.join(abs_vessel_folder, sub_dir_part) if sub_dir_part else abs_vessel_folder
        old_p = os.path.join(old_base_dir, os.path.basename(old_f["stored_filename"]))
        if os.path.exists(old_p) and os.path.abspath(old_p) != os.path.abspath(current_abs_path):
            try:
                os.remove(old_p)
            except Exception:
                pass
        cursor.execute("DELETE FROM uploaded_files WHERE id = ?", (old_f["id"],))
        deleted_drive_items.append(
            {
                "gdrive_file_id": old_f.get("gdrive_file_id") or "",
                "vessel_folder_name": folder_meta["folder_name"],
                "stored_filename": old_f["stored_filename"],
                "sub_folder": sub_dir_part,
            }
        )

    sub_cur = sanitize_sub_folder(rec.get("sub_folder") or "")
    target_dir = os.path.join(abs_vessel_folder, sub_cur) if sub_cur else abs_vessel_folder
    if doc_type == "SUPPLEMENTARY":
        base_filename = sanitize_filename(rec["original_filename"])
    else:
        base_filename = build_standardized_filename(doc_type, rec["vessel_name"], 1, ext)
    new_abs_path = os.path.join(target_dir, base_filename)
    if os.path.exists(current_abs_path) and os.path.abspath(current_abs_path) != os.path.abspath(new_abs_path):
        shutil.move(current_abs_path, new_abs_path)

    rel_new_path = os.path.join(sub_cur, base_filename) if sub_cur else base_filename
    cursor.execute(
        "UPDATE uploaded_files SET stored_filename = ?, file_path = ? WHERE id = ?",
        (base_filename, rel_new_path, file_id),
    )
    conn.commit()
    conn.close()

    if deleted_drive_items:
        background_tasks.add_task(bg_batch_delete_docs_and_sync, deleted_drive_items)

    background_tasks.add_task(
        bg_rename_doc_and_sync,
        file_id,
        vessel_id,
        rec.get("gdrive_file_id", ""),
        base_filename,
        folder_meta["folder_name"],
        new_abs_path,
        _mime_for_ext(ext),
        True,
        rec.get("sub_folder") or "",
    )

    updated_vessel = recalculate_vessel_status(vessel_id)
    return {
        "message": f"Đã ghi đè thành công bằng '{base_filename}' trên Web và Google Drive.",
        "vessel": updated_vessel,
    }


@app.delete("/api/files/{file_id}")
def delete_uploaded_file(
    file_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    rec = soft_delete_file(file_id, deleted_by=current_user["username"])
    if not rec:
        raise HTTPException(status_code=404, detail="Không tìm thấy chứng từ cần xóa.")

    vessel_id = rec["vessel_id"]
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="SOFT_DELETE",
        details=f"Chuyển chứng từ '{rec['stored_filename']}' (gốc: '{rec['original_filename']}') của tàu {rec.get('vessel_name', '')} vào Thùng rác",
    )

    updated_vessel = recalculate_vessel_status(vessel_id)
    background_tasks.add_task(
        bg_delete_doc_and_sync,
        rec.get("gdrive_file_id", ""),
        rec.get("vessel_folder_name", ""),
        rec["stored_filename"],
        rec.get("sub_folder", ""),
    )

    return {
        "message": f"Đã chuyển chứng từ '{rec['stored_filename']}' vào Thùng rác (có thể khôi phục trong 30 ngày).",
        "vessel": updated_vessel,
        "trash_count": get_trash_contents()["total_count"],
    }


# ==================== BATCH FILE ACTIONS (SELECT ALL / MULTI-SELECT) ====================

@app.post("/api/files/batch-delete")
def batch_delete_files(
    payload: BatchDeleteFilesRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    if not payload.file_ids:
        raise HTTPException(status_code=400, detail="Chưa chọn file nào để gỡ.")

    affected_vessel_ids = set()
    drive_delete_list: List[Dict[str, str]] = []
    deleted_names = []

    for fid in payload.file_ids:
        rec = soft_delete_file(fid, deleted_by=current_user["username"])
        if not rec:
            continue
        affected_vessel_ids.add(rec["vessel_id"])
        deleted_names.append(rec["stored_filename"])
        drive_delete_list.append(
            {
                "gdrive_file_id": rec.get("gdrive_file_id") or "",
                "vessel_folder_name": rec.get("vessel_folder_name") or "",
                "stored_filename": rec["stored_filename"],
                "sub_folder": rec.get("sub_folder") or "",
            }
        )

    updated_vessel = None
    for vid in affected_vessel_ids:
        updated_vessel = recalculate_vessel_status(vid)

    if deleted_names:
        log_audit_event(
            username=current_user["username"],
            role=current_user["role"],
            action="SOFT_DELETE",
            details=f"Chuyển hàng loạt {len(deleted_names)} chứng từ vào Thùng rác: {', '.join(deleted_names[:5])}",
        )
        background_tasks.add_task(bg_batch_delete_docs_and_sync, drive_delete_list)

    return {
        "message": f"Đã chuyển {len(deleted_names)} chứng từ vào Thùng rác (có thể khôi phục trong 30 ngày).",
        "vessel": updated_vessel,
        "trash_count": get_trash_contents()["total_count"],
    }


@app.post("/api/files/batch-confirm")
def batch_confirm_files(
    payload: BatchConfirmFilesRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    if not payload.file_ids:
        raise HTTPException(status_code=400, detail="Chưa chọn file nào để xác nhận.")

    affected_vessel_ids = set()
    confirmed_count = 0
    explicit_type = (payload.doc_type or "").strip().upper()
    doc_types_map = payload.doc_types_map or {}
    active_std_codes = set(get_active_standard_doc_codes())

    for fid in payload.file_ids:
        rec = get_file_record_internal(fid)
        if not rec:
            continue
        vid = rec["vessel_id"]
        affected_vessel_ids.add(vid)
        old_doc_type = rec.get("doc_type") or ""

        if explicit_type == "SUPPLEMENTARY":
            target_doc_type = "SUPPLEMENTARY"
        elif explicit_type in active_std_codes:
            target_doc_type = explicit_type
        else:
            mapped_type = (doc_types_map.get(str(fid)) or doc_types_map.get(fid) or "").strip().upper()
            if old_doc_type == "UNCLASSIFIED":
                if mapped_type in active_std_codes:
                    target_doc_type = mapped_type
                else:
                    target_doc_type = "SUPPLEMENTARY"
            elif old_doc_type in active_std_codes:
                target_doc_type = old_doc_type
            else:
                target_doc_type = "SUPPLEMENTARY"

        abs_vessel_folder = rec["abs_vessel_folder"]
        old_abs_path = rec["abs_file_path"]
        ext = (rec["file_ext"] or ".pdf").lower()
        folder_meta = get_vessel_folder_meta_internal(vid)

        conn = get_connection()
        cursor = conn.cursor()

        if target_doc_type == "SUPPLEMENTARY":
            target_sub = SUPPLEMENTARY_SUBFOLDER
            sub_dir = os.path.join(abs_vessel_folder, SUPPLEMENTARY_SUBFOLDER)
            os.makedirs(sub_dir, exist_ok=True)
            if old_doc_type == "SUPPLEMENTARY":
                new_stored_name = rec["stored_filename"]
            else:
                base_clean = sanitize_filename(rec["original_filename"])
                new_stored_name = _preserve_unique_supplementary_filename(sub_dir, base_clean, False)
            new_abs_path = os.path.join(sub_dir, new_stored_name)
            if os.path.exists(old_abs_path) and os.path.abspath(old_abs_path) != os.path.abspath(new_abs_path):
                shutil.move(old_abs_path, new_abs_path)
            rel_file_path = os.path.join(SUPPLEMENTARY_SUBFOLDER, new_stored_name)
            detected_method = "MANUAL_SUPPLEMENTARY"
            detected_kw = SUPPLEMENTARY_SUBFOLDER
        else:
            target_sub = ""
            if rec["is_wrong_vessel"] == 1 or old_doc_type in ("UNCLASSIFIED", "SUPPLEMENTARY") or target_doc_type != old_doc_type:
                cursor.execute(
                    """
                    SELECT COUNT(*) AS cnt FROM uploaded_files
                    WHERE vessel_id = ? AND doc_type = ? AND LOWER(file_ext) = ? AND is_wrong_vessel = 0 AND deleted_at IS NULL AND id != ?
                    """,
                    (vid, target_doc_type, ext, fid),
                )
                seq_num = (cursor.fetchone()["cnt"] or 0) + 1
                new_stored_name = build_standardized_filename(target_doc_type, rec["vessel_name"], seq_num, ext)
                new_abs_path = os.path.join(abs_vessel_folder, new_stored_name)
                while os.path.exists(new_abs_path) and os.path.abspath(new_abs_path) != os.path.abspath(old_abs_path):
                    seq_num += 1
                    new_stored_name = build_standardized_filename(target_doc_type, rec["vessel_name"], seq_num, ext)
                    new_abs_path = os.path.join(abs_vessel_folder, new_stored_name)

                if os.path.exists(old_abs_path) and os.path.abspath(old_abs_path) != os.path.abspath(new_abs_path):
                    shutil.move(old_abs_path, new_abs_path)
            else:
                new_stored_name = rec["stored_filename"]
                new_abs_path = old_abs_path
            rel_file_path = new_stored_name
            detected_method = "MANUAL_CONFIRMED"
            detected_kw = rec.get("detected_keyword") or f"User Confirmed: {target_doc_type}"

        cursor.execute(
            """
            UPDATE uploaded_files
            SET stored_filename = ?,
                file_path = ?,
                doc_type = ?,
                sub_folder = ?,
                detected_method = ?,
                detected_keyword = ?,
                is_wrong_vessel = 0,
                error_code = '',
                error_message = '',
                sync_status = ?
            WHERE id = ?
            """,
            (
                new_stored_name,
                rel_file_path,
                target_doc_type,
                target_sub,
                detected_method,
                detected_kw,
                "PENDING_SYNC" if not rec.get("gdrive_file_id") and is_bridge_enabled() else rec.get("sync_status", "LOCAL"),
                fid,
            ),
        )
        if target_doc_type in active_std_codes:
            cursor.execute(
                "UPDATE checklist_items SET is_manual_verified = 1 WHERE vessel_id = ? AND doc_type = ?",
                (vid, target_doc_type),
            )
        if old_doc_type in active_std_codes and old_doc_type != target_doc_type:
            cursor.execute(
                "SELECT COUNT(*) AS cnt FROM uploaded_files WHERE vessel_id = ? AND doc_type = ? AND is_wrong_vessel = 0 AND deleted_at IS NULL",
                (vid, old_doc_type),
            )
            if (cursor.fetchone()["cnt"] or 0) == 0:
                cursor.execute(
                    "UPDATE checklist_items SET is_manual_verified = 0 WHERE vessel_id = ? AND doc_type = ?",
                    (vid, old_doc_type),
                )
        conn.commit()
        conn.close()

        confirmed_count += 1
        background_tasks.add_task(
            bg_rename_doc_and_sync,
            fid,
            vid,
            rec.get("gdrive_file_id", ""),
            new_stored_name,
            folder_meta["folder_name"],
            new_abs_path,
            _mime_for_ext(ext),
            False,
            target_sub,
        )

    updated_vessel = None
    for vid in affected_vessel_ids:
        updated_vessel = recalculate_vessel_status(vid)

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="UPLOAD_FILE",
        details=(
            f"Lưu hàng loạt {confirmed_count} chứng từ vào Hồ sơ bổ sung"
            if explicit_type == "SUPPLEMENTARY"
            else f"Xác nhận Đạt hàng loạt {confirmed_count} chứng từ"
        ),
    )

    msg = (
        f"Đã lưu {confirmed_count} chứng từ vào Hồ sơ bổ sung (Màu xanh) & đồng bộ Drive."
        if explicit_type == "SUPPLEMENTARY"
        else f"Đã xác nhận ✓ Đạt cho {confirmed_count} chứng từ đã chọn."
    )
    return {
        "message": msg,
        "vessel": updated_vessel,
    }


# ==================== 2-WAY GOOGLE DRIVE FOLDER SYNC ENDPOINT ====================

@app.post("/api/vessels/{vessel_id}/sync-drive")
def sync_vessel_with_gdrive_two_way(
    vessel_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    """
    Đồng bộ 2 chiều thư mục tàu trên Google Drive (bao gồm Thêm mới, Sửa/Đổi tên/Di chuyển và Xóa trực tiếp trên Drive).
    """
    vessel = get_vessel_detail(vessel_id)
    if not vessel:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu.")

    if not is_bridge_enabled():
        return {
            "message": "Hệ thống đang chạy ở chế độ Local Storage (chưa cấu hình Google Drive Cloud).",
            "vessel": vessel,
            "has_changes": False,
            "new_from_drive": 0,
            "updated_from_drive": 0,
            "deleted_from_drive": 0,
        }

    folder_meta = get_vessel_folder_meta_internal(vessel_id)
    abs_vessel_folder = get_vessel_storage_abs_path(vessel_id)

    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM uploaded_files WHERE vessel_id = ? AND deleted_at IS NULL", (vessel_id,))
    local_rows = [dict(r) for r in cursor.fetchall()]
    conn.close()

    known_drive_ids = [r["gdrive_file_id"] for r in local_rows if r.get("gdrive_file_id")]
    known_stored_names = {(sanitize_sub_folder(r.get("sub_folder") or ""), r["stored_filename"]): r for r in local_rows}

    drive_res = fetch_vessel_folder_from_gdrive(
        gdrive_folder_id=folder_meta["gdrive_folder_id"],
        vessel_folder_name=folder_meta["folder_name"],
        known_file_ids=known_drive_ids,
    )
    if not drive_res.get("ok"):
        raise HTTPException(
            status_code=400,
            detail=f"Không thể quét thư mục Google Drive: {drive_res.get('error')}",
        )

    if drive_res.get("folderId"):
        conn = get_connection()
        conn.execute(
            "UPDATE vessels SET gdrive_folder_id = ?, gdrive_folder_url = ? WHERE id = ?",
            (drive_res.get("folderId", ""), drive_res.get("folderUrl", ""), vessel_id),
        )
        conn.commit()
        conn.close()

    drive_files = drive_res.get("files") or []
    drive_file_map: Dict[str, Dict[str, Any]] = {}
    for df in drive_files:
        df_id = df.get("fileId") or ""
        ext_df = os.path.splitext(df.get("fileName") or "")[1].lower()
        if df_id and ext_df in ALLOWED_UPLOAD_EXTS:
            drive_file_map[df_id] = df

    imported_count = 0
    updated_from_drive = 0
    deleted_from_drive = 0
    renamed_on_drive_count = 0

    # 1. Phát hiện file đã từng đồng bộ Drive nhưng bị XÓA / ĐƯA VÀO THÙNG RÁC trực tiếp trên Google Drive -> Soft Delete đồng bộ Thùng rác
    remaining_local_rows = []
    for lr in local_rows:
        gid = lr.get("gdrive_file_id") or ""
        if gid and gid not in drive_file_map:
            soft_delete_file(lr["id"], deleted_by="gdrive_sync")
            deleted_from_drive += 1
        else:
            remaining_local_rows.append(lr)

    # 2. Phát hiện file hiện có trên Drive bị ĐỔI TÊN / DI CHUYỂN THƯ MỤC / THAY ĐỔI KÍCH THƯỚC NỘI DUNG
    local_by_gid = {r["gdrive_file_id"]: r for r in remaining_local_rows if r.get("gdrive_file_id")}
    for df_id, df in drive_file_map.items():
        if df_id not in local_by_gid:
            continue
        lr = local_by_gid[df_id]
        df_name = sanitize_filename(df.get("fileName") or lr["stored_filename"])
        df_sub = sanitize_sub_folder(df.get("subFolderName") or "")
        df_view_url = df.get("viewUrl") or lr.get("gdrive_view_url") or ""
        df_size = int(df.get("size") or 0)

        old_sub = sanitize_sub_folder(lr.get("sub_folder") or "")
        name_changed = df_name != lr["stored_filename"]
        sub_changed = df_sub != old_sub
        size_changed = df_size > 0 and int(lr.get("file_size") or 0) > 0 and df_size != int(lr.get("file_size") or 0)

        if name_changed or sub_changed or size_changed:
            old_dir = os.path.join(abs_vessel_folder, old_sub) if old_sub else abs_vessel_folder
            old_abs = os.path.join(old_dir, os.path.basename(lr["stored_filename"]))
            dest_dir = os.path.join(abs_vessel_folder, df_sub) if df_sub else abs_vessel_folder
            os.makedirs(dest_dir, exist_ok=True)
            new_abs = os.path.join(dest_dir, df_name)

            if size_changed or not os.path.exists(old_abs):
                if os.path.exists(old_abs) and os.path.abspath(old_abs) != os.path.abspath(new_abs):
                    try:
                        os.remove(old_abs)
                    except Exception:
                        pass
                download_doc_from_gdrive_if_missing(df_id, new_abs)
            elif os.path.exists(old_abs) and os.path.abspath(old_abs) != os.path.abspath(new_abs):
                shutil.move(old_abs, new_abs)

            new_size = os.path.getsize(new_abs) if os.path.exists(new_abs) else (df_size or lr.get("file_size") or 0)
            rel_p = os.path.join(df_sub, df_name) if df_sub else df_name
            new_dt = "SUPPLEMENTARY" if df_sub == SUPPLEMENTARY_SUBFOLDER else lr["doc_type"]
            if df_sub != SUPPLEMENTARY_SUBFOLDER and os.path.exists(new_abs):
                reparsed = parse_and_validate_file(
                    file_path=new_abs,
                    original_filename=df_name,
                    current_vessel_name=vessel["vessel_name"],
                )
                if reparsed["doc_type"] != "UNCLASSIFIED":
                    new_dt = reparsed["doc_type"]

            conn = get_connection()
            conn.execute(
                """
                UPDATE uploaded_files
                SET stored_filename = ?,
                    file_path = ?,
                    sub_folder = ?,
                    doc_type = ?,
                    file_size = ?,
                    gdrive_view_url = ?,
                    sync_status = 'SYNCED'
                WHERE id = ?
                """,
                (df_name, rel_p, df_sub, new_dt, new_size, df_view_url, lr["id"]),
            )
            conn.commit()
            conn.close()
            updated_from_drive += 1

    # 3. Phát hiện file MỚI được người dùng tải trực tiếp lên Google Drive
    for df in drive_files:
        df_id = df.get("fileId") or ""
        df_name = df.get("fileName") or ""
        df_view_url = df.get("viewUrl") or ""
        df_sub = sanitize_sub_folder(df.get("subFolderName") or "")
        ext = os.path.splitext(df_name)[1].lower()

        if ext not in ALLOWED_UPLOAD_EXTS:
            continue

        if df_id in local_by_gid:
            continue

        match_key = (df_sub, df_name)
        if match_key in known_stored_names and not known_stored_names[match_key].get("gdrive_file_id"):
            conn = get_connection()
            conn.execute(
                "UPDATE uploaded_files SET gdrive_file_id = ?, gdrive_view_url = ?, sync_status = 'SYNCED' WHERE id = ?",
                (df_id, df_view_url, known_stored_names[match_key]["id"]),
            )
            conn.commit()
            conn.close()
            local_by_gid[df_id] = known_stored_names[match_key]
            continue

        raw_b64 = df.get("fileBase64")
        temp_path = os.path.join(abs_vessel_folder, f"__gdrive_{datetime.now(timezone.utc).strftime('%H%M%S%f')}_{sanitize_filename(df_name)}")
        if raw_b64:
            try:
                with open(temp_path, "wb") as f_out:
                    f_out.write(base64.b64decode(raw_b64))
            except Exception:
                continue
        else:
            if not download_doc_from_gdrive_if_missing(df_id, temp_path):
                continue

        res = _process_and_store_single_file(
            vessel=vessel,
            temp_file_path=temp_path,
            original_filename=df_name,
            uploaded_by=current_user["username"],
            replace_existing=False,
            preset_gdrive_file_id=df_id,
            preset_gdrive_view_url=df_view_url,
            preset_sub_folder=df_sub,
        )
        imported_count += 1

        if not res["is_warning"] and not df_sub and df_name != res["stored_filename"]:
            rn = rename_doc_on_gdrive_sync(df_id, res["stored_filename"], replace_existing=False)
            if rn.get("ok") and rn.get("viewUrl"):
                conn = get_connection()
                conn.execute(
                    "UPDATE uploaded_files SET gdrive_view_url = ?, sync_status = 'SYNCED' WHERE id = ?",
                    (rn["viewUrl"], res["id"]),
                )
                conn.commit()
                conn.close()
                renamed_on_drive_count += 1

    # 4. Đẩy các file hợp lệ ở Local lên Drive nếu chưa có gdrive_file_id
    conn = get_connection()
    cursor = conn.cursor()
    cursor.execute(
        "SELECT * FROM uploaded_files WHERE vessel_id = ? AND is_wrong_vessel = 0 AND doc_type != 'UNCLASSIFIED' AND deleted_at IS NULL",
        (vessel_id,),
    )
    valid_local_files = [dict(r) for r in cursor.fetchall()]
    conn.close()

    queued_local_push = 0
    for lf in valid_local_files:
        if not lf.get("gdrive_file_id"):
            sub_f = sanitize_sub_folder(lf.get("sub_folder") or "")
            local_dir = os.path.join(abs_vessel_folder, sub_f) if sub_f else abs_vessel_folder
            local_p = os.path.join(local_dir, os.path.basename(lf["stored_filename"]))
            if os.path.exists(local_p):
                queued_local_push += 1
                background_tasks.add_task(
                    bg_upload_doc_and_sync,
                    lf["id"],
                    vessel_id,
                    folder_meta["folder_name"],
                    local_p,
                    lf["stored_filename"],
                    _mime_for_ext(lf.get("file_ext") or ".pdf"),
                    sub_f,
                )

    has_changes = bool(imported_count > 0 or updated_from_drive > 0 or deleted_from_drive > 0)
    updated_vessel = recalculate_vessel_status(vessel_id)

    if has_changes or queued_local_push > 0:
        if has_changes:
            log_audit_event(
                username=current_user["username"],
                role=current_user["role"],
                action="UPLOAD_FILE",
                details=(
                    f"Đồng bộ 2 chiều Drive tàu {vessel['vessel_name']}: "
                    f"+{imported_count} mới, ~{updated_from_drive} sửa/đổi tên, -{deleted_from_drive} đã xóa trên Drive"
                ),
            )
        background_tasks.add_task(schedule_debounced_db_sync)

    change_parts = []
    if imported_count > 0:
        change_parts.append(f"+{imported_count} file mới")
    if updated_from_drive > 0:
        change_parts.append(f"~{updated_from_drive} file cập nhật")
    if deleted_from_drive > 0:
        change_parts.append(f"-{deleted_from_drive} file đã xóa trên Drive")

    if change_parts:
        msg = "Đồng bộ 2 chiều Google Drive: " + ", ".join(change_parts) + "."
    else:
        msg = "Đã đồng bộ 2 chiều với Google Drive (Hồ sơ đã khớp)."

    return {
        "message": msg,
        "has_changes": has_changes,
        "new_from_drive": imported_count,
        "updated_from_drive": updated_from_drive,
        "deleted_from_drive": deleted_from_drive,
        "renamed_on_drive": renamed_on_drive_count,
        "vessel": updated_vessel,
    }


# ==================== RECYCLE BIN / THÙNG RÁC API (OPTION 2A: SOFT DELETE + DRIVE SYNC) ====================

@app.get("/api/trash")
def api_get_trash(current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL"))):
    return get_trash_contents()


@app.post("/api/trash/vessels/{vessel_id}/restore")
def api_restore_vessel_from_trash(
    vessel_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    res = restore_vessel_from_trash(vessel_id)
    if not res:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu trong Thùng rác.")

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="RESTORE_TRASH",
        details=f"Khôi phục tàu {res['vessel_name']} ({res['restored_file_count']} chứng từ) từ Thùng rác",
    )
    background_tasks.add_task(
        bg_restore_vessel_folder_and_sync,
        res["gdrive_folder_id"],
        res["restored_gdrive_file_ids"],
    )

    return {
        "message": f"Đã khôi phục tàu {res['vessel_name']} và đồng bộ Google Drive.",
        "vessel": res["vessel"],
        "trash": get_trash_contents(),
    }


@app.post("/api/trash/files/{file_id}/restore")
def api_restore_file_from_trash(
    file_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    res = restore_file_from_trash(file_id)
    if not res:
        raise HTTPException(status_code=404, detail="Không tìm thấy chứng từ trong Thùng rác.")

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="RESTORE_TRASH",
        details=f"Khôi phục chứng từ '{res['stored_filename']}' cho tàu {res['vessel_name']} từ Thùng rác",
    )
    background_tasks.add_task(
        bg_restore_doc_and_sync,
        res["gdrive_file_id"],
        res["vessel_gdrive_folder_id"] if res["parent_vessel_restored"] else "",
    )

    return {
        "message": f"Đã khôi phục chứng từ '{res['stored_filename']}' thành công.",
        "vessel": res["vessel"],
        "trash": get_trash_contents(),
    }


@app.delete("/api/trash/vessels/{vessel_id}")
def api_permanently_delete_vessel(
    vessel_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    res = permanently_delete_vessel(vessel_id)
    if not res:
        raise HTTPException(status_code=404, detail="Không tìm thấy tàu trong Thùng rác.")

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="PERMANENT_DELETE",
        details=f"Admin '{current_user['username']}' xóa vĩnh viễn tàu {res['vessel_name']} khỏi Thùng rác",
    )
    background_tasks.add_task(
        bg_permanent_delete_and_sync,
        [res["gdrive_folder_id"]] if res.get("gdrive_folder_id") else [],
        res.get("gdrive_file_ids") or [],
    )

    return {
        "message": f"Đã xóa vĩnh viễn tàu {res['vessel_name']}.",
        "trash": get_trash_contents(),
    }


@app.delete("/api/trash/files/{file_id}")
def api_permanently_delete_file(
    file_id: int,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    res = permanently_delete_file(file_id)
    if not res:
        raise HTTPException(status_code=404, detail="Không tìm thấy chứng từ trong Thùng rác.")

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="PERMANENT_DELETE",
        details=f"Admin '{current_user['username']}' xóa vĩnh viễn chứng từ '{res['stored_filename']}' (tàu {res['vessel_name']})",
    )
    background_tasks.add_task(
        bg_permanent_delete_and_sync,
        [],
        [res["gdrive_file_id"]] if res.get("gdrive_file_id") else [],
    )

    return {
        "message": f"Đã xóa vĩnh viễn chứng từ '{res['stored_filename']}'.",
        "trash": get_trash_contents(),
    }


@app.delete("/api/trash/empty")
def api_empty_trash(
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    res = empty_trash()
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="PERMANENT_DELETE",
        details=(
            f"Admin '{current_user['username']}' dọn sạch Thùng rác "
            f"({res['deleted_vessels']} tàu, {res['deleted_files']} chứng từ)"
        ),
    )
    background_tasks.add_task(
        bg_permanent_delete_and_sync,
        res["gdrive_folder_ids"],
        res["gdrive_file_ids"],
    )
    return {
        "message": f"Đã dọn sạch Thùng rác ({res['deleted_vessels']} tàu, {res['deleted_files']} chứng từ).",
        "trash": get_trash_contents(),
    }


# ==================== DYNAMIC DOCUMENT TYPES CRUD API (ADMIN WRITE / ALL READ) ====================

@app.get("/api/doc-types")
def api_list_doc_types(current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL"))):
    """Trả danh sách toàn bộ Mã chuẩn chứng từ động kèm phạm vi Cảng xếp/dỡ, điều kiện & bộ từ khóa."""
    return {"doc_types": get_all_document_types(include_inactive=False)}


@app.post("/api/doc-types", status_code=201)
def api_create_doc_type(
    payload: DocumentTypeCreateRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    """Tạo mới Mã chuẩn chứng từ động (CHỈ ADMIN), tự tạo keyword_rules và bổ sung vào tàu đang mở phù hợp."""
    try:
        res = create_document_type(
            code=payload.code,
            name=payload.name,
            description=payload.description or "",
            apply_loading=bool(payload.apply_loading),
            apply_discharging=bool(payload.apply_discharging),
            condition_type=payload.condition_type or "NONE",
            sort_order=payload.sort_order,
            primary_keywords=payload.primary_keywords,
            secondary_keywords=payload.secondary_keywords,
            exclude_keywords=payload.exclude_keywords,
            apply_to_existing_vessels=bool(payload.apply_to_existing_vessels),
            created_by=current_user["username"],
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    created = res["doc_type"]
    affected = res["affected_vessels_count"]
    scope_parts = []
    if created.get("apply_loading"):
        scope_parts.append("Cảng xếp")
    if created.get("apply_discharging"):
        scope_parts.append("Cảng dỡ")
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="CREATE_DOC_TYPE",
        details=(
            f"Tạo mã chuẩn mới '{created['code']}' ({created['name']}) · Phạm vi: {', '.join(scope_parts)} "
            f"· Điều kiện: {created.get('condition_type', 'NONE')} · Đã bổ sung vào {affected} tàu"
        ),
    )
    background_tasks.add_task(schedule_debounced_db_sync)

    return {
        "message": (
            f"Đã tạo mã chuẩn '{created['code']}'"
            + (f" và bổ sung vào {affected} chuyến tàu phù hợp." if affected > 0 else ".")
        ),
        "doc_type": created,
        "affected_vessels_count": affected,
        "doc_types": get_all_document_types(),
        "rules": get_all_keyword_rules(),
    }


@app.put("/api/doc-types/{code}")
def api_update_doc_type(
    code: str,
    payload: DocumentTypeUpdateRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    """Cập nhật thông tin & phạm vi Cảng xếp/Cảng dỡ của Mã chuẩn chứng từ (CHỈ ADMIN)."""
    try:
        res = update_document_type(
            code=code,
            name=payload.name,
            description=payload.description or "",
            apply_loading=bool(payload.apply_loading),
            apply_discharging=bool(payload.apply_discharging),
            condition_type=payload.condition_type or "NONE",
            sort_order=payload.sort_order,
            primary_keywords=payload.primary_keywords,
            secondary_keywords=payload.secondary_keywords,
            exclude_keywords=payload.exclude_keywords,
            apply_to_existing_vessels=bool(payload.apply_to_existing_vessels),
            updated_by=current_user["username"],
        )
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc).strip("'\""))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    updated = res["doc_type"]
    affected = res["affected_vessels_count"]
    preserved = res.get("preserved_with_files_count", 0)
    scope_parts = []
    if updated.get("apply_loading"):
        scope_parts.append("Cảng xếp")
    if updated.get("apply_discharging"):
        scope_parts.append("Cảng dỡ")
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="UPDATE_DOC_TYPE",
        details=(
            f"Cập nhật mã chuẩn '{updated['code']}' ({updated['name']}) · Phạm vi: {', '.join(scope_parts)} "
            f"· Điều kiện: {updated.get('condition_type', 'NONE')} · Đồng bộ {affected} tàu"
            + (f" (giữ nguyên {preserved} tàu đã có file)" if preserved > 0 else "")
        ),
    )
    background_tasks.add_task(schedule_debounced_db_sync)

    return {
        "message": (
            f"Đã cập nhật mã chuẩn '{updated['code']}'"
            + (f" (đã đồng bộ {affected} tàu" + (f", giữ nguyên {preserved} tàu đã nộp file" if preserved > 0 else "") + ")." if (affected > 0 or preserved > 0) else ".")
        ),
        "doc_type": updated,
        "affected_vessels_count": affected,
        "preserved_with_files_count": preserved,
        "doc_types": get_all_document_types(),
        "rules": get_all_keyword_rules(),
    }


@app.delete("/api/doc-types/{code}")
def api_delete_doc_type(
    code: str,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    """Xóa Mã chuẩn chứng từ tự tạo (CHỈ ADMIN; chặn xóa 21 mã hệ thống và chặn xóa nếu còn file đang dùng)."""
    try:
        res = delete_document_type(code)
    except KeyError as exc:
        raise HTTPException(status_code=404, detail=str(exc).strip("'\""))
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="DELETE_DOC_TYPE",
        details=(
            f"Xóa mã chuẩn tự tạo '{res['deleted_code']}' ({res.get('deleted_name', '')}) "
            f"· Đã dọn dòng checklist rỗng trên {res['affected_vessels_count']} tàu"
        ),
    )
    background_tasks.add_task(schedule_debounced_db_sync)

    return {
        "message": f"Đã xóa mã chuẩn '{res['deleted_code']}' và đồng bộ danh mục.",
        "deleted_code": res["deleted_code"],
        "affected_vessels_count": res["affected_vessels_count"],
        "doc_types": get_all_document_types(),
        "rules": get_all_keyword_rules(),
    }


# ==================== ADMIN KEYWORD RULES & PARSER INSPECTOR API ====================

@app.get("/api/admin/keywords")
def api_get_keyword_rules(current_user: Dict[str, Any] = Depends(require_roles("ADMIN"))):
    return {"rules": get_all_keyword_rules()}


@app.put("/api/admin/keywords/{doc_type}")
def api_update_keyword_rule(
    doc_type: str,
    payload: KeywordRuleUpdateRequest,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    try:
        updated = update_keyword_rule(
            doc_type=doc_type,
            primary_keywords=payload.primary_keywords,
            secondary_keywords=payload.secondary_keywords,
            exclude_keywords=payload.exclude_keywords,
            updated_by=current_user["username"],
        )
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="USER_MGMT",
        details=(
            f"Cập nhật bộ từ khóa nhận diện cho {updated['doc_type']} "
            f"(Chính: {len(updated['primary_keywords'])}, Phụ: {len(updated['secondary_keywords'])}, Loại trừ: {len(updated['exclude_keywords'])})"
        ),
    )
    background_tasks.add_task(schedule_debounced_db_sync)
    return {
        "message": f"Đã lưu bộ từ khóa cho {updated['doc_type']} (có hiệu lực ngay lập tức).",
        "rule": updated,
        "rules": get_all_keyword_rules(),
    }


@app.post("/api/admin/keywords/{doc_type}/reset")
def api_reset_keyword_rule(
    doc_type: str,
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    try:
        reset_item = reset_keyword_rule(doc_type, updated_by=current_user["username"])
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=str(exc))

    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="USER_MGMT",
        details=f"Khôi phục bộ từ khóa mặc định cho {reset_item['doc_type']}",
    )
    background_tasks.add_task(schedule_debounced_db_sync)
    return {
        "message": f"Đã khôi phục từ khóa mặc định cho {reset_item['doc_type']}.",
        "rule": reset_item,
        "rules": get_all_keyword_rules(),
    }


@app.post("/api/admin/keywords/reset-all")
def api_reset_all_keyword_rules(
    background_tasks: BackgroundTasks,
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    rules = reset_all_keyword_rules(updated_by=current_user["username"])
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="USER_MGMT",
        details="Khôi phục toàn bộ 21 bộ từ khóa nhận diện về mặc định",
    )
    background_tasks.add_task(schedule_debounced_db_sync)
    return {
        "message": "Đã khôi phục toàn bộ 21 bộ từ khóa về mặc định.",
        "rules": rules,
    }


@app.post("/api/admin/parser-test")
async def api_admin_parser_test(
    file: UploadFile = File(...),
    vessel_name: str = Form(""),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN")),
):
    """Công cụ Test nhận diện file (Parser Inspector) dành riêng cho Admin — không lưu file vào hồ sơ tàu."""
    content = await file.read()
    clean_name = validate_file_security(file.filename or "test.pdf", content)
    ext = os.path.splitext(clean_name)[1].lower()
    tmp_dir = os.path.join(STORAGE_ROOT, "__parser_inspector_tmp")
    os.makedirs(tmp_dir, exist_ok=True)
    tmp_path = os.path.join(tmp_dir, f"__test_{datetime.now(timezone.utc).strftime('%H%M%S%f')}_{clean_name}")

    try:
        with open(tmp_path, "wb") as f_out:
            f_out.write(content)
        parsed = await asyncio.to_thread(
            parse_and_validate_file,
            file_path=tmp_path,
            original_filename=clean_name,
            current_vessel_name=(vessel_name or "").strip(),
            enable_ocr=True,
        )
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass

    dynamic_dt_map = get_document_type_map(include_special=True)
    doc_info = dynamic_dt_map.get(parsed["doc_type"], DOC_TYPE_INFO.get(parsed["doc_type"], {}))
    enriched_candidates = []
    for cand in parsed.get("top_candidates") or []:
        c_info = dynamic_dt_map.get(cand["doc_type"], DOC_TYPE_INFO.get(cand["doc_type"], {}))
        enriched_candidates.append(
            {
                **cand,
                "doc_name": c_info.get("vn_name", c_info.get("name", cand["doc_type"])),
                "doc_name_en": c_info.get("en_name", c_info.get("name", cand["doc_type"])),
            }
        )

    return {
        "filename": clean_name,
        "file_ext": ext,
        "file_size": len(content),
        "ocr_engine": parsed.get("ocr_engine", "Text"),
        "ocr_note": parsed.get("ocr_note", ""),
        "ocr_error": parsed.get("ocr_error", ""),
        "ocr_failed": bool(parsed.get("ocr_failed")),
        "used_ocr": parsed.get("used_ocr", False),
        "elapsed_ms": parsed.get("elapsed_ms", 0),
        "raw_char_count": parsed.get("raw_char_count", 0),
        "doc_type": parsed["doc_type"],
        "doc_type_name": doc_info.get("vn_name", doc_info.get("name", parsed["doc_type"])),
        "doc_type_en_name": doc_info.get("en_name", doc_info.get("name", parsed["doc_type"])),
        "detected_method": parsed["detected_method"],
        "detected_keyword": parsed["detected_keyword"],
        "top_candidates": enriched_candidates,
        "target_vessel_name": (vessel_name or "").strip(),
        "detected_vessel_name": parsed["detected_vessel_name"],
        "vessel_candidates": parsed.get("vessel_candidates", []),
        "vessel_status": parsed.get("vessel_status", "NOT_CHECKED"),
        "is_wrong_vessel": parsed["is_wrong_vessel"],
        "error_code": parsed["error_code"],
        "error_message": parsed["error_message"],
        "extracted_text_preview": parsed.get("extracted_text_full_preview") or parsed.get("extracted_text_preview") or "",
    }


@app.post("/api/demo/reset")
def reset_demo_environment(
    background_tasks: BackgroundTasks = BackgroundTasks(),
    current_user: Dict[str, Any] = Depends(require_roles("ADMIN", "SGCL")),
):
    seed_initial_vessels(reset_existing=True)
    generate_all_sample_files()
    vessels = get_all_vessels()
    log_audit_event(
        username=current_user["username"],
        role=current_user["role"],
        action="CREATE_VESSEL",
        details="Khôi phục dữ liệu mẫu mặc định SGCL (Loading/Discharging/Phito)",
    )
    background_tasks.add_task(schedule_debounced_db_sync)
    return {
        "message": "Đã khôi phục dữ liệu mẫu mặc định.",
        "vessels": vessels,
    }


if __name__ == "__main__":
    import socket
    import uvicorn

    env_port = os.environ.get("PORT")
    if env_port and env_port.isdigit():
        chosen_port = int(env_port)
        host_addr = "0.0.0.0"
    else:
        host_addr = "127.0.0.1"
        preferred_ports = [8000, 8080, 8001, 8888, 5000]
        chosen_port = 8080
        for p in preferred_ports:
            with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
                try:
                    s.bind(("127.0.0.1", p))
                    chosen_port = p
                    break
                except OSError:
                    continue

    print(f"Starting PortCall Docs Enterprise MVP at: http://{host_addr}:{chosen_port}")
    uvicorn.run(app, host=host_addr, port=chosen_port)
