import os
import re
import json
import time
import base64
import sqlite3
import threading
from datetime import datetime, timezone
from typing import Dict, Any, Optional, List

import httpx
import requests

_ORIG_REQUESTS_POST = requests.post
_HTTPX_CLIENT = httpx.Client(
    follow_redirects=True,
    limits=httpx.Limits(max_connections=8, max_keepalive_connections=4),
)

_DEBOUNCE_LOCK = threading.Lock()
_DEBOUNCE_TIMER: Optional[threading.Timer] = None
DB_SYNC_DEBOUNCE_SECONDS: float = 2.5


def _post_json(url: str, body: Dict[str, Any], timeout: float) -> Any:
    """Gửi HTTP POST JSON với keep-alive httpx.Client (tương thích mock requests.post trong unit test)."""
    if requests.post is not _ORIG_REQUESTS_POST:
        return requests.post(
            url,
            data=json.dumps(body),
            headers={"Content-Type": "application/json"},
            timeout=timeout,
            allow_redirects=True,
        )
    return _HTTPX_CLIENT.post(
        url,
        content=json.dumps(body).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        timeout=timeout,
    )

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ENV_FILE_PATH = os.path.join(BASE_DIR, ".env")
DB_PATH = os.path.join(BASE_DIR, "port_checklist.db")

GDRIVE_EXEC_URL_RE = re.compile(r"^https://script\.google\.com/macros/s/[^/\s]+/exec$")

# Ghi nhận biến môi trường thực sự từ OS/Render TRƯỚC khi đọc .env cục bộ
_PROCESS_ENV_BRIDGE_URL: str = (os.environ.get("GDRIVE_BRIDGE_URL") or "").strip()
_PROCESS_ENV_BRIDGE_SECRET: str = (os.environ.get("BRIDGE_SECRET_KEY") or "").strip()

_last_sync_info: Dict[str, Any] = {
    "last_sync_at": None,
    "last_sync_status": "IDLE",
    "last_error": "",
    "root_folder_url": "",
    "drive_owner_email": "",
    "ocr_supported": None,
    "capabilities": [],
    "capabilities_checked": False,
    "config_source": "ENV" if _PROCESS_ENV_BRIDGE_URL else "DOTENV",
}
_db_sync_blocked: bool = False


def validate_bridge_url(bridge_url: str) -> str:
    """Làm sạch và kiểm tra chặt định dạng URL Web App của Google Apps Script."""
    clean = (bridge_url or "").strip()
    if not clean:
        return ""
    if not GDRIVE_EXEC_URL_RE.match(clean):
        raise ValueError(
            "Định dạng URL Google Apps Script không hợp lệ. "
            "URL bắt buộc phải có dạng: https://script.google.com/macros/s/<DEPLOYMENT_ID>/exec"
        )
    return clean


def _write_env_file(clean_url: str, clean_secret: str) -> None:
    """Ghi đồng bộ GDRIVE_BRIDGE_URL và BRIDGE_SECRET_KEY xuống file .env cục bộ."""
    env_lines: List[str] = []
    existing_keys = set()
    if os.path.exists(ENV_FILE_PATH):
        try:
            with open(ENV_FILE_PATH, "r", encoding="utf-8") as f:
                for line in f:
                    s = line.strip()
                    if s.startswith("GDRIVE_BRIDGE_URL="):
                        env_lines.append(f'GDRIVE_BRIDGE_URL="{clean_url}"\n')
                        existing_keys.add("GDRIVE_BRIDGE_URL")
                    elif s.startswith("BRIDGE_SECRET_KEY="):
                        env_lines.append(f'BRIDGE_SECRET_KEY="{clean_secret}"\n')
                        existing_keys.add("BRIDGE_SECRET_KEY")
                    else:
                        env_lines.append(line if line.endswith("\n") else line + "\n")
        except Exception:
            pass

    if "GDRIVE_BRIDGE_URL" not in existing_keys:
        env_lines.append(f'GDRIVE_BRIDGE_URL="{clean_url}"\n')
    if "BRIDGE_SECRET_KEY" not in existing_keys:
        env_lines.append(f'BRIDGE_SECRET_KEY="{clean_secret}"\n')

    try:
        with open(ENV_FILE_PATH, "w", encoding="utf-8") as f:
            f.writelines(env_lines)
    except Exception:
        pass


def _load_dotenv_if_exists() -> None:
    """Đọc file .env cục bộ nếu có — TUYỆT ĐỐI không ghi đè biến môi trường hệ thống (Render)."""
    if not os.path.exists(ENV_FILE_PATH):
        return
    try:
        with open(ENV_FILE_PATH, "r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line or line.startswith("#") or "=" not in line:
                    continue
                k, v = line.split("=", 1)
                k = k.strip()
                v = v.strip().strip('"').strip("'")
                if k and k not in os.environ:
                    os.environ[k] = v
    except Exception:
        pass


_load_dotenv_if_exists()


def enforce_env_bridge_priority(override_env_url: Optional[str] = None) -> str:
    """
    Cơ chế ưu tiên số 1 cho biến môi trường GDRIVE_BRIDGE_URL lúc khởi động (Render / Docker):
    - Nếu biến môi trường GDRIVE_BRIDGE_URL (lúc khởi động process hoặc truyền vào) hợp lệ và khác rỗng:
      ghi đè đồng bộ xuống os.environ và file .env cục bộ, khởi tạo lại trạng thái client.
    - Tuyệt đối không để cấu hình cũ trong .env hoặc port_checklist_backup.db ghi đè ngược lại biến môi trường.
    """
    candidate = (override_env_url if override_env_url is not None else _PROCESS_ENV_BRIDGE_URL).strip()
    if candidate:
        try:
            valid_url = validate_bridge_url(candidate)
        except ValueError:
            valid_url = candidate if candidate.startswith("https://script.google.com/") else ""
        if valid_url:
            prev_url = (os.environ.get("GDRIVE_BRIDGE_URL") or "").strip()
            os.environ["GDRIVE_BRIDGE_URL"] = valid_url
            if _PROCESS_ENV_BRIDGE_SECRET:
                os.environ["BRIDGE_SECRET_KEY"] = _PROCESS_ENV_BRIDGE_SECRET
            _last_sync_info["config_source"] = "ENV"
            if prev_url != valid_url:
                _last_sync_info["drive_owner_email"] = ""
                _last_sync_info["root_folder_url"] = ""
                _last_sync_info["last_error"] = ""
                _last_sync_info["ocr_supported"] = None
                _last_sync_info["capabilities"] = []
                _last_sync_info["capabilities_checked"] = False
            _write_env_file(valid_url, get_bridge_secret())
            return valid_url
    return get_bridge_url()


def get_bridge_url() -> str:
    return (os.environ.get("GDRIVE_BRIDGE_URL") or "").strip()


def get_bridge_secret() -> str:
    return (os.environ.get("BRIDGE_SECRET_KEY") or "PORTCALL_SECRET_2026").strip()


def is_bridge_enabled() -> bool:
    url = get_bridge_url()
    return bool(url and GDRIVE_EXEC_URL_RE.match(url))


def test_bridge_url_live(
    bridge_url: str,
    secret_key: Optional[str] = None,
    timeout: int = 10,
) -> Dict[str, Any]:
    """Kiểm tra kết nối PING trực tiếp tới 1 URL Google Apps Script trước khi lưu cấu hình."""
    try:
        clean_url = validate_bridge_url(bridge_url)
    except ValueError as exc:
        return {"ok": False, "error": str(exc)}

    if not clean_url:
        return {"ok": True, "local_mode": True}

    clean_secret = (secret_key or get_bridge_secret() or "PORTCALL_SECRET_2026").strip()
    try:
        resp = _post_json(
            clean_url,
            {"action": "PING", "secretKey": clean_secret},
            timeout=timeout,
        )
        if resp.status_code != 200:
            return {
                "ok": False,
                "error": f"Google Apps Script trả về HTTP {resp.status_code}. Vui lòng kiểm tra quyền truy cập Web App (Anyone).",
            }
        try:
            data = resp.json()
        except Exception:
            snippet = (resp.text or "")[:180].strip()
            if "accounts.google.com" in snippet or "<html" in snippet.lower():
                return {
                    "ok": False,
                    "error": "Google Apps Script trả về trang HTML đăng nhập thay vì JSON. Hãy Deploy Web App ở chế độ Execute as: Me & Who has access: Anyone.",
                }
            return {
                "ok": False,
                "error": f"Phản hồi từ Google Apps Script không phải JSON hợp lệ: {snippet or 'empty body'}",
            }

        if not data.get("ok"):
            return {
                "ok": False,
                "error": data.get("error") or "Google Apps Script từ chối kết nối (ok=false).",
            }
        return data
    except (requests.exceptions.Timeout, httpx.TimeoutException):
        return {"ok": False, "error": f"Hết thời gian chờ ({timeout}s) khi kết nối tới Google Apps Script."}
    except Exception as exc:
        return {"ok": False, "error": f"Lỗi mạng khi kết nối Google Apps Script: {exc}"}


def set_bridge_config(
    bridge_url: str,
    secret_key: Optional[str] = None,
    ping_result: Optional[Dict[str, Any]] = None,
) -> None:
    """Cập nhật GDRIVE_BRIDGE_URL ngay trong bộ nhớ (không cần restart server) và lưu đồng bộ xuống .env."""
    global _db_sync_blocked
    prev_url = get_bridge_url()
    clean_url = validate_bridge_url(bridge_url)
    clean_secret = (secret_key or get_bridge_secret() or "PORTCALL_SECRET_2026").strip()

    if clean_url != prev_url or not clean_url:
        _last_sync_info["drive_owner_email"] = ""
        _last_sync_info["root_folder_url"] = ""
        _last_sync_info["ocr_supported"] = None
        _last_sync_info["capabilities"] = []
        _last_sync_info["capabilities_checked"] = False

    os.environ["GDRIVE_BRIDGE_URL"] = clean_url
    os.environ["BRIDGE_SECRET_KEY"] = clean_secret
    _last_sync_info["config_source"] = "ADMIN_UI" if clean_url else "LOCAL"
    _db_sync_blocked = False

    if ping_result and ping_result.get("ok"):
        _last_sync_info["last_sync_at"] = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
        _last_sync_info["last_sync_status"] = "OK"
        _last_sync_info["last_error"] = ""
        if ping_result.get("rootFolderUrl"):
            _last_sync_info["root_folder_url"] = ping_result["rootFolderUrl"]
        owner_email = str(
            ping_result.get("drive_owner_email") or ping_result.get("driveOwnerEmail") or ""
        ).strip()
        if owner_email:
            _last_sync_info["drive_owner_email"] = owner_email
        _last_sync_info["capabilities_checked"] = True
        if "ocrSupported" in ping_result:
            _last_sync_info["ocr_supported"] = bool(ping_result.get("ocrSupported"))
        else:
            _last_sync_info["ocr_supported"] = False
        raw_caps = ping_result.get("capabilities")
        if isinstance(raw_caps, list):
            _last_sync_info["capabilities"] = [str(x).strip().upper() for x in raw_caps if str(x).strip()]
        else:
            _last_sync_info["capabilities"] = []
    elif not clean_url:
        _last_sync_info["last_sync_status"] = "IDLE"
        _last_sync_info["last_error"] = ""

    _write_env_file(clean_url, clean_secret)


def get_bridge_status() -> Dict[str, Any]:
    """Trả về trạng thái kết nối Google Drive Cloud (Tuyệt đối không lộ BRIDGE_SECRET_KEY ra UI)."""
    url = get_bridge_url()
    enabled = is_bridge_enabled()
    masked_url = ""
    if url:
        masked_url = url[:48] + "..." + url[-10:] if len(url) > 62 else url
    caps = list(_last_sync_info.get("capabilities") or [])
    ocr_sup = _last_sync_info.get("ocr_supported")
    if not enabled:
        ocr_ready: Optional[bool] = None
    elif _last_sync_info.get("capabilities_checked"):
        ocr_ready = bool("OCR_EXTRACT" in caps and ocr_sup is not False)
    else:
        ocr_ready = None

    return {
        "enabled": enabled,
        "mode": "GDRIVE_CLOUD" if enabled else "LOCAL_STORAGE",
        "bridge_url": url,
        "masked_url": masked_url,
        "system_db_folder": ".PortCall_System_DB_DoNotDelete",
        "last_sync_at": _last_sync_info["last_sync_at"],
        "last_sync_status": _last_sync_info["last_sync_status"],
        "last_error": _last_sync_info["last_error"],
        "last_sync_error": _last_sync_info["last_error"],
        "root_folder_url": _last_sync_info["root_folder_url"],
        "drive_owner_email": _last_sync_info["drive_owner_email"],
        "ocr_supported": ocr_sup,
        "capabilities": caps,
        "ocr_capability_ready": ocr_ready,
        "config_source": _last_sync_info["config_source"],
    }


def _call_bridge(
    payload: Dict[str, Any],
    timeout: int = 20,
    track_sync_status: bool = True,
) -> Dict[str, Any]:
    """Gửi HTTP POST tới Google Apps Script Web App Bridge với timeout chặt & kết nối tái sử dụng."""
    url = get_bridge_url()
    if not url:
        return {"ok": False, "error": "GDRIVE_BRIDGE_URL chưa được cấu hình."}

    body = dict(payload)
    body["secretKey"] = get_bridge_secret()

    try:
        resp = _post_json(url, body, timeout=timeout)
        if resp.status_code != 200:
            err_msg = f"HTTP {resp.status_code} từ Google Apps Script Bridge"
            if track_sync_status:
                _last_sync_info["last_sync_status"] = "ERROR"
                _last_sync_info["last_error"] = err_msg
            return {"ok": False, "error": err_msg}

        try:
            data = resp.json()
        except Exception:
            err_msg = "Phản hồi từ Google Apps Script không phải JSON hợp lệ (kiểm tra quyền Anyone)."
            if track_sync_status:
                _last_sync_info["last_sync_status"] = "ERROR"
                _last_sync_info["last_error"] = err_msg
            return {"ok": False, "error": err_msg}

        if data.get("ok"):
            if track_sync_status:
                _last_sync_info["last_sync_at"] = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
                _last_sync_info["last_sync_status"] = "OK"
                _last_sync_info["last_error"] = ""
            if data.get("rootFolderUrl"):
                _last_sync_info["root_folder_url"] = data["rootFolderUrl"]
            owner_email = str(data.get("drive_owner_email") or data.get("driveOwnerEmail") or "").strip()
            if owner_email:
                _last_sync_info["drive_owner_email"] = owner_email
            if "ocrSupported" in data:
                _last_sync_info["ocr_supported"] = bool(data.get("ocrSupported"))
            if str(payload.get("action") or "").upper() == "PING":
                _last_sync_info["capabilities_checked"] = True
                raw_caps = data.get("capabilities")
                if isinstance(raw_caps, list):
                    _last_sync_info["capabilities"] = [str(x).strip().upper() for x in raw_caps if str(x).strip()]
                else:
                    _last_sync_info["capabilities"] = []
                if "ocrSupported" not in data:
                    _last_sync_info["ocr_supported"] = False
        else:
            if track_sync_status:
                _last_sync_info["last_sync_status"] = "ERROR"
                _last_sync_info["last_error"] = data.get("error", "Unknown error")
        return data
    except Exception as exc:
        err_str = str(exc)
        if track_sync_status:
            _last_sync_info["last_sync_status"] = "ERROR"
            _last_sync_info["last_error"] = err_str
        print(f"[GDriveBridge] Lỗi kết nối Bridge ({payload.get('action')}): {err_str}")
        return {"ok": False, "error": err_str}


def ping_bridge() -> Dict[str, Any]:
    return _call_bridge({"action": "PING"}, timeout=10)


def load_db_from_gdrive_detailed(
    db_path: str = DB_PATH,
    attempts: int = 1,
    timeout: int = 12,
) -> str:
    """
    Gọi LOAD_DB khi Server vừa khởi động (startup):
    - Nếu GDRIVE_BRIDGE_URL chưa cấu hình -> trả về 'DISABLED'.
    - Nếu trên Google Drive (.PortCall_System_DB_DoNotDelete) đã có file DB hợp lệ, tải về ghi đè làm DB hiện hành -> 'RESTORED'.
    - Nếu Google Drive xác nhận chưa từng có file backup DB (exists == False) -> 'NOT_FOUND'.
    - Nếu gặp lỗi kết nối/timeout -> retry nhanh; nếu vẫn lỗi trả về 'ERROR' và bật khóa bảo vệ không cho sync đè DB lên Drive.
    """
    global _db_sync_blocked
    if not is_bridge_enabled():
        _db_sync_blocked = False
        return "DISABLED"

    print("[GDriveBridge] Đang kiểm tra và tải port_checklist_backup.db từ Google Drive...")
    res: Dict[str, Any] = {"ok": False, "error": "Not executed"}
    total_attempts = max(1, int(attempts))
    for attempt in range(total_attempts):
        res = _call_bridge(
            {"action": "LOAD_DB", "systemDbFolderName": ".PortCall_System_DB_DoNotDelete"},
            timeout=timeout,
        )
        if res.get("ok"):
            break
        if attempt < total_attempts - 1:
            print(f"[GDriveBridge] Retry LOAD_DB lần {attempt + 2}/{total_attempts} sau lỗi tạm thời...")
            time.sleep(1.5)

    if not res.get("ok"):
        _db_sync_blocked = True
        print(f"[GDriveBridge] Lỗi kết nối Google Drive lúc startup: {res.get('error')} (Đã bật khóa an toàn không ghi đè DB Drive).")
        return "ERROR"

    if not res.get("exists") or not res.get("dbBase64"):
        _db_sync_blocked = False
        print("[GDriveBridge] Chưa từng có bản backup DB trên Google Drive (NOT_FOUND).")
        return "NOT_FOUND"

    try:
        raw_bytes = base64.b64decode(res["dbBase64"])
        if not raw_bytes.startswith(b"SQLite format 3\x00"):
            _db_sync_blocked = True
            print("[GDriveBridge] Dữ liệu tải về không phải SQLite hợp lệ.")
            return "ERROR"

        os.makedirs(os.path.dirname(os.path.abspath(db_path)), exist_ok=True)
        with open(db_path, "wb") as f_out:
            f_out.write(raw_bytes)
        _db_sync_blocked = False
        print(f"[GDriveBridge] Đã khôi phục thành công port_checklist.db ({len(raw_bytes)} bytes) từ Google Drive!")
        return "RESTORED"
    except Exception as exc:
        _db_sync_blocked = True
        print(f"[GDriveBridge] Lỗi giải mã DB từ Google Drive: {exc}")
        return "ERROR"


def load_db_from_gdrive(db_path: str = DB_PATH) -> bool:
    return load_db_from_gdrive_detailed(db_path) == "RESTORED"


def sync_db_to_gdrive(db_path: str = DB_PATH, force: bool = False) -> Dict[str, Any]:
    """Đẩy toàn bộ file SQLite port_checklist.db lên thư mục ẩn .PortCall_System_DB_DoNotDelete trên Google Drive."""
    global _db_sync_blocked
    if not is_bridge_enabled() or not os.path.exists(db_path):
        return {"ok": False, "skipped": True}
    if _db_sync_blocked and not force:
        msg = "Tạm khóa đồng bộ DB tự động để bảo vệ dữ liệu thật trên Drive (vì LOAD_DB lúc khởi động gặp lỗi)."
        print(f"[GDriveBridge] {msg}")
        return {"ok": False, "skipped": True, "error": msg}

    try:
        with open(db_path, "rb") as f_in:
            raw_bytes = f_in.read()
        b64_str = base64.b64encode(raw_bytes).decode("ascii")
        res = _call_bridge(
            {
                "action": "SYNC_DB",
                "systemDbFolderName": ".PortCall_System_DB_DoNotDelete",
                "dbBase64": b64_str,
            },
            timeout=10,
        )
        if res.get("ok"):
            _db_sync_blocked = False
            print(f"[GDriveBridge] Đồng bộ port_checklist.db lên Google Drive thành công (FileID: {res.get('dbFileId')}).")
        return res
    except Exception as exc:
        print(f"[GDriveBridge] Lỗi đồng bộ DB lên Google Drive: {exc}")
        return {"ok": False, "error": str(exc)}


def cancel_pending_db_sync() -> None:
    """Hủy lịch SYNC_DB đang chờ (dùng khi tắt server hoặc chạy unit test)."""
    global _DEBOUNCE_TIMER
    with _DEBOUNCE_LOCK:
        if _DEBOUNCE_TIMER is not None:
            _DEBOUNCE_TIMER.cancel()
            _DEBOUNCE_TIMER = None


def schedule_debounced_db_sync(delay_seconds: float = DB_SYNC_DEBOUNCE_SECONDS) -> None:
    """
    Gom nhịp đồng bộ DB (Debounced SYNC_DB):
    Chờ delay_seconds (mặc định 2.5s) sau thao tác cuối cùng rồi mới đẩy 1 lần duy nhất
    port_checklist_backup.db lên Google Drive trong luồng nền (không chặn request API).
    """
    global _DEBOUNCE_TIMER
    if not is_bridge_enabled():
        return

    def _run_sync() -> None:
        global _DEBOUNCE_TIMER
        with _DEBOUNCE_LOCK:
            _DEBOUNCE_TIMER = None
        sync_db_to_gdrive()

    with _DEBOUNCE_LOCK:
        if _DEBOUNCE_TIMER is not None:
            _DEBOUNCE_TIMER.cancel()
        timer = threading.Timer(max(0.1, float(delay_seconds)), _run_sync)
        timer.daemon = True
        _DEBOUNCE_TIMER = timer
        timer.start()


def _update_vessel_gdrive_meta(vessel_id: int, folder_id: str, folder_url: str) -> None:
    try:
        conn = sqlite3.connect(DB_PATH)
        conn.execute(
            "UPDATE vessels SET gdrive_folder_id = ?, gdrive_folder_url = ? WHERE id = ?",
            (folder_id or "", folder_url or "", vessel_id),
        )
        conn.commit()
        conn.close()
    except Exception as exc:
        print(f"[GDriveBridge] Lỗi cập nhật metadata folder tàu: {exc}")


def _update_file_gdrive_meta(file_id: int, gdrive_file_id: str, gdrive_view_url: str, sync_status: str = "SYNCED") -> None:
    try:
        conn = sqlite3.connect(DB_PATH)
        conn.execute(
            """
            UPDATE uploaded_files
            SET gdrive_file_id = ?, gdrive_view_url = ?, sync_status = ?
            WHERE id = ?
            """,
            (gdrive_file_id or "", gdrive_view_url or "", sync_status, file_id),
        )
        conn.commit()
        conn.close()
    except Exception as exc:
        print(f"[GDriveBridge] Lỗi cập nhật metadata file Drive: {exc}")


def bg_create_vessel_folder_and_sync(vessel_id: int, vessel_folder_name: str) -> None:
    """BackgroundTask: Tạo thư mục tàu trên Google Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    res = _call_bridge(
        {
            "action": "CREATE_VESSEL_FOLDER",
            "vesselFolderName": vessel_folder_name,
        },
        timeout=15,
    )
    if res.get("ok"):
        _update_vessel_gdrive_meta(vessel_id, res.get("folderId", ""), res.get("folderUrl", ""))
    schedule_debounced_db_sync()


def bg_rename_vessel_folder_and_sync(
    vessel_id: int,
    gdrive_folder_id: str,
    old_folder_name: str,
    new_folder_name: str,
) -> None:
    """BackgroundTask: Đổi tên thư mục tàu trên Google Drive khi cập nhật Tên tàu / ETA và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    if old_folder_name != new_folder_name:
        res = _call_bridge(
            {
                "action": "RENAME_VESSEL_FOLDER",
                "folderId": gdrive_folder_id,
                "oldFolderName": old_folder_name,
                "newFolderName": new_folder_name,
            },
            timeout=15,
        )
        if res.get("ok"):
            _update_vessel_gdrive_meta(vessel_id, res.get("folderId", gdrive_folder_id), res.get("folderUrl", ""))
    schedule_debounced_db_sync()


def bg_upload_doc_and_sync(
    file_id: int,
    vessel_id: int,
    vessel_folder_name: str,
    local_file_path: str,
    stored_filename: str,
    mime_type: str,
    sub_folder_name: str = "",
) -> None:
    """BackgroundTask: Đẩy file chứng từ lên thư mục tàu (timeout 20s) và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    if not os.path.exists(local_file_path):
        schedule_debounced_db_sync()
        return

    try:
        with open(local_file_path, "rb") as f_in:
            file_bytes = f_in.read()
        b64_data = base64.b64encode(file_bytes).decode("ascii")
        res = _call_bridge(
            {
                "action": "UPLOAD_DOC",
                "vesselFolderName": vessel_folder_name,
                "subFolderName": sub_folder_name,
                "fileName": stored_filename,
                "mimeType": mime_type,
                "fileBase64": b64_data,
            },
            timeout=20,
        )
        if res.get("ok"):
            _update_file_gdrive_meta(file_id, res.get("fileId", ""), res.get("viewUrl", ""), "SYNCED")
            if res.get("folderId"):
                _update_vessel_gdrive_meta(vessel_id, res.get("folderId", ""), res.get("folderUrl", ""))
    except Exception as exc:
        print(f"[GDriveBridge] Lỗi upload chứng từ '{stored_filename}' lên Drive: {exc}")

    schedule_debounced_db_sync()


def bg_rename_doc_and_sync(
    file_id: int,
    vessel_id: int,
    gdrive_file_id: str,
    new_stored_filename: str,
    vessel_folder_name: str,
    local_file_path: str,
    mime_type: str,
    replace_existing: bool = True,
    target_sub_folder_name: str = "",
) -> None:
    """BackgroundTask: Đổi tên/chuyển thư mục trên Google Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    if gdrive_file_id:
        res = _call_bridge(
            {
                "action": "RENAME_DOC",
                "fileId": gdrive_file_id,
                "newFileName": new_stored_filename,
                "vesselFolderName": vessel_folder_name,
                "targetSubFolderName": target_sub_folder_name,
                "replaceExistingInFolder": replace_existing,
            },
            timeout=15,
        )
        if res.get("ok"):
            _update_file_gdrive_meta(file_id, res.get("fileId", gdrive_file_id), res.get("viewUrl", ""), "SYNCED")
            schedule_debounced_db_sync()
            return

    bg_upload_doc_and_sync(
        file_id=file_id,
        vessel_id=vessel_id,
        vessel_folder_name=vessel_folder_name,
        local_file_path=local_file_path,
        stored_filename=new_stored_filename,
        mime_type=mime_type,
        sub_folder_name=target_sub_folder_name,
    )


def rename_doc_on_gdrive_sync(gdrive_file_id: str, new_stored_filename: str, replace_existing: bool = True) -> Dict[str, Any]:
    """Đổi tên trực tiếp file trên Google Drive (dùng trong đồng bộ 2 chiều từ Drive về Web)."""
    if not is_bridge_enabled() or not gdrive_file_id:
        return {"ok": False}
    return _call_bridge(
        {
            "action": "RENAME_DOC",
            "fileId": gdrive_file_id,
            "newFileName": new_stored_filename,
            "replaceExistingInFolder": replace_existing,
        },
        timeout=15,
    )


def fetch_vessel_folder_from_gdrive(
    gdrive_folder_id: str,
    vessel_folder_name: str,
    known_file_ids: List[str],
) -> Dict[str, Any]:
    """Gọi SYNC_FOLDER_FROM_DRIVE để quét các file người dùng tải trực tiếp lên thư mục tàu trên Google Drive."""
    if not is_bridge_enabled():
        return {"ok": False, "error": "Chưa kích hoạt kết nối Google Drive Cloud."}
    return _call_bridge(
        {
            "action": "SYNC_FOLDER_FROM_DRIVE",
            "folderId": gdrive_folder_id or "",
            "vesselFolderName": vessel_folder_name,
            "knownFileIds": known_file_ids,
        },
        timeout=20,
    )


def bg_delete_doc_and_sync(
    gdrive_file_id: str,
    vessel_folder_name: str,
    stored_filename: str,
    sub_folder_name: str = "",
) -> None:
    """BackgroundTask: Xóa file chứng từ trên Google Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    if gdrive_file_id or stored_filename:
        _call_bridge(
            {
                "action": "DELETE_DOC",
                "fileId": gdrive_file_id,
                "vesselFolderName": vessel_folder_name,
                "subFolderName": sub_folder_name,
                "fileName": stored_filename,
            },
            timeout=15,
        )
    schedule_debounced_db_sync()


def bg_batch_delete_docs_and_sync(items: List[Dict[str, str]]) -> None:
    """BackgroundTask: Xóa hàng loạt file trên Google Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    for it in items:
        fid = it.get("gdrive_file_id") or ""
        vfolder = it.get("vessel_folder_name") or ""
        sname = it.get("stored_filename") or ""
        sub_f = it.get("sub_folder") or ""
        if fid or sname:
            _call_bridge(
                {
                    "action": "DELETE_DOC",
                    "fileId": fid,
                    "vesselFolderName": vfolder,
                    "subFolderName": sub_f,
                    "fileName": sname,
                },
                timeout=15,
            )
    schedule_debounced_db_sync()


def bg_clear_vessel_folder_and_sync(gdrive_folder_id: str, vessel_folder_name: str) -> None:
    """BackgroundTask: Làm trống toàn bộ chứng từ trong thư mục tàu trên Google Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    _call_bridge(
        {
            "action": "CLEAR_VESSEL_FOLDER",
            "folderId": gdrive_folder_id,
            "vesselFolderName": vessel_folder_name,
        },
        timeout=15,
    )
    schedule_debounced_db_sync()


def bg_delete_vessel_folder_and_sync(gdrive_folder_id: str, vessel_folder_name: str) -> None:
    """BackgroundTask: Xóa thư mục tàu trên Google Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    _call_bridge(
        {
            "action": "DELETE_VESSEL_FOLDER",
            "folderId": gdrive_folder_id,
            "vesselFolderName": vessel_folder_name,
        },
        timeout=15,
    )
    schedule_debounced_db_sync()


def bg_batch_delete_vessel_folders_and_sync(folders: List[Dict[str, str]]) -> None:
    """BackgroundTask: Xóa hàng loạt thư mục tàu trên Google Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    for fld in folders:
        _call_bridge(
            {
                "action": "DELETE_VESSEL_FOLDER",
                "folderId": fld.get("gdrive_folder_id", ""),
                "vesselFolderName": fld.get("folder_name", ""),
            },
            timeout=15,
        )
    schedule_debounced_db_sync()


def download_doc_from_gdrive_if_missing(gdrive_file_id: str, dest_abs_path: str) -> bool:
    """
    Nếu container Render vừa khởi động lại làm mất file vật lý trong ./storage/...,
    tự động kéo file từ Google Drive về theo gdrive_file_id để phục vụ tải/xem file.
    """
    if not is_bridge_enabled() or not gdrive_file_id:
        return False
    res = _call_bridge({"action": "DOWNLOAD_DOC", "fileId": gdrive_file_id}, timeout=20)
    if not res.get("ok") or not res.get("fileBase64"):
        return False
    try:
        os.makedirs(os.path.dirname(os.path.abspath(dest_abs_path)), exist_ok=True)
        with open(dest_abs_path, "wb") as f_out:
            f_out.write(base64.b64decode(res["fileBase64"]))
        return True
    except Exception as exc:
        print(f"[GDriveBridge] Lỗi tải file từ Drive: {exc}")
        return False


def ocr_extract_via_gdrive(
    file_bytes: bytes,
    filename: str,
    mime_type: str = "image/jpeg",
    timeout: int = 25,
) -> Dict[str, Any]:
    """
    Phương án 1B (Cloud Drive OCR, 0 MB RAM cục bộ): Gửi từng trang ảnh JPEG nén (~150-350 KB)
    hoặc ảnh chụp sang Google Apps Script action OCR_EXTRACT (timeout mặc định 25s).
    """
    if not is_bridge_enabled() or not file_bytes:
        return {"ok": False, "error": "Google Drive Bridge chưa được kích hoạt."}
    try:
        b64_data = base64.b64encode(file_bytes).decode("ascii")
        res = _call_bridge(
            {
                "action": "OCR_EXTRACT",
                "fileName": filename,
                "filename": filename,
                "mimeType": mime_type,
                "mime_type": mime_type,
                "fileBase64": b64_data,
                "file_base64": b64_data,
            },
            timeout=timeout,
            track_sync_status=False,
        )
        return res
    except Exception as exc:
        return {"ok": False, "error": str(exc)}


def bg_restore_vessel_folder_and_sync(
    gdrive_folder_id: str,
    child_file_ids: Optional[List[str]] = None,
) -> None:
    """BackgroundTask: Khôi phục thư mục tàu từ Thùng rác Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    clean_child_ids = [fid for fid in (child_file_ids or []) if fid]
    if gdrive_folder_id or clean_child_ids:
        _call_bridge(
            {
                "action": "RESTORE_FROM_TRASH",
                "itemType": "FOLDER",
                "folderId": gdrive_folder_id or "",
                "fileIds": clean_child_ids,
            },
            timeout=15,
        )
    schedule_debounced_db_sync()


def bg_restore_doc_and_sync(gdrive_file_id: str, vessel_folder_id: str = "") -> None:
    """BackgroundTask: Khôi phục 1 file chứng từ từ Thùng rác Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    if gdrive_file_id:
        payload: Dict[str, Any] = {
            "action": "RESTORE_FROM_TRASH",
            "itemType": "FILE",
            "fileId": gdrive_file_id,
        }
        if vessel_folder_id:
            payload["folderId"] = vessel_folder_id
        _call_bridge(payload, timeout=15)
    schedule_debounced_db_sync()


def bg_permanent_delete_and_sync(
    folder_ids: Optional[List[str]] = None,
    file_ids: Optional[List[str]] = None,
) -> None:
    """BackgroundTask: Xóa vĩnh viễn file/thư mục trên Google Drive và lên lịch Debounced SYNC_DB."""
    if not is_bridge_enabled():
        return
    clean_folders = [fid for fid in (folder_ids or []) if fid]
    clean_files = [fid for fid in (file_ids or []) if fid]
    if clean_folders or clean_files:
        _call_bridge(
            {
                "action": "PERMANENT_DELETE",
                "folderIds": clean_folders,
                "fileIds": clean_files,
            },
            timeout=20,
        )
    schedule_debounced_db_sync()
