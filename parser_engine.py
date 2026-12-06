import gc
import os
import re
import time
import json
import sqlite3
import threading
import warnings
import unicodedata
from typing import Dict, Any, List, Tuple, Optional

warnings.filterwarnings("ignore", category=FutureWarning)
import fitz  # PyMuPDF
import openpyxl
import docx  # python-docx


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DB_PATH = os.path.join(BASE_DIR, "port_checklist.db")

IMAGE_EXTS = (".jpg", ".jpeg", ".png")
OCR_CHAR_THRESHOLD = 40
OCR_MAX_PDF_PAGES = 2
OCR_RENDER_DPI = 160
OCR_JPEG_QUALITY = 82
OCR_REQUEST_TIMEOUT = 25
OCR_SCAN_FALLBACK_MSG = "Chưa đọc được chữ từ bản scan — Vui lòng xem file và xác nhận thủ công"

# ==================== BỘ 21 CHỨNG TỪ CHUẨN — DEFAULT KEYWORD RULES ====================
# Phân loại theo Vùng Trọng Số (Zone-Weighted Scoring) hỗ trợ tùy biến động từ SQLite (keyword_rules):
# - primary_keywords: Vùng 1 (Tiêu đề Trang 1: 15 dòng đầu hoặc 35% ký tự đầu Trang 1) -> +100 điểm;
#                     Vùng 2 (Tên file gốc) -> +40 điểm; Vùng 3 (Thân Trang 1) -> +10 điểm.
# - secondary_keywords: Vùng 1 -> +55 điểm; Vùng 2 (Tên file gốc) -> +35 điểm; Vùng 3 -> +20 điểm.
# - exclude_keywords: Nếu xuất hiện trên Trang 1 (đã cắt mục đính kèm/ghi chú biên soạn) -> loại bỏ mã này.
# Ngưỡng tối thiểu: >= 30 điểm; dưới 30 điểm -> UNCLASSIFIED.

DEFAULT_KEYWORD_RULES_LIST: List[Tuple[str, Dict[str, List[str]]]] = [
    (
        "LOA_BL_AUTH",
        {
            "primary_keywords": [
                "LETTER OF AUTHORIZATION",
                "LETTER OF AUTHORITY",
                "AUTHORIZATION TO SIGN",
                "AUTHORIZATION TO STAMP",
                "SIGN BILL OF LADING",
                "SIGN B/L",
                "THƯ ỦY QUYỀN ĐÓNG DẤU",
                "ỦY QUYỀN ĐÓNG DẤU",
                "ỦY QUYỀN KÝ VẬN ĐƠN",
                "ỦY QUYỀN KÝ B/L",
            ],
            "secondary_keywords": [
                "LOA BL AUTH",
                "BL AUTH",
                "STAMPING BILL OF LADING",
                "ỦY QUYỀN PHÁT HÀNH VẬN ĐƠN",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "LOA",
        {
            "primary_keywords": [
                "LETTER OF APPOINTMENT",
                "LETTER APPOINTMENT",
                "AGENCY APPOINTMENT",
                "APPOINTMENT OF AGENT",
                "APPOINTMENT OF PORT AGENT",
                "THƯ CHỈ ĐỊNH ĐẠI LÝ",
                "CHỈ ĐỊNH ĐẠI LÝ",
                "GIẤY ỦY QUYỀN ĐẠI LÝ",
                "ỦY QUYỀN ĐẠI LÝ",
            ],
            "secondary_keywords": [
                "PORT AGENT APPOINTMENT",
                "APPOINTING PORT AGENT",
                "HEREBY APPOINT",
            ],
            "exclude_keywords": [
                "LETTER OF AUTHORIZATION",
                "ỦY QUYỀN ĐÓNG DẤU",
                "AUTHORIZATION TO SIGN",
                "AUTHORIZATION TO STAMP",
            ],
        },
    ),
    (
        "NOA",
        {
            "primary_keywords": [
                "NOTICE OF ARRIVAL",
                "ARRIVAL NOTICE",
                "GIẤY BÁO TÀU ĐẾN",
                "PRE-ARRIVAL NOTIFICATION",
                "THÔNG BÁO TÀU ĐẾN CẢNG",
                "THÔNG BÁO TÀU ĐẾN",
                "1ST NOTICE",
                "2ND NOTICE",
                "3RD NOTICE",
                "FINAL NOTICE OF ARRIVAL",
            ],
            "secondary_keywords": [
                "PRE-ARRIVAL NOTICE",
                "LẦN THỨ 1 / 1ST NOTICE",
                "WOULD LIKE TO NOTIFY",
            ],
            "exclude_keywords": [
                "MỚN NƯỚC DỰ KIẾN",
                "ESTIMATED ARRIVAL DRAFT",
                "ARRIVAL DRAFT FORM",
            ],
        },
    ),
    (
        "SI",
        {
            "primary_keywords": [
                "SHIPPING INSTRUCTIONS",
                "SHIPPING INSTRUCTION",
                "CHỈ THỊ GIAO HÀNG",
                "HƯỚNG DẪN LẬP VẬN ĐƠN",
            ],
            "secondary_keywords": [
                "BILL OF LADING TYPE",
                "SHIPPING MARK",
                "DESCRIPTION OF GOODS",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "CARGO_MANIFEST",
        {
            "primary_keywords": [
                "CARGO MANIFEST",
                "BẢN LƯỢC KHAI HÀNG HÓA",
                "LƯỢC KHAI HÀNG HÓA",
                "BẢN KHAI HÀNG HÓA",
                "FREIGHT MANIFEST",
                "INWARD MANIFEST",
                "OUTWARD MANIFEST",
            ],
            "secondary_keywords": [
                "MANIFEST SUMMARY",
                "TOTAL B/L",
            ],
            "exclude_keywords": [
                "REPORT OF PORT/AIRPORT CLEARANCE",
                "SURAT PERSETUJUAN BERLAYAR",
                "PORT CLEARANCE",
                "AS PER MANIFEST",
                "SESUAI MANIFEST",
            ],
        },
    ),
    (
        "BILL_OF_LADING",
        {
            "primary_keywords": [
                "BILL OF LADING",
                "OCEAN BILL",
                "NON-NEGOTIABLE BILL",
                "NN B/L",
                "NN BIL",
                "VẬN ĐƠN ĐƯỜNG BIỂN",
                "VẬN ĐƠN",
            ],
            "secondary_keywords": [
                "CONGENBILL",
                "SHIPPED ON BOARD",
                "CLEAN ON BOARD",
                "B/L NO",
            ],
            "exclude_keywords": [
                "SHIPPING INSTRUCTION",
                "HƯỚNG DẪN LẬP VẬN ĐƠN",
                "LETTER OF AUTHORIZATION",
                "ỦY QUYỀN ĐÓNG DẤU",
                "AUTHORIZATION TO SIGN",
            ],
        },
    ),
    (
        "PHYTOSANITARY",
        {
            "primary_keywords": [
                "PHYTOSANITARY CERTIFICATE",
                "PHYTOSANITARY",
                "GIẤY CHỨNG NHẬN KIỂM DỊCH THỰC VẬT",
                "KIỂM DỊCH THỰC VẬT",
                "PLANT QUARANTINE",
            ],
            "secondary_keywords": [
                "PLANT PROTECTION",
                "IPPC",
            ],
            "exclude_keywords": [
                "XIN VỊ TRÍ NEO",
                "CÔNG VĂN XIN NEO",
                "CHỈ ĐỊNH VỊ TRÍ NEO",
            ],
        },
    ),
    (
        "VETERINARY_CERT",
        {
            "primary_keywords": [
                "VETERINARY HEALTH CERTIFICATE",
                "VETERINARY CERTIFICATE",
                "ANIMAL HEALTH CERTIFICATE",
                "KIỂM DỊCH ĐỘNG VẬT",
                "SẢN PHẨM ĐỘNG VẬT",
                "ANIMAL QUARANTINE",
            ],
            "secondary_keywords": [
                "VETERINARY",
                "ANIMAL ORIGIN",
                "CHỨNG NHẬN KIỂM DỊCH ĐỘNG VẬT",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "STOWAGE_PLAN",
        {
            "primary_keywords": [
                "STOWAGE PLAN",
                "CARGO PLAN",
                "HOLD PLAN",
                "BAY PLAN",
                "HATCH PLAN",
                "HATCH COVER",
                "SƠ ĐỒ XẾP HÀNG",
                "SƠ ĐỒ HẦM HÀNG",
                "SƠ ĐỒ HÀNG HÓA",
            ],
            "secondary_keywords": [
                "HOLD NO",
                "W.B.T.F",
                "DECK ABOVE HATCH",
                "HOLD BELOW HATCH",
                "40' BAYS",
                "20' BAYS",
                "HOLD NO : 01",
                "HOLD NO : 02",
                "HOLD NO: 01",
                "HOLD NO: 02",
                "HOLD NO. 1",
                "HOLD NO. 2",
                "BAY 22",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "MATES_RECEIPT",
        {
            "primary_keywords": [
                "MATE'S RECEIPT",
                "MATES RECEIPT",
                "BIÊN LAI THUYỀN PHÓ",
            ],
            "secondary_keywords": [
                "CHIEF OFFICER RECEIPT",
                "MATE RECEIPT",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "ANCHORAGE_REQ",
        {
            "primary_keywords": [
                "CÔNG VĂN XIN NEO",
                "CV XIN NEO",
                "XIN VỊ TRÍ NEO",
                "CHỈ ĐỊNH VỊ TRÍ NEO",
                "XIN NEO ĐẬU",
                "ANCHORAGE APPLICATION",
                "PERMISSION TO ANCHOR",
                "ĐỀ NGHỊ NEO TÀU",
                "XIN PHÉP NEO ĐẬU",
                "ANCHORAGE REQUEST",
                "CHO PHÉP TÀU NEO",
            ],
            "secondary_keywords": [
                "PHÒNG QUẢN LÝ VÙNG NEO",
                "KHU NEO VŨNG TÀU",
                "VỊ TRÍ NEO",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "BERTH_PILOT_TUG_REQ",
        {
            "primary_keywords": [
                "YÊU CẦU CẦU BẾN",
                "YÊU CẦU TÀU BẾN",
                "PILOTAGE ORDER",
                "PILOTAGE & TUGBOAT",
                "TUGBOAT SERVICE ORDER",
                "PILOTAGE SERVICE ORDER",
                "PHIẾU YÊU CẦU CUNG CẤP DỊCH VỤ",
                "INWARD PILOTAGE",
                "PILOTAGE REQUEST",
                "ORDER HOA TIÊU",
                "PHIẾU ĐẶT HOA TIÊU",
                "YÊU CẦU HOA TIÊU",
                "TUGBOAT ORDER",
                "BERTH APPLICATION",
                "BERTH REQUEST",
                "ĐĂNG KÝ CẦU BẾN",
            ],
            "secondary_keywords": [
                "BỐ TRÍ HOA TIÊU",
                "XÍ NGHIỆP HOA TIÊU",
                "TÀU LAI PHỤC VỤ",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "VOYAGE_MEMO",
        {
            "primary_keywords": [
                "VOYAGE MEMO",
                "VOYAGE MEMORANDUM",
                "THÔNG TIN HÀNH TRÌNH",
                "LAST 10 PORTS",
                "LAST TEN PORTS",
            ],
            "secondary_keywords": [
                "SECURITY LEVEL",
                "SERCURITY LEVEL",
                "PORT OF CALL LIST",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "LAST_PORT_CLEARANCE",
        {
            "primary_keywords": [
                "LAST PORT CLEARANCE",
                "PORT CLEARANCE",
                "REPORT OF PORT/AIRPORT CLEARANCE",
                "PORT/AIRPORT CLEARANCE",
                "LAPORAN PELEPASAN PELABUHAN",
                "SURAT PERSETUJUAN BERLAYAR",
                "GIẤY PHÉP RỜI CẢNG CUỐI",
                "GIẤY PHÉP RỜI CẢNG",
            ],
            "secondary_keywords": [
                "SYAHBANDAR",
                "HARBOUR MASTER",
                "CUSTOMS NO.10",
                "KASTAM NO.10",
                "TO SAIL BEFORE",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "GENERAL_DECL",
        {
            "primary_keywords": [
                "GENERAL DECLARATION",
                "IMO FAL FORM 1",
                "BẢN KHAI CHUNG",
                "BAN KHAI CHUNG DEN",
            ],
            "secondary_keywords": [
                "MẪU SỐ 42",
                "FAL FORM 1",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "VN_DECLARATION",
        {
            "primary_keywords": [
                "VIETNAM - DECLARATION FORM",
                "VIETNAM DECLARATION",
                "DECLARATION FORM",
                "TỜ KHAI CẢNG VIỆT NAM",
                "TỜ KHAI VIỆT NAM",
                "TỜ KHAI THỦ TỤC",
                "TỜ KHAI CẢNG VỤ",
            ],
            "secondary_keywords": [
                "KHAI BÁO CẢNG VIỆT NAM",
                "VN DECLARATION",
            ],
            "exclude_keywords": [
                "GENERAL DECLARATION",
                "BẢN KHAI CHUNG",
                "SHIP'S STORES DECLARATION",
                "BẢN KHAI DỰ TRỮ",
            ],
        },
    ),
    (
        "CREW_DOCS",
        {
            "primary_keywords": [
                "CREW LIST",
                "IMO FAL FORM 5",
                "DANH SÁCH THUYỀN VIÊN",
                "BẢN KHAI THUYỀN VIÊN",
                "CREW DOCUMENTS",
                "CREW CERTIFICATES",
                "CREW LICENSES",
                "CREW LICENSE",
                "CERTIFICATE OF COMPETENCY",
                "CERTIFICATE OF ENDORSEMENT",
                "COE/COC",
                "COC/COE",
                "GOC/GMDSS",
                "GMDSS",
                "WATCHKEEPING",
                "SECURITY AWARENESS",
                "CHỨNG CHỈ THUYỀN VIÊN",
                "HỘ CHIẾU THUYỀN VIÊN",
                "CHỨNG CHỈ CHUYÊN MÔN THUYỀN VIÊN",
                "PASSPORT",
                "COC",
                "COE",
                "GOC",
                "SSO",
            ],
            "secondary_keywords": [
                "SEAMAN BOOK",
                "SEAFARER",
                "RANK OR RATING",
                "NATURE OF IDENTITY DOCUMENT",
            ],
            "exclude_keywords": [
                "GIẤY BÁO TÀU ĐẾN",
                "ARRIVAL NOTICE",
                "NOTICE OF ARRIVAL",
                "REPORT OF PORT/AIRPORT CLEARANCE",
                "SURAT PERSETUJUAN BERLAYAR",
            ],
        },
    ),
    (
        "LIST_OF_CERTS",
        {
            "primary_keywords": [
                "LIST OF CERTIFICATES",
                "LIST OF SHIP'S CERTIFICATES",
                "LIST OF SHIPS CERTIFICATES",
                "CERTIFICATE LIST",
                "PRE ARRIVAL DOCS",
                "PRE-ARRIVAL DOCS",
                "DANH SÁCH GIẤY CHỨNG NHẬN",
                "TỔNG HỢP GIẤY CHỨNG NHẬN",
            ],
            "secondary_keywords": [
                "AUTHORITY/RO ISSUED",
                "CERTIFICATES | ISSUED",
                "ISSUED | EXPIRY",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "SHIPS_CERTS",
        {
            "primary_keywords": [
                "SHIP'S CERTIFICATES",
                "SHIPS CERTIFICATES",
                "CERTIFICATE OF REGISTRY",
                "CLASSIFICATION CERTIFICATE",
                "SAFETY MANAGEMENT CERTIFICATE",
                "TONNAGE CERTIFICATE",
                "LOAD LINE CERTIFICATE",
                "GIẤY CHỨNG NHẬN CỦA TÀU",
            ],
            "secondary_keywords": [
                "STATUTORY CERTIFICATE",
                "I.O.P.P CERTIFICATE",
                "MINIMUM SAFE MANNING",
            ],
            "exclude_keywords": [
                "LIST OF SHIP'S CERTIFICATES",
                "LIST OF SHIPS CERTIFICATES",
                "LIST OF CERTIFICATES",
                "DANH SÁCH GIẤY CHỨNG NHẬN",
            ],
        },
    ),
    (
        "ARRIVAL_DRAFT",
        {
            "primary_keywords": [
                "ESTIMATED ARRIVAL DRAFT",
                "ARRIVAL DRAFT",
                "MỚN NƯỚC DỰ KIẾN",
                "MỚN NƯỚC KHI TÀU ĐẾN",
            ],
            "secondary_keywords": [
                "ARRIVAL DRAFT FORM",
                "ESTIMATED ARRIVAL DRAFT FORM",
            ],
            "exclude_keywords": [],
        },
    ),
    (
        "ROB",
        {
            "primary_keywords": [
                "REMAINING ON BOARD",
                "IMO SHIP'S STORES DECLARATION",
                "SHIP'S STORES DECLARATION",
                "IMO FAL FORM 3",
                "BẢN KHAI DỰ TRỮ CỦA TÀU",
                "BẢN KHAI DỰ TRỮ",
                "DANH MỤC DỰ TRỮ TRÊN TÀU",
                "STORES ON BOARD",
                "BUNKER ROB",
                "FO/DO/FW",
                "ROB (FO/DO/FW)",
                "NHIÊN LIỆU CÒN LẠI",
                "DẦU VÀ NƯỚC NGỌT CÒN LẠI",
            ],
            "secondary_keywords": [
                "SHIP'S STORES",
                "MẪU SỐ 50",
                "BUNKER ON ARRIVAL",
                "ROB",
            ],
            "exclude_keywords": [],
        },
    ),
]

# Tương thích ngược với các module cũ tham chiếu ANCHOR_KEYWORDS_PRIMARY
ANCHOR_KEYWORDS_PRIMARY: List[Tuple[str, List[str]]] = [
    (dt, list(cfg["primary_keywords"])) for dt, cfg in DEFAULT_KEYWORD_RULES_LIST
]

DEFAULT_KEYWORD_RULES: Dict[str, Dict[str, List[str]]] = {
    dt: {
        "primary_keywords": list(cfg["primary_keywords"]),
        "secondary_keywords": list(cfg["secondary_keywords"]),
        "exclude_keywords": list(cfg["exclude_keywords"]),
    }
    for dt, cfg in DEFAULT_KEYWORD_RULES_LIST
}

_RULE_ORDER_INDEX: Dict[str, int] = {dt: idx for idx, (dt, _) in enumerate(DEFAULT_KEYWORD_RULES_LIST)}

# Cache động cho keyword_rules nạp từ SQLite (tự động cập nhật ngay khi Admin sửa trên UI)
_KW_CACHE_LOCK = threading.Lock()
_KW_CACHE: Dict[str, Any] = {"version": None, "rules": None}


def get_default_keyword_rules() -> Dict[str, Dict[str, List[str]]]:
    """Trả về bản sao sạch của bộ từ khóa mặc định 21 loại chứng từ."""
    return {
        dt: {
            "primary_keywords": list(cfg["primary_keywords"]),
            "secondary_keywords": list(cfg["secondary_keywords"]),
            "exclude_keywords": list(cfg["exclude_keywords"]),
        }
        for dt, cfg in DEFAULT_KEYWORD_RULES.items()
    }


def invalidate_keyword_rules_cache() -> None:
    """Xóa cache bộ từ khóa trong RAM để Parser nhận quy tắc mới ngay lập tức (không cần restart)."""
    with _KW_CACHE_LOCK:
        _KW_CACHE["version"] = None
        _KW_CACHE["rules"] = None


def _get_active_keyword_rules(
    db_path: Optional[str] = None,
    override_rules: Optional[Dict[str, Dict[str, List[str]]]] = None,
) -> Dict[str, Dict[str, List[str]]]:
    """Đọc bộ từ khóa đang hiệu lực (ưu tiên override -> SQLite keyword_rules -> mặc định)."""
    if override_rules is not None:
        return override_rules

    target_db = db_path or DEFAULT_DB_PATH
    if not target_db or not os.path.exists(target_db):
        return get_default_keyword_rules()

    try:
        conn = sqlite3.connect(target_db, timeout=3.0)
        conn.row_factory = sqlite3.Row
        cur = conn.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='keyword_rules'")
        if not cur.fetchone():
            conn.close()
            return get_default_keyword_rules()

        cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='document_types'")
        has_doc_types_table = bool(cur.fetchone())

        cur.execute("SELECT COUNT(*) AS cnt, COALESCE(MAX(updated_at), '') AS max_u FROM keyword_rules")
        meta = cur.fetchone()
        dt_cnt, dt_max_u = 0, ""
        if has_doc_types_table:
            cur.execute("SELECT COUNT(*) AS cnt, COALESCE(MAX(updated_at), '') AS max_u FROM document_types WHERE is_active = 1")
            dt_meta = cur.fetchone()
            dt_cnt, dt_max_u = int(dt_meta["cnt"]), str(dt_meta["max_u"])

        ver_key = (target_db, int(meta["cnt"]), str(meta["max_u"]), dt_cnt, dt_max_u)

        with _KW_CACHE_LOCK:
            if _KW_CACHE["version"] == ver_key and _KW_CACHE["rules"] is not None:
                cached = _KW_CACHE["rules"]
                conn.close()
                return cached

        active_doc_codes: Optional[List[str]] = None
        if has_doc_types_table:
            cur.execute("SELECT code FROM document_types WHERE is_active = 1 ORDER BY sort_order ASC, code ASC")
            active_doc_codes = [str(r["code"]).strip().upper() for r in cur.fetchall() if str(r["code"]).strip()]

        cur.execute("SELECT doc_type, primary_keywords, secondary_keywords, exclude_keywords FROM keyword_rules")
        rows = cur.fetchall()
        conn.close()

        kr_map: Dict[str, Dict[str, List[str]]] = {}
        for r in rows:
            dt = str(r["doc_type"]).strip().upper()
            try:
                p_kw = [str(x).strip() for x in json.loads(r["primary_keywords"] or "[]") if str(x).strip()]
                s_kw = [str(x).strip() for x in json.loads(r["secondary_keywords"] or "[]") if str(x).strip()]
                e_kw = [str(x).strip() for x in json.loads(r["exclude_keywords"] or "[]") if str(x).strip()]
            except Exception:
                continue
            kr_map[dt] = {
                "primary_keywords": p_kw,
                "secondary_keywords": s_kw,
                "exclude_keywords": e_kw,
            }

        defaults = get_default_keyword_rules()
        if active_doc_codes is not None and len(active_doc_codes) > 0:
            merged: Dict[str, Dict[str, List[str]]] = {}
            for code in active_doc_codes:
                if code in kr_map:
                    merged[code] = kr_map[code]
                elif code in defaults:
                    merged[code] = defaults[code]
                else:
                    merged[code] = {"primary_keywords": [], "secondary_keywords": [], "exclude_keywords": []}
        else:
            merged = dict(defaults)
            merged.update(kr_map)

        with _KW_CACHE_LOCK:
            _KW_CACHE["version"] = ver_key
            _KW_CACHE["rules"] = merged
        return merged
    except Exception:
        return get_default_keyword_rules()


# Từ khóa Vùng 2 (Tên file gốc) — dùng regex an toàn theo ranh giới từ
FILENAME_FALLBACK_PATTERNS: List[Tuple[str, str]] = [
    ("LOA_BL_AUTH", r"(?:LOA[\s_\-]*BL[\s_\-]*AUTH|LETTER[\s_\-]*(?:OF[\s_\-]*)?AUTHORIZ\w*|AUTHORIZATION[\s_\-]*TO[\s_\-]*(?:SIGN|STAMP)|UY[\s_\-]*QUYEN[\s_\-]*(?:DONG[\s_\-]*DAU|KY[\s_\-]*B[_\-]?L|KY[\s_\-]*VAN[\s_\-]*DON)|BL[\s_\-]*AUTH)"),
    ("LOA", r"(?:LETTER[\s_\-]*(?:OF[\s_\-]*)?APPOINTMENT|AGENCY[\s_\-]*APPOINTMENT|CHI[\s_\-]*DINH[\s_\-]*DAI[\s_\-]*LY|UY[\s_\-]*QUYEN[\s_\-]*DAI[\s_\-]*LY|(?:^|[^A-Z0-9])LOA(?:$|[^A-Z0-9]))"),
    ("NOA", r"(?:NOTICE[\s_\-]*OF[\s_\-]*ARRIVAL|ARRIVAL[\s_\-]*NOTICE|GIAY[\s_\-]*BAO[\s_\-]*TAU[\s_\-]*DEN|THONG[\s_\-]*BAO[\s_\-]*TAU[\s_\-]*DEN|(?:^|[^A-Z0-9])NOA(?:$|[^A-Z0-9]))"),
    ("SI", r"(?:SHIPPING[\s_\-]*INSTRUCTIONS?|(?:^|[^A-Z0-9])SI(?:$|[^A-Z0-9]))"),
    ("CARGO_MANIFEST", r"(?:CARGO[\s_\-]*MANIFEST|LUOC[\s_\-]*KHAI|(?:^|[^A-Z0-9])MANIFEST(?:$|[^A-Z0-9]))"),
    ("BILL_OF_LADING", r"(?:BILL[\s_\-]*OF[\s_\-]*LADING|OCEAN[\s_\-]*BILL|NN[\s_\-]*B[I\/_\-]?L|VAN[\s_\-]*DON|(?:^|[^A-Z0-9])B[_\-]?L(?:$|[^A-Z0-9]))"),
    ("PHYTOSANITARY", r"(?:PHYTOSANITARY|KIEM[\s_\-]*DICH[\s_\-]*THUC[\s_\-]*VAT|(?:^|[^A-Z0-9])PHI?TO(?:$|[^A-Z0-9]))"),
    ("VETERINARY_CERT", r"(?:VETERINARY|ANIMAL[\s_\-]*(?:HEALTH|QUARANTINE)|KIEM[\s_\-]*DICH[\s_\-]*DONG[\s_\-]*VAT|DONG[\s_\-]*VAT)"),
    ("STOWAGE_PLAN", r"(?:STOWAGE[\s_\-]*PLAN|CARGO[\s_\-]*PLAN|HOLD[\s_\-]*PLAN|BAY[\s_\-]*PLAN|HATCH[\s_\-]*(?:PLAN|COVER)|SO[\s_\-]*DO[\s_\-]*(?:XEP|HAM)[\s_\-]*HANG|(?:^|[^A-Z0-9])STOWAGE(?:$|[^A-Z0-9]))"),
    ("MATES_RECEIPT", r"(?:MATE'?S?[\s_\-]*RECEIPT|BIEN[\s_\-]*LAI[\s_\-]*THUYEN[\s_\-]*PHO)"),
    ("ANCHORAGE_REQ", r"(?:ANCHORAGE[\s_\-]*(?:REQ|REQUEST|APP|APPLICATION)|CV[\s_\-]*XIN[\s_\-]*NEO|XIN[\s_\-]*(?:VI[\s_\-]*TRI[\s_\-]*)?NEO|CONG[\s_\-]*VAN[\s_\-]*NEO|DE[\s_\-]*NGHI[\s_\-]*NEO)"),
    ("BERTH_PILOT_TUG_REQ", r"(?:YEU[\s_\-]*CAU[\s_\-]*(?:CAU|TAU)[\s_\-]*BEN|BERTH[\s_\-]*(?:PILOT|TUG|APP|REQ)\w*|PILOTAGE[\s_\-]*(?:ORDER|REQUEST)|INWARD[\s_\-]*PILOTAGE|ORDER[\s_\-]*HOA[\s_\-]*TIEU|PHIEU[\s_\-]*DAT[\s_\-]*HOA[\s_\-]*TIEU|TUGBOAT[\s_\-]*ORDER)"),
    ("VOYAGE_MEMO", r"(?:VOYAGE[\s_\-]*MEMO|HANH[\s_\-]*TRINH)"),
    ("LAST_PORT_CLEARANCE", r"(?:(?:LAST[\s_\-]*)?PORT[\s_\-]*CLEARANCE|ROI[\s_\-]*CANG)"),
    ("GENERAL_DECL", r"(?:GENERAL[\s_\-]*DECL(?:ARATION)?|IMO[\s_\-]*FAL[\s_\-]*FORM[\s_\-]*1|BAN[\s_\-]*KHAI[\s_\-]*CHUNG)"),
    ("VN_DECLARATION", r"(?:VIETNAM[\s_\-]*DECLARATION|DECLARATION[\s_\-]*FORM|TO[\s_\-]*KHAI)"),
    ("CREW_DOCS", r"(?:CREW[\s_\-]*(?:LIST|DOCS|DOCUMENTS?|CERT(?:IFICATE)?S?|LICENSES?)|PASSPORT|GMDSS|WATCHKEEPING|SECURITY[\s_\-]*AWARENESS|COC[\s_\-]*COE|COE[\s_\-]*COC|(?:^|[^A-Z0-9])(?:COE|COC|GOC|SSO)(?:$|[^A-Z0-9]))"),
    ("LIST_OF_CERTS", r"(?:LIST[\s_\-]*(?:OF[\s_\-]*)?CERT(?:IFICATE)?S?|CERT(?:IFICATE)?[\s_\-]*LIST|PRE[\s_\-]*ARRIVAL[\s_\-]*DOCS)"),
    ("SHIPS_CERTS", r"(?:SHIP'?S?[\s_\-]*CERT(?:IFICATE)?S?|REGISTRY[\s_\-]*CERT|SAFETY[\s_\-]*MANAGEMENT|TONNAGE|LOAD[\s_\-]*LINE)"),
    ("ARRIVAL_DRAFT", r"(?:(?:ESTIMATED[\s_\-]*)?ARRIVAL[\s_\-]*DRAFT|MON[\s_\-]*NUOC)"),
    ("ROB", r"(?:REMAINING[\s_\-]*ON[\s_\-]*BOARD|STORES[\s_\-]*DECLARATION|BUNKER[\s_\-]*ROB|FO[\s_\-]*DO[\s_\-]*FW|(?:^|[^A-Z0-9])ROB(?:$|[^A-Z0-9]))"),
]

# Mục liệt kê hồ sơ đính kèm / ghi chú biên soạn ở cuối trang 1 -> cắt bỏ khỏi Vùng 3 để không phân loại nhầm
_ATTACHMENT_SECTION_CUTOFF_RE = re.compile(
    r"(?:GHI\s+CHU\s+BIEN\s+SOAN|KHONG\s+DUA\s+VAO\s+BAN|"
    r"TINH\s+TRANG\s+HO\s+SO|HO\s+SO\s+DINH\s+KEM|DANH\s+MUC\s+HO\s+SO|"
    r"CHUNG\s+TU\s+DINH\s+KEM|CHUNG\s+TU\s+BO\s+SUNG|DANG\s+BO\s+SUNG|"
    r"PRE[\s\-]+ARRIVAL\s+(?:LIST|CHECKLIST)|DOCUMENT\s+CHECKLIST|"
    r"PENDING\s+DOCUMENTS?|ATTACHMENTS?\s*:|ENCLOSURES?\s*:)",
    re.IGNORECASE,
)

# Danh sách đen từ rác / địa danh / chức danh / thông số KHÔNG BAO GIỜ là tên tàu
_VESSEL_BLACKLIST = {
    "PILOT",
    "PILOT STATION",
    "VUNG TAU",
    "VUNG TAU PILOT",
    "VUNG TAU PILOT STATION",
    "MUI VUNG TAU",
    "LAI",
    "TUG",
    "TUGBOAT",
    "TUGS",
    "HOA TIEU",
    "STATION",
    "PILOTAGE",
    "BUOY",
    "ANCHORAGE",
    "HANG ROI",
    "HANG THIET BI",
    "HANG DONG BAO",
    "THIET BI",
    "DONG BAO",
    "DEN CANG",
    "CAP CANG",
    "VUA ROI",
    "DU KIEN",
    "CHU TAU",
    "DAI LY",
    "HIEN TRUONG",
    "PARTICULARS",
    "CERTIFICATE",
    "CERTIFICATES",
    "ARRIVAL",
    "NAME",
    "TYPE",
    "OWNER",
    "OWNERS",
    "AGENT",
    "AGENCY",
    "MASTER",
    "FLAG",
    "IMO",
    "IMO NO",
    "IMO NUMBER",
    "MMSI",
    "CALL SIGN",
    "HO HIEU",
    "SO IMO",
    "QUOC TICH",
    "NATIONALITY",
    "LOAI TAU",
    "LOAI HANG",
    "VOYAGE",
    "VOYAGE NO",
    "PORT",
    "BERTH",
    "CARGO",
    "SHIP",
    "VESSEL",
    "INFORMATION",
    "DETAILS",
    "BIEN",
    "DEN",
    "ROI",
    "CAP",
    "NIL",
    "NONE",
    "N A",
    "NA",
    "TBD",
    "TBN",
    "UNKNOWN",
    "DRAFT",
    "CLEARANCE",
    "DECLARATION",
    "BULK CARRIER",
    "EQUIPMENT CARGO",
    "BAGGED CARGO",
    "BULK CLINKER",
    "CLINKER",
    "RICE",
    "COAL",
    "LIMESTONE",
    "WOODCHIPS",
    "SOYBEAN",
    "STEEL",
    "CEMENT",
    "WHEAT",
    "CORN",
    "FO",
    "DO",
    "FW",
    "IFO",
    "MGO",
    "VLSFO",
    "HFO",
    "FUEL OIL",
    "DIESEL OIL",
    "FRESH WATER",
    "TONS",
    "TONNES",
    "MTS",
    "KHO",
    "DUOI DAY",
    "NEO",
    "PESAWAT",
    "PESAWAT UDARA",
    "PESAWAT UDARA/ KAPAL",
    "PESAWAT UDARA / KAPAL",
    "UDARA",
    "KAPAL",
    "NAMA KAPAL",
    "NAMA PESAWAT",
    "AIRCRAFT",
    "AIRCRAFT/SHIP",
    "AIRCRAFT / SHIP",
}

_VESSEL_FORBIDDEN_PHRASES = (
    "PILOT STATION",
    "VUNG TAU",
    "TUGBOAT",
    "BULK CARRIER",
    "EQUIPMENT CARGO",
    "BAGGED CARGO",
    "HANG ROI",
    "HANG THIET BI",
    "HANG DONG BAO",
    "DEN CANG",
    "HOA TIEU",
    "IMO NUMBER",
    "CALL SIGN",
    "NAME AND TYPE",
    "NAME AND DESCRIPTION",
    "PLEASE SPECIFY",
    "AIRCRAFT",
    "PESAWAT",
    "PESAWAT UDARA",
    "NAMA KAPAL",
    "JKAPAL",
)

_NON_VESSEL_FIRST_WORDS = {
    "OF",
    "THE",
    "AND",
    "FOR",
    "WITH",
    "ON",
    "AT",
    "IN",
    "TO",
    "FROM",
    "IS",
    "ARE",
    "WAS",
    "BE",
    "NO",
    "NOT",
    "NIL",
    "NONE",
    "TBD",
    "TBN",
    "DEN",
    "ROI",
    "CAP",
    "VAO",
    "RA",
    "DU",
    "KIEN",
    "VUA",
    "CUA",
    "TREN",
    "TRONG",
    "NGOAI",
    "TA",
    "CHO",
    "VE",
    "TAI",
    "NAY",
    "DO",
    "LA",
    "CO",
    "VA",
    "BIEN",
    "HANG",
    "DONG",
    "THIET",
    "BAO",
    "PHUC",
    "VU",
    "CHUNG",
    "MOI",
    "CU",
    "SE",
    "DANG",
    "DA",
    "CHUA",
    "KHONG",
    "KHI",
    "SAU",
    "TRUOC",
    "THEO",
    "QUY",
    "DINH",
    "O",
    "DUOI",
    "DAY",
    "PILOT",
    "PILOTAGE",
    "STATION",
    "TUG",
    "LAI",
    "PORT",
    "BERTH",
    "FLAG",
    "IMO",
    "MMSI",
    "OWNER",
    "OWNERS",
    "AGENT",
    "AGENCY",
    "MASTER",
    "CARGO",
    "VOYAGE",
    "TYPE",
    "NAME",
    "ARRIVAL",
    "LOA",
    "BEAM",
    "FO",
    "FW",
    "IFO",
    "MGO",
    "VLSFO",
    "HFO",
    "CLINKER",
    "COAL",
    "RICE",
    "TONS",
    "TONNES",
    "MTS",
    "KHO",
    "NEO",
    "SHIP",
    "VESSEL",
    "SHIP",
    "VESSEL",
    "PESAWAT",
    "UDARA",
    "KAPAL",
    "JKAPAL",
    "NAMA",
}

# Tên tàu ngắn trùng từ tiếng Anh thông dụng: tầng dự phòng Case 3 bắt buộc phải khớp CHỮ IN HOA nguyên từ
_AMBIGUOUS_SINGLE_WORD_VESSELS = {
    "ONE",
    "TWO",
    "THREE",
    "FOUR",
    "FIVE",
    "SIX",
    "SEVEN",
    "EIGHT",
    "NINE",
    "TEN",
    "SUN",
    "SEA",
    "STAR",
    "SKY",
    "AIR",
    "NEW",
    "TOP",
    "PRO",
    "MAX",
    "ACE",
    "GOLD",
    "BLUE",
    "RED",
    "GREEN",
    "KING",
    "LION",
    "HOPE",
    "BEST",
    "GOOD",
    "FIRST",
    "OCEAN",
    "PEARL",
    "FAITH",
    "GRACE",
    "LIGHT",
    "GLORY",
    "PRIDE",
}


def sanitize_token(text: str) -> str:
    """Chuẩn hóa chuỗi để đặt tên file/thư mục chuẩn an toàn."""
    if not text:
        return "UNKNOWN"
    cleaned = re.sub(r"[^\w\-]", "_", text.strip())
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    return cleaned.upper() if cleaned else "UNKNOWN"


def build_standardized_filename(doc_type: str, vessel_name: str, seq_num: int = 1, ext: str = ".pdf") -> str:
    """
    Quy tắc đặt tên file chuẩn rút gọn:
    - File đầu tiên (seq_num == 1): [{LOAI_GIAY_TO}]_{Ten_Tau}.{ext}
    - File thứ 2 trở đi cùng loại & cùng định dạng (seq_num >= 2): [{LOAI_GIAY_TO}]_{Ten_Tau}_({seq_num}).{ext}
    """
    clean_ext = ext if ext.startswith(".") else f".{ext}"
    clean_vessel = sanitize_token(vessel_name)
    clean_type = sanitize_token(doc_type)
    if seq_num <= 1:
        return f"[{clean_type}]_{clean_vessel}{clean_ext.lower()}"
    return f"[{clean_type}]_{clean_vessel}_({seq_num}){clean_ext.lower()}"


def _strip_accents_raw(text: str) -> str:
    """Khử dấu tiếng Việt (kể cả Đ/đ) nhưng GIỮ NGUYÊN kiểu chữ hoa/thường và khoảng trắng."""
    if not text:
        return ""
    text = text.replace("Đ", "D").replace("đ", "d")
    normalized = unicodedata.normalize("NFD", text)
    return "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")


def strip_accents(text: str) -> str:
    """Khử dấu tiếng Việt (kể cả Đ/đ) và chuyển in hoa, gom khoảng trắng."""
    if not text:
        return ""
    without_accents = _strip_accents_raw(text)
    return re.sub(r"\s+", " ", without_accents).strip().upper()


def strip_accents_preserve_lines(text: str) -> str:
    """
    Khử dấu tiếng Việt và chuyển IN HOA nhưng GIỮ NGUYÊN xuống dòng
    và bảo toàn khoảng trống nhiều hơn 1 dấu cách giữa các cột bảng.
    """
    if not text:
        return ""
    without_accents = _strip_accents_raw(text)
    out_lines: List[str] = []
    for raw_ln in without_accents.splitlines():
        ln = raw_ln.replace("\t", "  ")
        ln = re.sub(r" {2,}", "  ", ln).strip()
        if ln:
            out_lines.append(ln.upper())
    return "\n".join(out_lines)


def _collapse_letter_spaced_line(line: str) -> str:
    """
    Khôi phục các tiêu đề PDF bị giãn chữ từng ký tự (VD: 'V O Y A G E    M E M O' -> 'VOYAGE MEMO').
    """
    if not line or len(line) < 7:
        return line
    if not re.search(r"(?:[A-Z]\s){3,}[A-Z]", line, re.IGNORECASE):
        return line
    parts = re.split(r"\s{2,}", line.strip())
    rebuilt: List[str] = []
    for part in parts:
        toks = part.split()
        if len(toks) >= 3 and all(len(t) == 1 and t.isalpha() for t in toks):
            rebuilt.append("".join(toks))
        else:
            rebuilt.append(part)
    return " ".join(rebuilt)


def normalize_extracted_text(text: str) -> str:
    """Chuẩn hóa khoảng trắng đặc biệt (\\xa0), dấu nháy Unicode (’‘), dấu gạch ngang (–—) và chữ giãn cách."""
    if not text:
        return ""
    text = text.replace("\xa0", " ").replace("\u200b", "")
    text = text.replace("\u2018", "'").replace("\u2019", "'").replace("\u02bc", "'")
    text = re.sub(r"[\xad\u2010\u2011\u2012\u2013\u2014\u2212]", "-", text)
    lines = [_collapse_letter_spaced_line(ln) for ln in text.splitlines()]
    return "\n".join(lines)


def normalize_vessel_name(name: str) -> str:
    """
    Chuẩn hóa tên tàu:
    - Khử dấu tiếng Việt, IN HOA.
    - Khử sạch mọi tiền tố có dấu chấm/gạch chéo/hai chấm:
      M/V., M/V, M.V., MV., MV, M/T., M/T, MT., MT, S/S., S/S, SS, VESSEL, SHIP, TÀU:
      (VD: 'MV. AN TRUNG 168' -> 'AN TRUNG 168', 'Tàu: M/V. AN TRUNG 168' -> 'AN TRUNG 168').
    - Xóa dấu câu dư thừa & gom khoảng trắng.
    """
    if not name:
        return ""
    norm = strip_accents(normalize_extracted_text(name))
    # Xóa trước các tiền tố dính dấu chấm/gạch chéo/hai chấm ở đầu chuỗi
    leading_punct_prefix_re = re.compile(
        r"^[\-\s:;\|]*(?:TAU\s*[:\-–]?\s*|VESSEL\s*[:\-–]?\s*|SHIP\s*[:\-–]?\s*|"
        r"M\s*[/\.]\s*V\.?\s*|M\.?\s*V\.?\s+|MV\.?\s*|"
        r"M\s*[/\.]\s*T\.?\s*|M\.?\s*T\.?\s+|MT\.?\s*|"
        r"S\s*[/\.]\s*S\.?\s*|SS\.?\s+)"
    )
    norm = re.sub(r"[^A-Z0-9\s\.\:/\-]", " ", norm)
    norm = re.sub(r"\s+", " ", norm).strip()
    while True:
        # Chỉ áp dụng leading_punct_prefix_re khi theo sau có khoảng trắng hoặc dấu chấm/hai chấm (tránh cắt tên tàu bắt đầu bằng 'MV...' hoặc 'MT...')
        m_pre = re.match(
            r"^[\-\s:;\|]*(?:TAU(?:\s*[:\-–]|\s+)|VESSEL(?:\s*[:\-–]|\s+)|SHIP(?:\s*[:\-–]|\s+)|"
            r"M\s*/\s*V(?:\.|\s+)|M\.V(?:\.|\s+)|MV(?:\.|\s+)|"
            r"M\s*/\s*T(?:\.|\s+)|M\.T(?:\.|\s+)|MT(?:\.|\s+)|"
            r"S\s*/\s*S(?:\.|\s+)|S\.S(?:\.|\s+)|SS(?:\.|\s+))",
            norm,
        )
        if not m_pre:
            break
        updated = norm[m_pre.end() :].strip()
        if not updated or updated == norm:
            break
        norm = updated

    norm = re.sub(r"[^A-Z0-9\s]", " ", norm)
    norm = re.sub(r"\s+", " ", norm).strip()
    prefix_re = re.compile(r"^(?:M\s+V|MV|M\s+T|MT|S\s+S|SS|VESSEL|SHIP|TAU)\s+")
    while True:
        updated = prefix_re.sub("", norm).strip()
        if not updated or updated == norm:
            break
        norm = updated
    return norm


def compact_vessel_norm(name: str) -> str:
    """Dạng chuẩn hóa bỏ toàn bộ khoảng trắng để so khớp bản scan (VD: 'ANTRUNG168')."""
    return re.sub(r"\s+", "", normalize_vessel_name(name))


def normalize_vessel_name_for_compare(name: str) -> str:
    """Giữ tên hàm cũ để tương thích ngược với các module khác nếu gọi tới."""
    return normalize_vessel_name(name)


def is_same_vessel(vessel_in_file: str, current_vessel: str) -> bool:
    """So khớp hai tên tàu sau khi đã chuẩn hóa (có dung sai khoảng trắng & lỗi OCR nhẹ)."""
    v1 = normalize_vessel_name(vessel_in_file)
    v2 = normalize_vessel_name(current_vessel)
    if not v1 or not v2:
        return False
    return _is_candidate_compatible_with_target(v1, v2)


def _contains_token_with_boundary(text: str, token: str) -> bool:
    """Kiểm tra từ khóa theo ranh giới không phải chữ-số."""
    escaped = re.escape(token)
    pattern = rf"(?:^|[^A-Z0-9]){escaped}(?:$|[^A-Z0-9])"
    return bool(re.search(pattern, text))


# ==================== CLOUD OCR ENGINE (PHƯƠNG ÁN 1B: 100% GOOGLE DRIVE OCR, 0 MB RAM) ====================

def _meaningful_char_count(text: str) -> int:
    """Đếm số ký tự có nghĩa (chữ/số) để nhận biết PDF scan (< 40 ký tự)."""
    if not text:
        return 0
    return len(re.findall(r"[A-Za-z0-9À-ỹ]", text))


def _slice_pdf_first_pages_bytes(file_path: str, max_pages: int = OCR_MAX_PDF_PAGES) -> bytes:
    """Cắt tối đa 2 trang đầu của file PDF scan bằng PyMuPDF để gửi OCR nhẹ & nhanh."""
    src_doc = fitz.open(file_path)
    out_doc = fitz.open()
    try:
        total = len(src_doc)
        if total == 0:
            return b""
        end_idx = min(total, max_pages) - 1
        out_doc.insert_pdf(src_doc, from_page=0, to_page=end_idx)
        return out_doc.tobytes(garbage=3, deflate=True)
    finally:
        out_doc.close()
        src_doc.close()


def _prepare_image_bytes_for_cloud_ocr(file_path: str, ext: str) -> Tuple[bytes, str]:
    """Đọc byte ảnh chụp (.jpg/.jpeg/.png) trực tiếp để gửi Google Drive OCR (0 MB RAM xử lý ảnh cục bộ)."""
    mime = "image/png" if ext == ".png" else "image/jpeg"
    with open(file_path, "rb") as f_in:
        raw = f_in.read()
    return raw, mime


def _render_pdf_page_to_jpeg(
    doc: Any,
    page_idx: int,
    dpi: int = OCR_RENDER_DPI,
    quality: int = OCR_JPEG_QUALITY,
) -> bytes:
    """Render 1 trang PDF sang ảnh JPEG nén nhẹ (~150-350 KB ở 160 DPI) và giải phóng pixmap ngay."""
    pix = None
    try:
        page = doc[page_idx]
        pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
        return pix.tobytes("jpeg", jpg_quality=quality)
    finally:
        pix = None
        gc.collect()


def _format_ocr_error_message(raw_error: str) -> str:
    """Tạo thông báo lỗi OCR cụ thể, rõ nguyên nhân để hiển thị trên thẻ file và màn hình Test Parser."""
    err = (raw_error or "").strip()
    low = err.lower()
    if not err:
        return OCR_SCAN_FALLBACK_MSG
    if (
        "unsupported action" in low
        or "drive advanced service" in low
        or "drive.files" in low
        or "drive api" in low
    ):
        return (
            f"Lỗi OCR ({err[:200]}) — Kiểm tra OCR_EXTRACT / Drive API trên Apps Script"
        )
    if "chưa được kích hoạt" in low or "chưa được cấu hình" in low:
        return "Lỗi OCR: Chưa kết nối Google Drive Bridge — Vui lòng cấu hình GDRIVE_BRIDGE_URL hoặc xác nhận thủ công"
    if "timed out" in low or "timeout" in low or "hết thời gian" in low:
        return f"Lỗi OCR: Google Drive OCR quá thời gian chờ ({OCR_REQUEST_TIMEOUT}s) — Vui lòng thử lại hoặc xác nhận thủ công"
    if "documentapp" in low or "permission" in low or "authorization" in low or "403" in low or "401" in low:
        return f"Lỗi OCR: Lỗi quyền Google Apps Script ({err[:160]}) — Vui lòng cấp quyền lại & Deploy bản mới"
    return f"Lỗi OCR: {err[:180]}"


def run_drive_ocr(
    file_path: str,
    ext: str,
    original_filename: str = "",
) -> Tuple[str, str, str]:
    """
    Phương án 1B — 100% Google Drive OCR (0 MB RAM OCR cục bộ, không dùng Tesseract):
    - Với PDF scan (< 40 ký tự điện tử): dùng PyMuPDF render tối đa 2 trang đầu ở 160 DPI sang ảnh JPEG nén
      (~150-350 KB/trang), gửi tuần tự sang action OCR_EXTRACT (timeout 25s) và giải phóng RAM ngay sau mỗi trang.
    - Với ảnh chụp (.jpg/.jpeg/.png): gửi trực tiếp sang OCR_EXTRACT (timeout 25s).
    - Nếu cầu nối OCR trả lỗi -> KHÔNG im lặng nuốt lỗi; trả thông báo lỗi cụ thể trong ocr_note.
    Trả về: (ocr_text, ocr_engine, ocr_note)
    """
    clean_fname = original_filename or os.path.basename(file_path)
    stem = os.path.splitext(clean_fname)[0] or "scan_doc"
    try:
        from gdrive_bridge_client import is_bridge_enabled, ocr_extract_via_gdrive

        if not is_bridge_enabled():
            return "", "Lỗi OCR (Chưa kết nối Drive)", _format_ocr_error_message("Google Drive Bridge chưa được kích hoạt.")

        if ext == ".pdf":
            extracted_pages: List[str] = []
            page_errors: List[str] = []
            api_ver = "drive"
            read_method = ""

            src_doc = fitz.open(file_path)
            try:
                page_count = min(len(src_doc), OCR_MAX_PDF_PAGES)
                if page_count == 0:
                    return "", "Chưa đọc được bản scan", OCR_SCAN_FALLBACK_MSG

                for p_idx in range(page_count):
                    jpg_bytes = _render_pdf_page_to_jpeg(
                        src_doc,
                        p_idx,
                        dpi=OCR_RENDER_DPI,
                        quality=OCR_JPEG_QUALITY,
                    )
                    if not jpg_bytes:
                        continue
                    page_fname = f"{stem}_p{p_idx + 1}.jpg"
                    res = ocr_extract_via_gdrive(
                        file_bytes=jpg_bytes,
                        filename=page_fname,
                        mime_type="image/jpeg",
                        timeout=OCR_REQUEST_TIMEOUT,
                    )
                    del jpg_bytes
                    gc.collect()

                    if res.get("ok"):
                        if res.get("apiVersion"):
                            api_ver = str(res["apiVersion"])
                        if res.get("readMethod"):
                            read_method = str(res["readMethod"])
                        p_txt = normalize_extracted_text(str(res.get("text") or "").strip())
                        if p_txt:
                            extracted_pages.append(p_txt)
                    else:
                        err_detail = str(res.get("error") or "Unknown OCR error").strip()
                        page_errors.append(err_detail)
                        # Nếu cầu nối thiếu OCR_EXTRACT hoặc chưa bật Drive API -> dừng ngay không gửi trang 2
                        low_e = err_detail.lower()
                        if (
                            "unsupported action" in low_e
                            or "drive advanced service" in low_e
                            or "drive api" in low_e
                            or "chưa được kích hoạt" in low_e
                        ):
                            break
            finally:
                src_doc.close()
                gc.collect()

            merged_txt = "\n".join(extracted_pages).strip()
            if _meaningful_char_count(merged_txt) >= 12:
                note_meta = f"Cloud OCR JPEG 160DPI ({api_ver}" + (f" · {read_method}" if read_method else "") + f" · {len(extracted_pages)}/{page_count} trang)"
                return merged_txt, "Google Drive OCR", note_meta

            if page_errors:
                return "", "Lỗi Google Drive OCR", _format_ocr_error_message(page_errors[0])
            return "", "Chưa đọc được bản scan", OCR_SCAN_FALLBACK_MSG

        # Ảnh chụp (.jpg / .jpeg / .png)
        payload_bytes, mime_type = _prepare_image_bytes_for_cloud_ocr(file_path, ext)
        if not payload_bytes:
            return "", "Chưa đọc được bản scan", OCR_SCAN_FALLBACK_MSG

        res = ocr_extract_via_gdrive(
            file_bytes=payload_bytes,
            filename=clean_fname,
            mime_type=mime_type,
            timeout=OCR_REQUEST_TIMEOUT,
        )
        del payload_bytes
        gc.collect()

        if res.get("ok"):
            drive_txt = normalize_extracted_text(str(res.get("text") or "").strip())
            if _meaningful_char_count(drive_txt) >= 12:
                api_ver = res.get("apiVersion") or "drive"
                read_method = res.get("readMethod") or ""
                note_meta = f"Cloud OCR ({api_ver}" + (f" · {read_method}" if read_method else "") + ")"
                return drive_txt, "Google Drive OCR", note_meta
            return "", "Chưa đọc được bản scan", OCR_SCAN_FALLBACK_MSG

        err_detail = str(res.get("error") or "").strip()
        return "", "Lỗi Google Drive OCR", _format_ocr_error_message(err_detail)
    except Exception as exc:
        return "", "Lỗi Google Drive OCR", _format_ocr_error_message(str(exc))


# Alias tương thích ngược nếu module cũ gọi run_hybrid_ocr
run_hybrid_ocr = run_drive_ocr


# ==================== TRÍCH XUẤT VĂN BẢN + BẢNG BIỂU ĐA ĐỊNH DẠNG ====================

def _extract_pdf_page_table_rows(page: Any) -> List[List[str]]:
    """
    Gom các span chữ trên trang PDF theo dòng ngang (sai lệch y0 <= 4.5pt),
    nối các span gần nhau cùng cột (dx <= 12pt) thành cùng 1 ô để giữ nguyên
    cụm nhãn song ngữ kiểu 'Tên tàu (Vessel Name)' và tách cột khi dx > 12pt.
    """
    rows_out: List[List[str]] = []
    try:
        pdict = page.get_text("dict")
        spans: List[Tuple[float, float, float, str]] = []
        for blk in pdict.get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                for sp in ln.get("spans", []):
                    txt = normalize_extracted_text((sp.get("text") or "").strip())
                    if txt:
                        bbox = sp.get("bbox", [0, 0, 0, 0])
                        spans.append((round(bbox[1], 1), round(bbox[0], 1), round(bbox[2], 1), txt))
        if not spans:
            return []

        spans.sort(key=lambda item: (item[0], item[1]))
        visual_rows: List[List[Tuple[float, float, float, str]]] = []
        for sp in spans:
            if not visual_rows or abs(sp[0] - visual_rows[-1][0][0]) > 4.5:
                visual_rows.append([sp])
            else:
                visual_rows[-1].append(sp)

        for vr in visual_rows:
            vr.sort(key=lambda item: item[1])
            cells: List[str] = []
            prev_x1: Optional[float] = None
            for _, x0, x1, txt in vr:
                if prev_x1 is None or (x0 - prev_x1) > 12.0:
                    cells.append(txt)
                    prev_x1 = x1
                else:
                    cells[-1] = f"{cells[-1]} {txt}".strip()
                    prev_x1 = max(prev_x1, x1)
            cleaned_cells = [
                _collapse_letter_spaced_line(re.sub(r"\s+", " ", c).strip())
                for c in cells
                if c.strip()
            ]
            if cleaned_cells:
                rows_out.append(cleaned_cells)
    except Exception:
        pass
    return rows_out


def _extract_pdf_page_table_lines(page: Any) -> List[str]:
    """Định dạng các dòng bảng biểu theo tọa độ thành chuỗi cặp 'ô trái: ô phải' & 'ô trái | ô phải'."""
    lines_out: List[str] = []
    for cells in _extract_pdf_page_table_rows(page):
        if len(cells) >= 2:
            lines_out.append(" | ".join(cells))
            for idx in range(len(cells) - 1):
                lines_out.append(f"{cells[idx]}: {cells[idx + 1]}")
        elif cells:
            lines_out.append(cells[0])
    return lines_out


def _extract_docx_table_rows(tables: List[Any]) -> List[List[str]]:
    """Đọc các hàng bảng trong Word thành danh sách ô sạch đã khử ô gộp trùng lặp."""
    rows_out: List[List[str]] = []
    for table in tables:
        for row in table.rows:
            row_cells: List[str] = []
            last_val = None
            for cell in row.cells:
                c_txt = normalize_extracted_text(cell.text.strip().replace("\n", " "))
                c_txt = re.sub(r"\s+", " ", c_txt).strip()
                if c_txt and c_txt != last_val:
                    row_cells.append(c_txt)
                    last_val = c_txt
            if row_cells:
                rows_out.append(row_cells)
    return rows_out


def _extract_docx_table_lines(tables: List[Any]) -> List[str]:
    """Đọc toàn bộ bảng trong Word (kể cả header tables), xuất cả cặp 'ô trái: ô phải'."""
    out_lines: List[str] = []
    for row_cells in _extract_docx_table_rows(tables):
        out_lines.append(" | ".join(row_cells))
        if len(row_cells) >= 2:
            for i in range(0, len(row_cells) - 1):
                out_lines.append(f"{row_cells[i]}: {row_cells[i + 1]}")
    return out_lines


def extract_document_parts(
    file_path: str,
    ext: str = "",
    original_filename: str = "",
    enable_ocr: bool = True,
) -> Dict[str, Any]:
    """
    Trích xuất có cấu trúc phục vụ cả Phân loại Theo Vùng lẫn Kiểm tra Tên tàu:
    - Hỗ trợ .pdf (có Hybrid OCR tự động khi < 40 ký tự có nghĩa), .docx, .xlsx, .jpg, .jpeg, .png.
    - Trả về kèm ocr_engine & ocr_note để hiển thị trong Parser Inspector.
    """
    use_ext = (ext or os.path.splitext(file_path)[1]).lower()
    page1_clean = ""
    first_page_text = ""
    full_text = ""
    raw_char_count = 0
    ocr_engine = "Text"
    ocr_note = ""
    ocr_error = ""
    used_ocr = False
    ocr_failed = False

    if use_ext == ".pdf":
        ocr_engine = "PyMuPDF Text"
        all_pages: List[str] = []
        raw_parts: List[str] = []
        try:
            doc = fitz.open(file_path)
            for idx, page in enumerate(doc):
                if idx >= 3:
                    break
                raw_txt = normalize_extracted_text(page.get_text("text") or "")
                if raw_txt.strip():
                    raw_parts.append(raw_txt.strip())
                rows = _extract_pdf_page_table_rows(page)
                tbl_lines: List[str] = []
                for cells in rows:
                    if len(cells) >= 2:
                        tbl_lines.append(" | ".join(cells))
                        for c_i in range(len(cells) - 1):
                            tbl_lines.append(f"{cells[c_i]}: {cells[c_i + 1]}")
                    elif cells:
                        tbl_lines.append(cells[0])

                combined = raw_txt
                if tbl_lines:
                    combined = (raw_txt + "\n" + "\n".join(tbl_lines)).strip()
                if idx == 0:
                    first_page_text = combined
                    if rows:
                        page1_clean = "\n".join(" | ".join(cells) for cells in rows).strip()
                    else:
                        page1_clean = raw_txt.strip()
                all_pages.append(combined)
            doc.close()
        except Exception as exc:
            print(f"[ParserEngine] Lỗi đọc PDF {file_path}: {exc}")

        full_text = "\n".join(p for p in all_pages if p).strip()
        raw_joined = "\n".join(raw_parts).strip()
        raw_char_count = _meaningful_char_count(raw_joined)

        # Kích hoạt Cloud Drive OCR (Phương án 1B) nếu PDF scan có < 40 ký tự có nghĩa
        if enable_ocr and raw_char_count < OCR_CHAR_THRESHOLD:
            ocr_txt, eng, note = run_drive_ocr(file_path, use_ext, original_filename)
            ocr_note = note
            if ocr_txt:
                used_ocr = True
                ocr_engine = eng
                merged_p1 = (raw_joined + "\n" + ocr_txt).strip() if raw_joined else ocr_txt
                page1_clean = merged_p1
                first_page_text = merged_p1
                full_text = (full_text + "\n" + ocr_txt).strip() if full_text else ocr_txt
                raw_char_count = _meaningful_char_count(merged_p1)
            else:
                ocr_failed = True
                ocr_engine = eng
                ocr_error = note or OCR_SCAN_FALLBACK_MSG

    elif use_ext in IMAGE_EXTS:
        if enable_ocr:
            ocr_txt, eng, note = run_drive_ocr(file_path, use_ext, original_filename)
            ocr_engine = eng
            ocr_note = note
            used_ocr = bool(ocr_txt)
            ocr_failed = not bool(ocr_txt)
            if ocr_failed:
                ocr_error = note or OCR_SCAN_FALLBACK_MSG
            page1_clean = ocr_txt
            first_page_text = ocr_txt
            full_text = ocr_txt
            raw_char_count = _meaningful_char_count(ocr_txt)
        else:
            ocr_engine = "OCR Disabled"

    elif use_ext == ".docx":
        ocr_engine = "Word Text"
        header_lines: List[str] = []
        para_lines: List[str] = []
        table_lines: List[str] = []
        table_raw_lines: List[str] = []
        try:
            doc = docx.Document(file_path)
            for section in doc.sections:
                for p in section.header.paragraphs:
                    txt = normalize_extracted_text(p.text.strip())
                    if txt:
                        header_lines.append(txt)
                header_lines.extend(_extract_docx_table_lines(section.header.tables))

            for p in doc.paragraphs:
                txt = normalize_extracted_text(p.text.strip())
                if txt:
                    para_lines.append(txt)

            table_rows = _extract_docx_table_rows(doc.tables)
            table_raw_lines = [" | ".join(r) for r in table_rows]
            table_lines = _extract_docx_table_lines(doc.tables)
        except Exception as exc:
            print(f"[ParserEngine] Lỗi đọc Word (.docx) {file_path}: {exc}")

        all_lines = header_lines + para_lines + table_lines
        full_text = "\n".join(all_lines).strip()
        first_page_text = "\n".join(header_lines + para_lines[:40] + table_lines[:60]).strip()
        page1_clean = "\n".join(header_lines + para_lines[:40] + table_raw_lines[:40]).strip()
        raw_char_count = _meaningful_char_count(full_text)

    elif use_ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        ocr_engine = "Excel Text"
        first_sheet_text = ""
        first_sheet_clean = ""
        all_sheets: List[str] = []
        try:
            wb = openpyxl.load_workbook(file_path, data_only=True)
            for idx, sheet_name in enumerate(wb.sheetnames):
                ws = wb[sheet_name]
                lines: List[str] = []
                clean_lines: List[str] = []
                for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                    if r_idx >= 80:
                        break
                    row_vals = [
                        normalize_extracted_text(str(cell).strip())
                        for cell in row
                        if cell is not None and str(cell).strip() != ""
                    ]
                    if row_vals:
                        lines.append(": ".join(row_vals))
                        clean_lines.append(" | ".join(row_vals))
                sheet_txt = "\n".join(lines)
                if idx == 0:
                    first_sheet_text = sheet_txt
                    first_sheet_clean = "\n".join(clean_lines)
                if sheet_txt:
                    all_sheets.append(sheet_txt)
            wb.close()
        except Exception as exc:
            print(f"[ParserEngine] Lỗi đọc Excel {file_path}: {exc}")
        first_page_text = first_sheet_text
        page1_clean = first_sheet_clean or first_sheet_text
        full_text = "\n".join(all_sheets).strip()
        raw_char_count = _meaningful_char_count(full_text)

    return {
        "page1_clean": page1_clean,
        "first_page_text": first_page_text,
        "full_text": full_text,
        "raw_char_count": raw_char_count,
        "ocr_engine": ocr_engine,
        "ocr_note": ocr_note,
        "ocr_error": ocr_error,
        "used_ocr": used_ocr,
        "ocr_failed": ocr_failed,
    }


def extract_text_from_pdf(file_path: str, max_pages: int = 3) -> Tuple[str, str]:
    """Đọc tối đa max_pages trang đầu của file PDF (văn bản chuẩn + dòng ghép bảng biểu theo tọa độ)."""
    first_page_text = ""
    all_pages: List[str] = []
    try:
        doc = fitz.open(file_path)
        for idx, page in enumerate(doc):
            if idx >= max_pages:
                break
            raw_txt = normalize_extracted_text(page.get_text("text") or "")
            tbl_lines = _extract_pdf_page_table_lines(page)
            combined = raw_txt
            if tbl_lines:
                combined = (raw_txt + "\n" + "\n".join(tbl_lines)).strip()
            if idx == 0:
                first_page_text = combined
            all_pages.append(combined)
        doc.close()
    except Exception as exc:
        print(f"[ParserEngine] Lỗi đọc PDF {file_path}: {exc}")
    full_text = "\n".join(p for p in all_pages if p).strip()
    return first_page_text, full_text


def extract_text_from_docx(file_path: str) -> Tuple[str, str]:
    """Đọc toàn bộ paragraphs, tables và section.header trong file Word (.docx)."""
    parts = extract_document_parts(file_path, ".docx", enable_ocr=False)
    return parts["first_page_text"], parts["full_text"]


def extract_text_from_excel(file_path: str, max_rows_per_sheet: int = 80) -> Tuple[str, str]:
    """Đọc tối đa max_rows_per_sheet dòng đầu của các sheet Excel (.xlsx), nối ô bằng ': '."""
    if max_rows_per_sheet == 80:
        parts = extract_document_parts(file_path, ".xlsx", enable_ocr=False)
        return parts["first_page_text"], parts["full_text"]
    first_sheet_text = ""
    all_sheets: List[str] = []
    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        for idx, sheet_name in enumerate(wb.sheetnames):
            ws = wb[sheet_name]
            lines: List[str] = []
            for r_idx, row in enumerate(ws.iter_rows(values_only=True)):
                if r_idx >= max_rows_per_sheet:
                    break
                row_vals = [
                    normalize_extracted_text(str(cell).strip())
                    for cell in row
                    if cell is not None and str(cell).strip() != ""
                ]
                if row_vals:
                    lines.append(": ".join(row_vals))
            sheet_txt = "\n".join(lines)
            if idx == 0:
                first_sheet_text = sheet_txt
            if sheet_txt:
                all_sheets.append(sheet_txt)
        wb.close()
    except Exception as exc:
        print(f"[ParserEngine] Lỗi đọc Excel {file_path}: {exc}")
    full_text = "\n".join(all_sheets).strip()
    return first_sheet_text, full_text


def extract_document_text(file_path: str, ext: str = "") -> Tuple[str, str]:
    """Hàm hợp nhất trích xuất văn bản + bảng biểu theo định dạng (.pdf, .docx, .xlsx, .jpg, .png)."""
    parts = extract_document_parts(file_path, ext)
    return parts["first_page_text"], parts["full_text"]


# ==================== PHÂN LOẠI 21 MÃ CHỨNG TỪ THEO VÙNG TRỌNG SỐ + TỪ KHÓA ĐỘNG ====================

def _split_page1_zones(page1_clean: str) -> Tuple[List[str], List[str]]:
    """
    Tách Trang 1 thành Vùng 1 (Tiêu đề Trang 1: 15 dòng đầu hoặc 35% ký tự đầu)
    và Vùng 3 (Thân Trang 1 — tự động cắt bỏ các mục 'Ghi chú biên soạn', 'Tình trạng hồ sơ',
    'Đang bổ sung', 'Attachments', 'Pre-Arrival list' để tránh nhận diện nhầm tên chứng từ liệt kê).
    """
    if not page1_clean or not page1_clean.strip():
        return [], []

    raw_lines = [ln.strip() for ln in normalize_extracted_text(page1_clean).splitlines() if ln.strip()]
    if not raw_lines:
        return [], []

    cutoff_idx = len(raw_lines)
    for idx, ln in enumerate(raw_lines):
        if idx >= 3 and _ATTACHMENT_SECTION_CUTOFF_RE.search(strip_accents(ln)):
            cutoff_idx = idx
            break
    clean_lines = raw_lines[:cutoff_idx]
    if not clean_lines:
        return [], []

    total_chars = sum(len(ln) + 1 for ln in clean_lines)
    target_35_chars = int(total_chars * 0.35)
    zone1_lines: List[str] = []
    acc_chars = 0

    for idx, ln in enumerate(clean_lines):
        if idx >= 15:
            break
        if idx >= 3 and acc_chars >= target_35_chars:
            break
        zone1_lines.append(ln)
        acc_chars += len(ln) + 1

    zone3_lines = clean_lines[len(zone1_lines) :]
    return zone1_lines, zone3_lines


def _is_field_or_spec_line(doc_type: str, line_unacc: str) -> bool:
    """
    Chặn trùng chéo khi các từ khóa như Hoa tiêu, Xin neo, Vận đơn, Arrival Draft, ROB
    xuất hiện như 1 dòng thông số/ủy quyền/hướng dẫn bên trong file loại khác.
    """
    if doc_type == "BERTH_PILOT_TUG_REQ":
        if "PILOT STATION" in line_unacc or "VUNG TAU PILOT" in line_unacc:
            return True
        if re.match(r"^[\-•\*]?\s*(?:HOA TIEU(?:\s*\([^\)]*\))?|PILOTAGE|DIEM DON HOA TIEU)\s*[:\|=]", line_unacc):
            return True
        return False

    if doc_type == "ANCHORAGE_REQ":
        if re.search(
            r"(?:XIN\s+(?:VI\s+TRI\s+)?NEO|CHI\s+DINH\s+VI\s+TRI\s+NEO|CHO\s+PHEP\s+TAU\s+NEO|"
            r"DE\s+NGHI\s+NEO|XIN\s+PHEP\s+NEO|ANCHORAGE\s+(?:APPLICATION|REQUEST)|PERMISSION\s+TO\s+ANCHOR)",
            line_unacc,
        ):
            return False
        if re.match(r"^[\-•\*]?\s*(?:ANCHORAGE|VI\s+TRI\s+NEO|NEO\s+DAU)\s*[:\|=]", line_unacc):
            return True
        return False

    if doc_type == "BILL_OF_LADING":
        if any(
            tok in line_unacc
            for tok in (
                "AUTHORIZATION",
                "AUTHORITY",
                "UY QUYEN",
                "DONG DAU",
                "SHIPPING INSTRUCTION",
                "LAP VAN DON",
                "BILL OF LADING TYPE",
            )
        ):
            return True
        return False

    if doc_type in ("ARRIVAL_DRAFT", "ROB"):
        # Nếu tiêu đề rõ ràng của form ROB / Ship's Stores / Estimated Arrival Draft thì không chặn
        if any(
            title_tok in line_unacc
            for title_tok in (
                "STORES DECLARATION",
                "BAN KHAI DU TRU",
                "DANH MUC DU TRU",
                "IMO FAL FORM 3",
                "ESTIMATED ARRIVAL DRAFT",
                "MON NUOC DU KIEN",
            )
        ):
            return False
        has_delim = bool(re.search(r"[:\|=]", line_unacc))
        has_measurement = bool(
            re.search(
                r"\b\d+(?:[.,]\d+)?\s*(?:M|MT|MTS|TONS?|KL|CBM|FEET|FT)\b"
                r"|\b(?:FWD|AFT|FO|DO|FW|IFO|MGO|VLSFO|NIL|NONE)\b",
                line_unacc,
            )
        )
        if has_delim and has_measurement:
            return True
        if re.search(r"[:\|=]\s*(?:\d|TBA|TBN|NIL|NONE|N/?A\b)", line_unacc):
            return True
        return False

    return False


def _find_keyword_pos(ln_upper: str, ln_unacc: str, kw: str, allow_compact_fallback: bool = True) -> int:
    """
    Tìm vị trí từ khóa trong dòng:
    - Bắt buộc ranh giới từ cho mã viết tắt ngắn (COC, COE, GOC, SSO, ROB, PASSPORT...).
    - Hỗ trợ khôi phục PDF lỗi giãn chữ khoảng trắng tiếng Việt (VD: 'PHI Ế U YÊU C Ầ U CUNG C Ấ P D Ị CH V Ụ').
    """
    kw_upper = normalize_extracted_text(kw).upper().strip()
    kw_unacc = strip_accents(kw_upper)
    if not kw_unacc:
        return -1

    if len(kw_unacc) <= 4 or kw_unacc in ("PASSPORT", "GMDSS", "WATCHKEEPING"):
        # Mã viết tắt ASCII ngắn (GOC, COC, COE, SSO, ROB): chỉ khớp trên ln_upper có dấu
        # để tránh 'Vận đơn gốc' (khử dấu -> GOC) khớp nhầm từ khóa 'GOC'!
        m = re.search(rf"(?:^|[^A-Z0-9À-Ỹ]){re.escape(kw_upper)}(?:$|[^A-Z0-9À-Ỹ])", ln_upper)
        if m:
            return m.start()
        if len(kw_unacc) > 4:
            m2 = re.search(rf"(?:^|[^A-Z0-9]){re.escape(kw_unacc)}(?:$|[^A-Z0-9])", ln_unacc)
            return m2.start() if m2 else -1
        return -1

    pos = ln_upper.find(kw_upper)
    if pos >= 0:
        return pos
    pos2 = ln_unacc.find(kw_unacc)
    if pos2 >= 0:
        return pos2

    # Fallback chống lỗi font PDF tách khoảng trắng giữa các ký tự có dấu (chỉ áp dụng cho cụm >= 2 từ & >= 9 ký tự)
    if allow_compact_fallback and " " in kw_unacc:
        kw_compact = re.sub(r"\s+", "", kw_unacc)
        if len(kw_compact) >= 9:
            ln_compact = re.sub(r"\s+", "", ln_unacc)
            cpos = ln_compact.find(kw_compact)
            if cpos >= 0:
                return cpos
    return -1


def classify_document_detailed(
    first_page_text: str,
    original_filename: str,
    full_text: str = "",
    page1_clean: Optional[str] = None,
    keyword_rules_override: Optional[Dict[str, Dict[str, List[str]]]] = None,
) -> Dict[str, Any]:
    """
    Phân loại chứng từ chi tiết theo Vùng Trọng Số + Dynamic Keyword Rules:
    - Vùng 1 (Tiêu đề Trang 1): primary +100 điểm, secondary +55 điểm.
    - Vùng 2 (Tên file gốc): primary +40 điểm, secondary +35 điểm, regex fallback +40 điểm.
    - Vùng 3 (Thân Trang 1 - đã cắt Trang 2 & mục đính kèm/ghi chú biên soạn): primary +10 điểm, secondary +20 điểm.
    - Exclude Keywords: Nếu xuất hiện trong Trang 1 (Vùng 1 + Vùng 3) -> loại ứng viên đó (score = 0).
    Trả về doc_type, method, keyword, top_candidates (Top 5 kèm điểm & từ khóa khớp).
    """
    ext = os.path.splitext(original_filename or "")[1].lower()
    is_excel = ext in (".xlsx", ".xlsm", ".xltx", ".xltm", ".xls")

    rules_map = _get_active_keyword_rules(override_rules=keyword_rules_override)
    ordered_doc_types = [dt for dt in _RULE_ORDER_INDEX.keys() if dt in rules_map] + [
        dt for dt in rules_map.keys() if dt not in _RULE_ORDER_INDEX
    ]

    page1_src = page1_clean if page1_clean is not None else (first_page_text or "")
    zone1_lines, zone3_lines = _split_page1_zones(page1_src)

    z1_pairs = [(idx, ln.upper(), strip_accents(ln)) for idx, ln in enumerate(zone1_lines)]
    z3_pairs = [(idx, ln.upper(), strip_accents(ln)) for idx, ln in enumerate(zone3_lines)]
    all_p1_pairs = z1_pairs + z3_pairs

    scores: Dict[str, int] = {}
    best_kw: Dict[str, str] = {}
    matched_kws_map: Dict[str, List[str]] = {}
    matched_zones_map: Dict[str, List[str]] = {}
    excluded_map: Dict[str, str] = {}
    zone1_line_pos: Dict[str, int] = {}
    zone1_char_pos: Dict[str, int] = {}
    has_zone1_hit: Dict[str, bool] = {}
    has_content_hit: Dict[str, bool] = {}

    def _add_score(
        dt: str,
        pts: int,
        kw_label: str,
        zone_tag: str,
        is_content: bool,
        z1_line_idx: int = 99999,
        z1_offset: int = 999999,
    ) -> None:
        scores[dt] = scores.get(dt, 0) + pts
        kw_list = matched_kws_map.setdefault(dt, [])
        if kw_label not in kw_list:
            kw_list.append(kw_label)
        z_list = matched_zones_map.setdefault(dt, [])
        if zone_tag not in z_list:
            z_list.append(zone_tag)
        if is_content:
            has_content_hit[dt] = True
        if z1_line_idx < 99999:
            has_zone1_hit[dt] = True
            prev_pair = (zone1_line_pos.get(dt, 99999), zone1_char_pos.get(dt, 999999))
            if (z1_line_idx, z1_offset) < prev_pair:
                zone1_line_pos[dt] = z1_line_idx
                zone1_char_pos[dt] = z1_offset
                best_kw[dt] = kw_label
        elif dt not in best_kw:
            best_kw[dt] = kw_label

    # ---- KIỂM TRA EXCLUDE KEYWORDS TRÊN TRANG 1 (VÙNG 1 + VÙNG 3 ĐÃ CẮT MỤC ĐÍNH KÈM) ----
    if all_p1_pairs:
        for dt in ordered_doc_types:
            excl_list = (rules_map.get(dt) or {}).get("exclude_keywords") or []
            for ex_kw in excl_list:
                for _, ln_upper, ln_unacc in all_p1_pairs:
                    if _find_keyword_pos(ln_upper, ln_unacc, ex_kw) >= 0:
                        excluded_map[dt] = ex_kw
                        break
                if dt in excluded_map:
                    break

    # ---- VÙNG 1: TIÊU ĐỀ TRANG 1 (Primary +100, Secondary +55) ----
    if z1_pairs:
        for dt in ordered_doc_types:
            cfg = rules_map.get(dt) or {}
            prim_kws = cfg.get("primary_keywords") or []
            sec_kws = cfg.get("secondary_keywords") or []

            best_prim: Optional[Tuple[int, int, str]] = None
            for idx, ln_upper, ln_unacc in z1_pairs:
                if _is_field_or_spec_line(dt, ln_unacc):
                    continue
                for kw in prim_kws:
                    pos = _find_keyword_pos(ln_upper, ln_unacc, kw)
                    if pos >= 0:
                        cand = (idx, pos, kw)
                        if best_prim is None or cand[:2] < best_prim[:2]:
                            best_prim = cand
            if best_prim is not None:
                _add_score(
                    dt,
                    100,
                    best_prim[2],
                    "Vùng 1 (Tiêu đề)",
                    is_content=True,
                    z1_line_idx=best_prim[0],
                    z1_offset=best_prim[1],
                )

            best_sec: Optional[Tuple[int, int, str]] = None
            for idx, ln_upper, ln_unacc in z1_pairs:
                if _is_field_or_spec_line(dt, ln_unacc):
                    continue
                for kw in sec_kws:
                    pos = _find_keyword_pos(ln_upper, ln_unacc, kw)
                    if pos >= 0:
                        cand = (idx, pos, kw)
                        if best_sec is None or cand[:2] < best_sec[:2]:
                            best_sec = cand
            if best_sec is not None:
                _add_score(
                    dt,
                    55,
                    best_sec[2],
                    "Vùng 1 (Phụ)",
                    is_content=True,
                    z1_line_idx=best_sec[0],
                    z1_offset=best_sec[1],
                )

        # File Excel bảng kê giấy chứng nhận -> ưu tiên tuyệt đối LIST_OF_CERTS hơn SHIPS_CERTS
        if is_excel:
            excel_cert_row = None
            for idx, _, ln_unacc in z1_pairs:
                if "CERT" in ln_unacc or "CHUNG NHAN" in ln_unacc or "PRE ARRIVAL" in ln_unacc:
                    excel_cert_row = idx
                    break
            if excel_cert_row is not None:
                if "Vùng 1 (Tiêu đề)" not in matched_zones_map.get("LIST_OF_CERTS", []):
                    _add_score(
                        "LIST_OF_CERTS",
                        100,
                        "Excel Certificate Register",
                        "Vùng 1 (Excel)",
                        is_content=True,
                        z1_line_idx=excel_cert_row,
                        z1_offset=0,
                    )
                _add_score("LIST_OF_CERTS", 60, "Excel Sheet Priority", "Excel Bonus", is_content=True)
                if "SHIPS_CERTS" not in excluded_map:
                    excluded_map["SHIPS_CERTS"] = "Excel Register (LIST_OF_CERTS)"

    # ---- VÙNG 2: TÊN FILE GỐC (+40 Primary / Fallback, +35 Secondary) ----
    base_name = os.path.splitext(original_filename or "")[0]
    upper_name = normalize_extracted_text(base_name).upper()
    unaccented_name = strip_accents(normalize_extracted_text(base_name))
    matched_z2 = set()

    if is_excel and re.search(r"CERT|CHUNG[\s_\-]*NHAN|PRE[\s_\-]*ARRIVAL", unaccented_name):
        if not re.search(r"STOWAGE|MANIFEST|CREW|ROB|DRAFT", unaccented_name):
            _add_score("LIST_OF_CERTS", 40, f"Filename Excel: {base_name}", "Vùng 2 (Tên file)", is_content=False)
            matched_z2.add("LIST_OF_CERTS")

    for dt in ordered_doc_types:
        if dt in matched_z2:
            continue
        if "LOA_BL_AUTH" in matched_z2 and dt in ("LOA", "BILL_OF_LADING"):
            continue
        cfg = rules_map.get(dt) or {}
        for kw in cfg.get("primary_keywords") or []:
            if dt == "CREW_DOCS" and strip_accents(kw) in ("COC", "COE", "GOC", "SSO"):
                continue
            kw_norm = re.escape(kw.upper()).replace(r"\ ", r"[\s_\-\.]*")
            kw_unacc_norm = re.escape(strip_accents(kw)).replace(r"\ ", r"[\s_\-\.]*")
            if re.search(kw_norm, upper_name, re.IGNORECASE) or re.search(kw_unacc_norm, unaccented_name, re.IGNORECASE):
                _add_score(dt, 40, f"Filename: {kw}", "Vùng 2 (Tên file)", is_content=False)
                matched_z2.add(dt)
                break
        if dt in matched_z2:
            continue
        for kw in cfg.get("secondary_keywords") or []:
            if len(strip_accents(kw)) <= 3:
                continue
            kw_unacc_norm = re.escape(strip_accents(kw)).replace(r"\ ", r"[\s_\-\.]*")
            if re.search(kw_unacc_norm, unaccented_name, re.IGNORECASE):
                _add_score(dt, 35, f"Filename: {kw}", "Vùng 2 (Tên file)", is_content=False)
                matched_z2.add(dt)
                break
        if dt not in matched_z2 and dt not in _RULE_ORDER_INDEX and len(dt) >= 4:
            # Hỗ trợ mã chứng từ động tự tạo khớp trực tiếp theo tên mã trong tên file (VD: FUMIGATION_CERT)
            dt_pat = re.escape(dt).replace('_', r'[\s_\-\.]*')
            code_pat = rf"(?:^|[^A-Z0-9]){dt_pat}(?:$|[^A-Z0-9])"
            if re.search(code_pat, unaccented_name, re.IGNORECASE):
                _add_score(dt, 40, f"Filename Code: {dt}", "Vùng 2 (Tên file)", is_content=False)
                matched_z2.add(dt)

    for dt, pattern in FILENAME_FALLBACK_PATTERNS:
        if dt not in rules_map or dt in matched_z2:
            continue
        if "LOA_BL_AUTH" in matched_z2 and dt in ("LOA", "BILL_OF_LADING"):
            continue
        m = re.search(pattern, upper_name, re.IGNORECASE) or re.search(pattern, unaccented_name, re.IGNORECASE)
        if m:
            _add_score(dt, 40, f"Filename: {m.group(0)}", "Vùng 2 (Tên file)", is_content=False)
            matched_z2.add(dt)

    # ---- VÙNG 3: THÂN TRANG 1 (Primary +10, Secondary +20; đã cắt Trang 2 & mục đính kèm) ----
    if z3_pairs:
        for dt in ordered_doc_types:
            cfg = rules_map.get(dt) or {}
            prim_kws = cfg.get("primary_keywords") or []
            sec_kws = cfg.get("secondary_keywords") or []

            # VOYAGE_MEMO có thể có tiêu đề 'V O Y A G E   M E M O' nằm cuối trang 1
            matched_kw_z3: Optional[str] = None
            for _, ln_upper, ln_unacc in z3_pairs:
                if _is_field_or_spec_line(dt, ln_unacc):
                    continue
                for kw in prim_kws:
                    kw_u = strip_accents(kw)
                    if dt in ("BERTH_PILOT_TUG_REQ", "ANCHORAGE_REQ"):
                        # Chỉ cho phép cụm cực đặc thù ở thân trang 1 (VD: 'CHỈ ĐỊNH VỊ TRÍ NEO')
                        if kw_u not in ("CHI DINH VI TRI NEO", "CHO PHEP TAU NEO", "PILOTAGE & TUGBOAT", "TUGBOAT SERVICE ORDER"):
                            continue
                    if dt == "BILL_OF_LADING" and kw_u == "VAN DON":
                        continue
                    if dt == "CREW_DOCS" and kw_u in ("PASSPORT", "COC", "COE", "GOC", "SSO"):
                        continue
                    if _find_keyword_pos(ln_upper, ln_unacc, kw) >= 0:
                        matched_kw_z3 = kw
                        break
                if matched_kw_z3:
                    break
            if matched_kw_z3:
                pts_z3 = 40 if dt == "VOYAGE_MEMO" and strip_accents(matched_kw_z3) == "VOYAGE MEMO" else 10
                _add_score(dt, pts_z3, matched_kw_z3, "Vùng 3 (Thân trang 1)", is_content=True)

            # Secondary keywords trong Vùng 3 (tối đa +20 điểm mỗi loại)
            matched_sec_z3: Optional[str] = None
            for _, ln_upper, ln_unacc in z3_pairs:
                if _is_field_or_spec_line(dt, ln_unacc):
                    continue
                for kw in sec_kws:
                    if dt == "ROB" and strip_accents(kw) == "ROB":
                        continue
                    if _find_keyword_pos(ln_upper, ln_unacc, kw) >= 0:
                        matched_sec_z3 = kw
                        break
                if matched_sec_z3:
                    break
            if matched_sec_z3:
                _add_score(dt, 20, matched_sec_z3, "Vùng 3 (Phụ)", is_content=True)

        if is_excel and "LIST_OF_CERTS" not in scores:
            for _, _, ln_unacc in z3_pairs:
                if "CERT" in ln_unacc or "CHUNG NHAN" in ln_unacc or "PRE ARRIVAL" in ln_unacc:
                    _add_score("LIST_OF_CERTS", 35, "Excel Certificate List", "Vùng 3 (Excel)", is_content=True)
                    break

    # Áp dụng Exclude Keywords: đưa điểm của các loại bị loại trừ về 0 (nhưng vẫn giữ log trong top_candidates)
    effective_scores: Dict[str, int] = {}
    for dt, sc in scores.items():
        if dt in excluded_map:
            effective_scores[dt] = 0
        else:
            effective_scores[dt] = sc

    def _rank_key(dt: str) -> Tuple[int, int, int, int, int]:
        return (
            effective_scores.get(dt, 0),
            1 if (has_zone1_hit.get(dt) and dt not in excluded_map) else 0,
            -zone1_line_pos.get(dt, 99999),
            -zone1_char_pos.get(dt, 999999),
            -_RULE_ORDER_INDEX.get(dt, 999),
        )

    ranked_dts = sorted(scores.keys(), key=_rank_key, reverse=True)
    top_candidates = [
        {
            "doc_type": dt,
            "score": effective_scores.get(dt, 0),
            "raw_score": scores.get(dt, 0),
            "matched_keywords": matched_kws_map.get(dt, []),
            "zones": matched_zones_map.get(dt, []),
            "excluded_by": excluded_map.get(dt, ""),
        }
        for dt in ranked_dts[:5]
    ]

    valid_dts = [dt for dt in ranked_dts if effective_scores.get(dt, 0) >= 30]
    if not valid_dts:
        return {
            "doc_type": "UNCLASSIFIED",
            "detected_method": "UNCLASSIFIED",
            "detected_keyword": "",
            "top_candidates": top_candidates,
        }

    best_dt = valid_dts[0]
    method = "ZONE_SCORING" if has_content_hit.get(best_dt) else "FILENAME_FALLBACK"
    return {
        "doc_type": best_dt,
        "detected_method": method,
        "detected_keyword": best_kw.get(best_dt, best_dt),
        "top_candidates": top_candidates,
    }


def classify_document(
    first_page_text: str,
    original_filename: str,
    full_text: str = "",
    page1_clean: Optional[str] = None,
) -> Tuple[str, str, str]:
    """Hàm tương thích ngược trả về (doc_type, detected_method, detected_keyword)."""
    res = classify_document_detailed(
        first_page_text=first_page_text,
        original_filename=original_filename,
        full_text=full_text,
        page1_clean=page1_clean,
    )
    return res["doc_type"], res["detected_method"], res["detected_keyword"]


# ==================== KIỂM TRA TÊN TÀU STRICT 2 NGUỒN + POSITIVE-FIRST + OCR TOLERANCE ====================

# Nguồn A: Nhãn tên tàu rõ ràng (hỗ trợ song ngữ 2 cột, bảng biểu, mẫu VN/EN/Indo/Malaysia, 1.1 Name of ship, Nama Kapal / Ship Name)
_STRICT_LABEL_VESSEL_RE = re.compile(
    r"(?<!TYPE\s)(?<!LOAI\s)(?<!CHU\s)(?<!MASTER\s)(?<!AGENT\s)(?<!OWNER\s)(?<!PORT\s)(?<!CARGO\s)"
    r"(?:"
    r"(?:"
    r"1\.1[ \t]+NAME\s+OF\s+(?:THE\s+)?(?:SHIP|VESSEL)|"
    r"TEN\s+VA\s+LOAI\s+TAU|TEN\s+TAU|TAU\s*/\s*VESSEL|VESSEL(?:'S)?\s+NAME|"
    r"NAME\s+AND\s+(?:TYPE|DESCRIPTION)\s+OF\s+(?:THE\s+)?(?:SHIP|VESSEL)|"
    r"NAME\s+OF\s+(?:THE\s+)?(?:SHIP|VESSEL)|SHIP(?:'S)?\s+NAME|NAMA\s+KAPAL|"
    r"M\s*/?\s*V\.?\s+NAME|VSL(?:\s+NAME)?"
    r")"
    r"(?:[ \t]*\r?\n?[ \t]*(?:\([^\)\n]{1,40}\)|/[ \t]*[A-Z ]{2,25}|SHIP(?:'S)?\s+NAME|VESSEL(?:'S)?\s+NAME|NAME\s+OF\s+(?:THE\s+)?(?:SHIP|VESSEL)|TEN\s+TAU))?"
    r"(?:[ \t]*[:\-–\|=][ \t]*|[ \t]*\r?\n[ \t]*|[ \t]+)"
    r"|"
    r"(?:^|\n)(?:\d+(?:\.\d+)?\s*)?(?:SHIP|VESSEL|TAU)(?=\s*[:\|=])"
    r"(?:[ \t]*\r?\n?[ \t]*(?:\([^\)\n]{1,40}\)|/[ \t]*[A-Z ]{2,25}))?"
    r"(?:[ \t]*[:\-–\|=][ \t]*|[ \t]*\r?\n[ \t]*|[ \t]{2,})"
    r")"
    r"([A-Z0-9][A-Z0-9 \t\.\-\/]{1,48})"
)

_VESSEL_STOP_LOOKAHEAD = (
    r"(?=(?:[ \t]*(?:\r?\n|,|;|\||:|\(|\)|\-|–|/|$|[ \t]{2,}"
    r"|\b(?:VOY|VOYAGE|IMO|MMSI|FLAG|ETA|ETD|PORT|CALL|AT|ARRIV\w*|BERTH|FROM|TO|"
    r"TONNASE|GROSS\s+TONNAGE|BENDERA|NAKHODA|NOMOR\s+IMO|TANDA\s+PANGGILAN|SHIP\s+NAME|"
    r"WILL|IS|WAS|ARE|HAS|ON|OF|FOR|IN|AND|WITH|BY|AS|UPON|DURING|UNDER|SHALL|"
    r"HEREBY|CONFIRM\w*|DECLAR\w*|SUBMIT\w*|REQUEST\w*|CERTIF\w*|SIGN\w*|DATED|"
    r"SE|DANG|CAP|DEN|ROI|CANG|QUOC|LOAI|DA|TREN|DU|KIEN|VA|CUA|TAI|VE|CHO|VAO|RA|LA|CO|"
    r"XAC\s+NHAN|KY\s+TEN|THONG\s+BAO|XIN\s+THONG\s+BAO|KINH\s+CHUYEN)\b)))"
)

# Nguồn B1: Tiền tố tàu biển quốc tế (M/V., M/V, M.V., MV., MV, M/T., M/T, MT., MT) kèm tên tàu
_STRICT_PREFIX_VESSEL_RE = re.compile(
    r"(?<![A-Z0-9])(?:M\s*/\s*V\.?|M\.V\.?|MV\.?|M\s*/\s*T\.?|M\.T\.?|MT\.?)(?:[ \t]+|(?<=\.)[ \t]*)"
    r"([A-Z][A-Z0-9 \.\-]{1,35}?)"
    + _VESSEL_STOP_LOOKAHEAD
)

# Nguồn B2: Ngữ cảnh chỉ huy tàu / xin neo trực tiếp ("Thuyền trưởng tàu ...", "Master of ...", "cho tàu ...")
_CONTEXT_VESSEL_RE = re.compile(
    r"(?<![A-Z0-9])(?:THUYEN\s+TRUONG\s+TAU|MASTER\s+OF(?:\s+(?:THE\s+)?(?:VESSEL|SHIP))?|"
    r"VI\s+TRI\s+NEO\s+CHO\s+TAU|XIN\s+NEO\s+CHO\s+TAU|DAI\s+LY\s+TAU\s+BIEN\s+CHO\s+TAU)[ \t]+"
    r"((?:(?:M\s*/\s*V\.?|M\.V\.?|MV\.?|M\s*/\s*T\.?|M\.T\.?|MT\.?)(?:[ \t]+|(?<=\.)[ \t]*))?[A-Z][A-Z0-9 \.\-]{1,35}?)"
    + _VESSEL_STOP_LOOKAHEAD
)

_TRAILING_FIELD_SPLIT_RE = re.compile(
    r"\s+(?:(?:\d+\.\d+|\d+\.)\s*)?(?:VOYAGE\s*NO|VOYAGE|VOY\s*NO|VOY|ETA|ETD|PORT\s+OF|PORT|CALL\s+SIGN|"
    r"IMO\s*(?:NO|NUMBER)?|MMSI|FLAG|NATIONALITY|QUOC\s+TICH|SO\s+IMO|HO\s+HIEU|LOAI\s+TAU|LOAI\s+HANG|"
    r"TONNASE(?:\s+KOTOR)?|GROSS\s+TONNAGE|BENDERA(?:\s+KEBANGSAAN)?|NAKHODA|NOMOR\s+IMO|TANDA\s+PANGGILAN|SHIP\s+NAME|"
    r"CANG\s+DEN|CANG\s+ROI|HANG\s+HOA|CHU\s+TAU|DAI\s+LY|THUYEN\s+TRUONG|"
    r"DATE|GRT|NRT|GT|NT|DWT|LOA|BEAM|BREADTH|TONNAGE|MASTER|AGENT|TYPE|BUILT|DRAFT|BERTH|NEXT\s+PORT|LAST\s+PORT)\b",
    re.IGNORECASE,
)


def _clean_vessel_candidate(raw_val: str) -> str:
    """Làm sạch ứng viên tên tàu sau khi bắt từ Nguồn A/B và lọc chặt theo danh sách đen."""
    if not raw_val:
        return ""
    val = raw_val.splitlines()[0].strip()
    val = re.split(r"\s{2,}|\t", val)[0].strip()
    val = _TRAILING_FIELD_SPLIT_RE.split(val)[0].strip()
    val = val.strip(" .,-_|:/;()")
    val = re.sub(r"\s+", " ", val).strip()
    if not val:
        return ""
    norm = normalize_vessel_name(val)
    if not norm or len(norm) < 2 or len(norm.split()) > 5:
        return ""
    if norm in _VESSEL_BLACKLIST:
        return ""
    if any(phrase in norm for phrase in _VESSEL_FORBIDDEN_PHRASES):
        return ""
    if norm.isdigit():
        return ""
    words = norm.split()
    if words[0] in _NON_VESSEL_FIRST_WORDS:
        return ""
    if all(w in _VESSEL_BLACKLIST or w in _NON_VESSEL_FIRST_WORDS for w in words):
        return ""
    return val


def extract_vessel_candidates(text: str) -> List[str]:
    """
    Trích xuất ứng viên tên tàu CHỈ TỪ 2 NGUỒN CHÍNH XÁC:
    - Nguồn A: Nhãn tường minh (Tên tàu (Vessel Name), Tàu / Vessel, Tên và loại tàu, Name of Ship, Nama Kapal, SHIP:...).
    - Nguồn B: Tiền tố tàu biển (M/V, MV, M/T, MT) hoặc ngữ cảnh (Thuyền trưởng tàu..., Master of..., vị trí neo cho tàu...).
    """
    if not text or not text.strip():
        return []

    raw_norm_txt = normalize_extracted_text(text)
    upper_lines_txt = strip_accents_preserve_lines(raw_norm_txt)

    candidates: List[str] = []
    seen_norms = set()

    def _add(cand: str) -> None:
        cleaned = _clean_vessel_candidate(cand)
        if not cleaned:
            return
        cn = normalize_vessel_name(cleaned)
        if cn and cn not in seen_norms:
            seen_norms.add(cn)
            candidates.append(cleaned)

    # Nguồn A bổ sung: xử lý bố cục tên tàu nằm giữa dòng 'Nama Kapal' và dòng 'Ship Name'
    # hoặc trường hợp 'Nama Kapal\n<value>\nShip Name' và 'Nama Kapal\nShip Name\n<value>'
    lines_list = upper_lines_txt.splitlines()
    for l_idx, ln in enumerate(lines_list):
        if re.search(r"\bNAMA\s+KAPAL\b", ln):
            after_nk = re.split(r"\bNAMA\s+KAPAL\b", ln, maxsplit=1)[1].strip(" :-|=")
            if after_nk:
                _add(after_nk)
            if l_idx + 1 < len(lines_list):
                nxt = lines_list[l_idx + 1].strip()
                if re.fullmatch(r"(?:SHIP(?:'S)?\s+NAME|VESSEL(?:'S)?\s+NAME)", nxt):
                    if l_idx + 2 < len(lines_list):
                        _add(lines_list[l_idx + 2].strip())
                else:
                    _add(nxt)
        elif re.search(r"\b(?:1\.1\s+)?NAME\s+OF\s+(?:THE\s+)?(?:SHIP|VESSEL)\b", ln):
            after_ns = re.split(r"\b(?:1\.1\s+)?NAME\s+OF\s+(?:THE\s+)?(?:SHIP|VESSEL)\b", ln, maxsplit=1)[1].strip(" :-|=")
            if after_ns:
                _add(after_ns)
            elif l_idx + 1 < len(lines_list):
                _add(lines_list[l_idx + 1].strip())

    for m in _STRICT_LABEL_VESSEL_RE.finditer(upper_lines_txt):
        _add(m.group(1))

    for m in _STRICT_PREFIX_VESSEL_RE.finditer(upper_lines_txt):
        prefix_word = m.group(0).split()[0].rstrip(".")
        if prefix_word == "MT":
            before = upper_lines_txt[max(0, m.start() - 18) : m.start()]
            if re.search(r"(?:\d[\s.,]*|FO\s+|DO\s+|FW\s+)$", before):
                continue
        _add(m.group(0))

    for m in _CONTEXT_VESSEL_RE.finditer(upper_lines_txt):
        _add(m.group(1))

    return candidates


def extract_vessel_name_from_text(text: str) -> str:
    """Hàm tiện ích trả về ứng viên tên tàu đầu tiên tìm thấy trong file (nếu có)."""
    cands = extract_vessel_candidates(text)
    return cands[0] if cands else ""


def _whole_phrase_in(phrase: str, haystack: str) -> bool:
    """Kiểm tra cụm từ khóa chuẩn hóa xuất hiện nguyên cụm theo ranh giới từ."""
    if not phrase or not haystack:
        return False
    pattern = rf"(?:^|[^A-Z0-9]){re.escape(phrase)}(?:$|[^A-Z0-9])"
    return bool(re.search(pattern, haystack))


def _exact_uppercase_word_in(word: str, raw_text: str) -> bool:
    """Kiểm tra từ đơn IN HOA xuất hiện theo ranh giới từ (tránh khớp chữ thường tiếng Anh như 'one')."""
    if not word or not raw_text:
        return False
    raw_unacc = _strip_accents_raw(normalize_extracted_text(raw_text))
    pattern = rf"(?:^|[^A-Za-z0-9]){re.escape(word)}(?:$|[^A-Za-z0-9])"
    return bool(re.search(pattern, raw_unacc))


def _ocr_fuzzy_key(norm_name: str) -> str:
    """Chuẩn hóa dung sai OCR nhẹ (0<->O, 1<->I, bỏ khoảng trắng) cho phần chữ, giữ riêng số hiệu cuối."""
    compact = re.sub(r"\s+", "", norm_name or "").upper()
    return compact.replace("0", "O").replace("1", "I")


def _extract_trailing_number(norm_name: str) -> str:
    m = re.search(r"(\d+)$", (norm_name or "").strip())
    return m.group(1) if m else ""


def _is_candidate_compatible_with_target(cand_norm: str, target_norm: str) -> bool:
    """
    Xác định ứng viên có khớp với tên tàu mục tiêu hay xung đột:
    - Khớp chính xác sau normalize_vessel_name -> Compatible (True).
    - Khớp sau khi bỏ khoảng trắng (VD: 'ANTRUNG 168' vs 'AN TRUNG 168') -> Compatible (True).
    - Khớp dung sai OCR nhẹ (0/O, 1/I) khi số hiệu tàu (nếu có) trùng khớp -> Compatible (True).
    - Nếu 'BINH HOA 01' vs 'BINH HOA 02' hay 'EVER GIVEN' -> Conflict (False).
    """
    if not cand_norm or not target_norm:
        return False
    if cand_norm == target_norm:
        return True

    cand_compact = re.sub(r"\s+", "", cand_norm)
    target_compact = re.sub(r"\s+", "", target_norm)
    if cand_compact == target_compact:
        return True

    # Dung sai OCR nhẹ (0/O, 1/I) chỉ khi số hiệu cuối giống nhau (chặn nhầm 01 vs 02)
    if len(target_compact) >= 5 and _extract_trailing_number(cand_norm) == _extract_trailing_number(target_norm):
        if _ocr_fuzzy_key(cand_norm) == _ocr_fuzzy_key(target_norm):
            return True

    noise_words = {"MOTOR", "BULK", "CARRIER", "VESSEL", "SHIP", "LINE", "NO", "THE"}
    if _whole_phrase_in(target_norm, cand_norm):
        remainder = re.sub(rf"\b{re.escape(target_norm)}\b", " ", cand_norm).strip()
        rem_tokens = [tok for tok in remainder.split() if tok]
        if rem_tokens and all(tok in noise_words for tok in rem_tokens):
            return True
    return False


def verify_vessel_in_document(
    full_text: str,
    original_filename: str,
    current_vessel_name: str,
    raw_char_count: Optional[int] = None,
) -> Dict[str, Any]:
    """
    Thuật toán Kiểm tra Tên tàu Positive-First + Fail-Closed 3 Trường Hợp:
    - Nếu current_vessel_name để trống (VD: chế độ Test Parser tự do của Admin) -> trích xuất tên tàu tìm thấy, không báo lỗi.
    - Trường hợp 1 (Khớp dương tính ưu tiên): Có >= 1 ứng viên Nguồn A/B khớp tên tàu mục tiêu -> ĐẠT NGAY.
    - Trường hợp 2 (Sai tàu rõ ràng): Không có ứng viên khớp VÀ có ứng viên hợp lệ khác -> WRONG_VESSEL.
    - Trường hợp 3 (Fail-Closed): Kiểm tra tên tàu mục tiêu xuất hiện nguyên cụm / bỏ dấu cách / tên file scan; không có -> UNVERIFIED_VESSEL.
    """
    target_norm = normalize_vessel_name(current_vessel_name)
    text_stripped = (full_text or "").strip()
    candidates = extract_vessel_candidates(text_stripped)

    if not target_norm:
        return {
            "detected_vessel_name": candidates[0] if candidates else "",
            "is_wrong_vessel": 0,
            "error_code": "",
            "error_message": "",
            "target_found_in_text": bool(candidates),
            "vessel_status": "NOT_CHECKED",
            "vessel_candidates": candidates,
        }

    norm_full_text = re.sub(r"[^A-Z0-9\s]", " ", strip_accents(normalize_extracted_text(text_stripped)))
    norm_full_text = re.sub(r"\s+", " ", norm_full_text).strip()

    norm_filename = re.sub(
        r"[^A-Z0-9\s]",
        " ",
        strip_accents(normalize_extracted_text(os.path.splitext(original_filename or "")[0])),
    )
    norm_filename = re.sub(r"\s+", " ", norm_filename).strip()

    target_compact = re.sub(r"\s+", "", target_norm)
    filename_compact = re.sub(r"\s+", "", norm_filename)
    target_found_in_filename = _whole_phrase_in(target_norm, norm_filename) or (
        len(target_compact) >= 5
        and target_norm not in _AMBIGUOUS_SINGLE_WORD_VESSELS
        and target_compact in filename_compact
    )

    matching_candidates: List[str] = []
    conflicting_candidates: List[str] = []
    for cand in candidates:
        cand_norm = normalize_vessel_name(cand)
        if not cand_norm:
            continue
        if _is_candidate_compatible_with_target(cand_norm, target_norm):
            matching_candidates.append(cand)
        else:
            conflicting_candidates.append(cand)

    # Trường hợp 1 (Positive-First)
    if matching_candidates:
        return {
            "detected_vessel_name": matching_candidates[0],
            "is_wrong_vessel": 0,
            "error_code": "",
            "error_message": "",
            "target_found_in_text": True,
            "vessel_status": "MATCHED",
            "vessel_candidates": candidates,
        }

    # Trường hợp 2 (Sai tàu rõ ràng)
    if conflicting_candidates:
        detected = conflicting_candidates[0]
        return {
            "detected_vessel_name": detected,
            "is_wrong_vessel": 1,
            "error_code": "WRONG_VESSEL",
            "error_message": f"Cảnh báo: Nội dung file ghi tàu {detected}, không khớp với tàu {current_vessel_name}!",
            "target_found_in_text": False,
            "vessel_status": "WRONG_VESSEL",
            "vessel_candidates": candidates,
        }

    # Trường hợp 3 (Fail-Closed)
    effective_raw_chars = raw_char_count if raw_char_count is not None else _meaningful_char_count(text_stripped)
    is_scan_pdf = effective_raw_chars < 20

    if is_scan_pdf:
        if target_found_in_filename:
            return {
                "detected_vessel_name": current_vessel_name,
                "is_wrong_vessel": 0,
                "error_code": "",
                "error_message": "",
                "target_found_in_text": False,
                "vessel_status": "MATCHED",
                "vessel_candidates": candidates,
            }
        return {
            "detected_vessel_name": "",
            "is_wrong_vessel": 1,
            "error_code": "UNVERIFIED_VESSEL",
            "error_message": (
                f"Không tìm thấy tên tàu {current_vessel_name} trong nội dung file "
                f"— Vui lòng kiểm tra và xác nhận thủ công"
            ),
            "target_found_in_text": False,
            "vessel_status": "UNVERIFIED_VESSEL",
            "vessel_candidates": candidates,
        }

    if target_norm in _AMBIGUOUS_SINGLE_WORD_VESSELS:
        target_found_in_text = _exact_uppercase_word_in(target_norm, text_stripped)
    else:
        target_found_in_text = _whole_phrase_in(target_norm, norm_full_text)
        if not target_found_in_text and len(target_compact) >= 5:
            full_compact = re.sub(r"\s+", "", norm_full_text)
            if target_compact in full_compact:
                target_found_in_text = True

    if target_found_in_text:
        return {
            "detected_vessel_name": current_vessel_name,
            "is_wrong_vessel": 0,
            "error_code": "",
            "error_message": "",
            "target_found_in_text": True,
            "vessel_status": "MATCHED",
            "vessel_candidates": candidates,
        }

    return {
        "detected_vessel_name": "",
        "is_wrong_vessel": 1,
        "error_code": "UNVERIFIED_VESSEL",
        "error_message": (
            f"Không tìm thấy tên tàu {current_vessel_name} trong nội dung file "
            f"— Vui lòng kiểm tra và xác nhận thủ công"
        ),
        "target_found_in_text": False,
        "vessel_status": "UNVERIFIED_VESSEL",
        "vessel_candidates": candidates,
    }


def parse_and_validate_file(
    file_path: str,
    original_filename: str,
    current_vessel_name: str,
    forced_doc_type: str = "",
    enable_ocr: bool = True,
    keyword_rules_override: Optional[Dict[str, Dict[str, List[str]]]] = None,
) -> Dict[str, Any]:
    """
    Hàm tổng hợp xử lý 1 file (.pdf, .xlsx, .docx, .jpg, .jpeg, .png):
    1. Trích xuất văn bản + bảng biểu + Hybrid OCR (nếu PDF scan < 40 ký tự hoặc file ảnh).
    2. Phân loại tự động theo Vùng Trọng Số + Dynamic Keyword Rules (kèm Top 5 điểm số).
    3. Kiểm tra chéo tên tàu Strict 2-Source Positive-First & Fail-Closed + dung sai OCR nhẹ.
    """
    t0 = time.perf_counter()
    ext = os.path.splitext(original_filename or file_path)[1].lower()
    parts = extract_document_parts(
        file_path=file_path,
        ext=ext,
        original_filename=original_filename,
        enable_ocr=enable_ocr,
    )
    first_page_text = parts["first_page_text"]
    page1_clean = parts["page1_clean"]
    full_text = parts["full_text"]
    raw_char_count = parts["raw_char_count"]

    if forced_doc_type and forced_doc_type != "UNCLASSIFIED":
        doc_type = forced_doc_type
        detected_method = "MANUAL_1CLICK"
        detected_keyword = f"Manual: {forced_doc_type}"
        top_candidates: List[Dict[str, Any]] = []
    else:
        cls_res = classify_document_detailed(
            first_page_text=first_page_text,
            original_filename=original_filename,
            full_text=full_text,
            page1_clean=page1_clean,
            keyword_rules_override=keyword_rules_override,
        )
        doc_type = cls_res["doc_type"]
        detected_method = cls_res["detected_method"]
        detected_keyword = cls_res["detected_keyword"]
        top_candidates = cls_res["top_candidates"]

    vessel_check = verify_vessel_in_document(
        full_text=full_text or first_page_text,
        original_filename=original_filename,
        current_vessel_name=current_vessel_name,
        raw_char_count=raw_char_count,
    )

    is_wrong_vessel = vessel_check["is_wrong_vessel"]
    error_code = vessel_check["error_code"]
    error_message = vessel_check["error_message"]
    ocr_failed = bool(parts.get("ocr_failed"))
    ocr_error = str(parts.get("ocr_error") or "").strip()

    if ocr_failed and ocr_error:
        if doc_type == "UNCLASSIFIED":
            error_code = "OCR_ERROR"
            error_message = ocr_error
        elif is_wrong_vessel == 1 and error_code == "UNVERIFIED_VESSEL":
            error_code = "OCR_ERROR"
            error_message = ocr_error
    elif doc_type == "UNCLASSIFIED" and current_vessel_name:
        if is_wrong_vessel == 1:
            if error_code == "WRONG_VESSEL":
                error_message = (
                    f"Cảnh báo: File ngoài checklist & nội dung ghi tàu {vessel_check['detected_vessel_name']}, "
                    f"không khớp với tàu {current_vessel_name}!"
                )
            else:
                error_message = (
                    f"Cảnh báo: File ngoài checklist & không tìm thấy tên tàu {current_vessel_name} trong file!"
                )
        else:
            error_code = "UNCLASSIFIED"
            error_message = "Cảnh báo: File không nằm trong checklist tiêu chuẩn!"

    preview_source = (first_page_text or full_text or "").strip()
    preview_text = re.sub(r"\n{3,}", "\n\n", preview_source)[:600]
    inspector_preview = re.sub(r"\n{3,}", "\n\n", (page1_clean or full_text or "").strip())[:3000]
    elapsed_ms = int(round((time.perf_counter() - t0) * 1000))

    return {
        "doc_type": doc_type,
        "detected_method": detected_method,
        "detected_keyword": detected_keyword,
        "detected_vessel_name": vessel_check["detected_vessel_name"],
        "is_wrong_vessel": is_wrong_vessel,
        "error_code": error_code,
        "error_message": error_message,
        "vessel_status": vessel_check.get("vessel_status", "UNVERIFIED_VESSEL"),
        "vessel_candidates": vessel_check.get("vessel_candidates", []),
        "extracted_count": 0,
        "extracted_codes": [],
        "extracted_text_preview": preview_text,
        "extracted_text_full_preview": inspector_preview,
        "ocr_engine": parts.get("ocr_engine", "Text"),
        "ocr_note": parts.get("ocr_note", ""),
        "ocr_error": ocr_error,
        "ocr_failed": ocr_failed,
        "used_ocr": bool(parts.get("used_ocr")),
        "raw_char_count": raw_char_count,
        "elapsed_ms": elapsed_ms,
        "top_candidates": top_candidates,
    }
