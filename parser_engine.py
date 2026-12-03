import os
import re
import warnings
import unicodedata
from typing import Dict, Any, List, Tuple, Optional

warnings.filterwarnings("ignore", category=FutureWarning)
import fitz  # PyMuPDF
import openpyxl
import docx  # python-docx


# ==================== BỘ 21 CHỨNG TỪ CHUẨN (LOADING / DISCHARGING + KIỂM DỊCH) ====================
# Phân loại theo Vùng Trọng Số (Zone-Weighted Scoring):
# - Vùng 1 (Tiêu đề Trang 1: 15 dòng đầu hoặc 35% ký tự đầu Trang 1): +100 điểm
# - Vùng 2 (Tên file gốc): +40 điểm
# - Vùng 3 (Thân Trang 1 - đã cắt bỏ mục Tình trạng hồ sơ / Đính kèm): +10 điểm
# Ngưỡng tối thiểu: >= 30 điểm; ngược lại trả về UNCLASSIFIED.
ANCHOR_KEYWORDS_PRIMARY: List[Tuple[str, List[str]]] = [
    (
        "LOA_BL_AUTH",
        [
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
    ),
    (
        "LOA",
        [
            "LETTER OF APPOINTMENT",
            "LETTER APPOINTMENT",
            "AGENCY APPOINTMENT",
            "APPOINTMENT OF AGENT",
            "CHỈ ĐỊNH ĐẠI LÝ",
            "GIẤY ỦY QUYỀN ĐẠI LÝ",
            "ỦY QUYỀN ĐẠI LÝ",
        ],
    ),
    (
        "NOA",
        [
            "NOTICE OF ARRIVAL",
            "PRE-ARRIVAL NOTIFICATION",
            "THÔNG BÁO TÀU ĐẾN CẢNG",
            "THÔNG BÁO TÀU ĐẾN",
        ],
    ),
    (
        "SI",
        [
            "SHIPPING INSTRUCTIONS",
            "SHIPPING INSTRUCTION",
            "CHỈ THỊ GIAO HÀNG",
        ],
    ),
    (
        "CARGO_MANIFEST",
        [
            "CARGO MANIFEST",
            "BẢN LƯỢC KHAI HÀNG HÓA",
            "LƯỢC KHAI HÀNG HÓA",
        ],
    ),
    (
        "BILL_OF_LADING",
        [
            "BILL OF LADING",
            "OCEAN BILL",
            "VẬN ĐƠN ĐƯỜNG BIỂN",
            "VẬN ĐƠN",
        ],
    ),
    (
        "PHYTOSANITARY",
        [
            "PHYTOSANITARY CERTIFICATE",
            "PHYTOSANITARY",
            "KIỂM DỊCH THỰC VẬT",
            "PLANT QUARANTINE",
        ],
    ),
    (
        "VETERINARY_CERT",
        [
            "VETERINARY HEALTH CERTIFICATE",
            "VETERINARY CERTIFICATE",
            "ANIMAL HEALTH CERTIFICATE",
            "KIỂM DỊCH ĐỘNG VẬT",
            "SẢN PHẨM ĐỘNG VẬT",
            "ANIMAL QUARANTINE",
        ],
    ),
    (
        "STOWAGE_PLAN",
        [
            "STOWAGE PLAN",
            "HOLD PLAN",
            "HATCH COVER",
            "SƠ ĐỒ XẾP HÀNG",
            "SƠ ĐỒ HẦM HÀNG",
        ],
    ),
    (
        "MATES_RECEIPT",
        [
            "MATE'S RECEIPT",
            "MATES RECEIPT",
            "BIÊN LAI THUYỀN PHÓ",
        ],
    ),
    (
        "ANCHORAGE_REQ",
        [
            "CÔNG VĂN XIN NEO",
            "XIN NEO ĐẬU",
            "ANCHORAGE APPLICATION",
            "PERMISSION TO ANCHOR",
            "ĐỀ NGHỊ NEO TÀU",
            "XIN PHÉP NEO ĐẬU",
            "ANCHORAGE REQUEST",
        ],
    ),
    (
        "BERTH_PILOT_TUG_REQ",
        [
            "YÊU CẦU CẦU BẾN",
            "YÊU CẦU TÀU BẾN",
            "PILOTAGE ORDER",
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
    ),
    (
        "VOYAGE_MEMO",
        [
            "VOYAGE MEMO",
            "VOYAGE MEMORANDUM",
            "THÔNG TIN HÀNH TRÌNH",
        ],
    ),
    (
        "LAST_PORT_CLEARANCE",
        [
            "LAST PORT CLEARANCE",
            "PORT CLEARANCE",
            "GIẤY PHÉP RỜI CẢNG CUỐI",
            "GIẤY PHÉP RỜI CẢNG",
        ],
    ),
    (
        "GENERAL_DECL",
        [
            "GENERAL DECLARATION",
            "IMO FAL FORM 1",
            "BẢN KHAI CHUNG",
        ],
    ),
    (
        "VN_DECLARATION",
        [
            "VIETNAM - DECLARATION FORM",
            "VIETNAM DECLARATION",
            "DECLARATION FORM",
            "TỜ KHAI CẢNG VIỆT NAM",
            "TỜ KHAI VIỆT NAM",
            "TỜ KHAI THỦ TỤC",
            "TỜ KHAI CẢNG VỤ",
        ],
    ),
    (
        "CREW_DOCS",
        [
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
    ),
    (
        "LIST_OF_CERTS",
        [
            "LIST OF CERTIFICATES",
            "LIST OF SHIP'S CERTIFICATES",
            "LIST OF SHIPS CERTIFICATES",
            "CERTIFICATE LIST",
            "PRE ARRIVAL DOCS",
            "PRE-ARRIVAL DOCS",
            "DANH SÁCH GIẤY CHỨNG NHẬN",
            "TỔNG HỢP GIẤY CHỨNG NHẬN",
        ],
    ),
    (
        "SHIPS_CERTS",
        [
            "SHIP'S CERTIFICATES",
            "SHIPS CERTIFICATES",
            "CERTIFICATE OF REGISTRY",
            "CLASSIFICATION CERTIFICATE",
            "SAFETY MANAGEMENT CERTIFICATE",
            "TONNAGE CERTIFICATE",
            "LOAD LINE CERTIFICATE",
            "GIẤY CHỨNG NHẬN CỦA TÀU",
        ],
    ),
    (
        "ARRIVAL_DRAFT",
        [
            "ESTIMATED ARRIVAL DRAFT",
            "ARRIVAL DRAFT",
            "MỚN NƯỚC DỰ KIẾN",
            "MỚN NƯỚC KHI TÀU ĐẾN",
        ],
    ),
    (
        "ROB",
        [
            "REMAINING ON BOARD",
            "BUNKER ROB",
            "FO/DO/FW",
            "ROB (FO/DO/FW)",
            "NHIÊN LIỆU CÒN LẠI",
            "DẦU VÀ NƯỚC NGỌT CÒN LẠI",
        ],
    ),
]

# Từ khóa Vùng 2 (Tên file gốc) — dùng regex an toàn theo ranh giới từ
FILENAME_FALLBACK_PATTERNS: List[Tuple[str, str]] = [
    ("LOA_BL_AUTH", r"(?:LOA[\s_\-]*BL[\s_\-]*AUTH|LETTER[\s_\-]*(?:OF[\s_\-]*)?AUTHORIZ\w*|AUTHORIZATION[\s_\-]*TO[\s_\-]*(?:SIGN|STAMP)|UY[\s_\-]*QUYEN[\s_\-]*(?:DONG[\s_\-]*DAU|KY[\s_\-]*B[_\-]?L|KY[\s_\-]*VAN[\s_\-]*DON)|BL[\s_\-]*AUTH)"),
    ("LOA", r"(?:LETTER[\s_\-]*(?:OF[\s_\-]*)?APPOINTMENT|AGENCY[\s_\-]*APPOINTMENT|CHI[\s_\-]*DINH[\s_\-]*DAI[\s_\-]*LY|UY[\s_\-]*QUYEN[\s_\-]*DAI[\s_\-]*LY|(?:^|[^A-Z0-9])LOA(?:$|[^A-Z0-9]))"),
    ("NOA", r"(?:NOTICE[\s_\-]*OF[\s_\-]*ARRIVAL|THONG[\s_\-]*BAO[\s_\-]*TAU[\s_\-]*DEN|(?:^|[^A-Z0-9])NOA(?:$|[^A-Z0-9]))"),
    ("SI", r"(?:SHIPPING[\s_\-]*INSTRUCTIONS?|(?:^|[^A-Z0-9])SI(?:$|[^A-Z0-9]))"),
    ("CARGO_MANIFEST", r"(?:CARGO[\s_\-]*MANIFEST|LUOC[\s_\-]*KHAI|(?:^|[^A-Z0-9])MANIFEST(?:$|[^A-Z0-9]))"),
    ("BILL_OF_LADING", r"(?:BILL[\s_\-]*OF[\s_\-]*LADING|OCEAN[\s_\-]*BILL|VAN[\s_\-]*DON|(?:^|[^A-Z0-9])B[_\-]?L(?:$|[^A-Z0-9]))"),
    ("PHYTOSANITARY", r"(?:PHYTOSANITARY|KIEM[\s_\-]*DICH[\s_\-]*THUC[\s_\-]*VAT|(?:^|[^A-Z0-9])PHI?TO(?:$|[^A-Z0-9]))"),
    ("VETERINARY_CERT", r"(?:VETERINARY|ANIMAL[\s_\-]*(?:HEALTH|QUARANTINE)|KIEM[\s_\-]*DICH[\s_\-]*DONG[\s_\-]*VAT|DONG[\s_\-]*VAT)"),
    ("STOWAGE_PLAN", r"(?:STOWAGE[\s_\-]*PLAN|HOLD[\s_\-]*PLAN|HATCH[\s_\-]*COVER|SO[\s_\-]*DO[\s_\-]*(?:XEP|HAM)[\s_\-]*HANG|(?:^|[^A-Z0-9])STOWAGE(?:$|[^A-Z0-9]))"),
    ("MATES_RECEIPT", r"(?:MATE'?S?[\s_\-]*RECEIPT|BIEN[\s_\-]*LAI[\s_\-]*THUYEN[\s_\-]*PHO)"),
    ("ANCHORAGE_REQ", r"(?:ANCHORAGE[\s_\-]*(?:REQ|REQUEST|APP|APPLICATION)|XIN[\s_\-]*NEO|CONG[\s_\-]*VAN[\s_\-]*NEO|DE[\s_\-]*NGHI[\s_\-]*NEO)"),
    ("BERTH_PILOT_TUG_REQ", r"(?:YEU[\s_\-]*CAU[\s_\-]*(?:CAU|TAU)[\s_\-]*BEN|BERTH[\s_\-]*(?:PILOT|TUG|APP|REQ)\w*|PILOTAGE[\s_\-]*(?:ORDER|REQUEST)|INWARD[\s_\-]*PILOTAGE|ORDER[\s_\-]*HOA[\s_\-]*TIEU|PHIEU[\s_\-]*DAT[\s_\-]*HOA[\s_\-]*TIEU|TUGBOAT[\s_\-]*ORDER)"),
    ("VOYAGE_MEMO", r"(?:VOYAGE[\s_\-]*MEMO|HANH[\s_\-]*TRINH)"),
    ("LAST_PORT_CLEARANCE", r"(?:(?:LAST[\s_\-]*)?PORT[\s_\-]*CLEARANCE|ROI[\s_\-]*CANG)"),
    ("GENERAL_DECL", r"(?:GENERAL[\s_\-]*DECL(?:ARATION)?|IMO[\s_\-]*FAL[\s_\-]*FORM[\s_\-]*1|BAN[\s_\-]*KHAI[\s_\-]*CHUNG)"),
    ("VN_DECLARATION", r"(?:VIETNAM[\s_\-]*DECLARATION|DECLARATION[\s_\-]*FORM|TO[\s_\-]*KHAI)"),
    ("CREW_DOCS", r"(?:CREW[\s_\-]*(?:DOCS|DOCUMENTS?|CERT(?:IFICATE)?S?|LICENSES?)|PASSPORT|GMDSS|WATCHKEEPING|SECURITY[\s_\-]*AWARENESS|COC[\s_\-]*COE|COE[\s_\-]*COC|(?:^|[^A-Z0-9])(?:COE|COC|GOC|SSO)(?:$|[^A-Z0-9]))"),
    ("LIST_OF_CERTS", r"(?:LIST[\s_\-]*(?:OF[\s_\-]*)?CERT(?:IFICATE)?S?|CERT(?:IFICATE)?[\s_\-]*LIST|PRE[\s_\-]*ARRIVAL[\s_\-]*DOCS)"),
    ("SHIPS_CERTS", r"(?:SHIP'?S?[\s_\-]*CERT(?:IFICATE)?S?|REGISTRY[\s_\-]*CERT|SAFETY[\s_\-]*MANAGEMENT|TONNAGE|LOAD[\s_\-]*LINE)"),
    ("ARRIVAL_DRAFT", r"(?:(?:ESTIMATED[\s_\-]*)?ARRIVAL[\s_\-]*DRAFT|MON[\s_\-]*NUOC)"),
    ("ROB", r"(?:REMAINING[\s_\-]*ON[\s_\-]*BOARD|BUNKER[\s_\-]*ROB|FO[\s_\-]*DO[\s_\-]*FW|(?:^|[^A-Z0-9])ROB(?:$|[^A-Z0-9]))"),
]

# Mục liệt kê hồ sơ đính kèm ở cuối trang 1 -> cắt bỏ khỏi Vùng 3 để không phân loại nhầm
_ATTACHMENT_SECTION_CUTOFF_RE = re.compile(
    r"(?:TINH\s+TRANG\s+HO\s+SO|HO\s+SO\s+DINH\s+KEM|DANH\s+MUC\s+HO\s+SO|"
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


def normalize_extracted_text(text: str) -> str:
    """Chuẩn hóa khoảng trắng đặc biệt (\\xa0), dấu nháy Unicode (’‘) và dấu gạch ngang (–—)."""
    if not text:
        return ""
    text = text.replace("\xa0", " ").replace("\u200b", "")
    text = text.replace("\u2018", "'").replace("\u2019", "'").replace("\u02bc", "'")
    text = re.sub(r"[\xad\u2010\u2011\u2012\u2013\u2014\u2212]", "-", text)
    return text


def normalize_vessel_name(name: str) -> str:
    """
    Chuẩn hóa tên tàu:
    - Khử dấu tiếng Việt, IN HOA.
    - Xóa bỏ tiền tố tàu biển (M/V, MV, M.V., M/T, MT, S/S, SS, VESSEL, SHIP, TAU).
    - Xóa dấu câu dư thừa & gom khoảng trắng.
    VD: 'M/V Hải An 01', 'MV HAI AN 01', 'Tàu Hải An 01' -> 'HAI AN 01'
    """
    if not name:
        return ""
    norm = strip_accents(normalize_extracted_text(name))
    norm = re.sub(r"[^A-Z0-9\s]", " ", norm)
    norm = re.sub(r"\s+", " ", norm).strip()
    prefix_re = re.compile(r"^(?:M\s+V|MV|M\s+T|MT|S\s+S|SS|VESSEL|SHIP|TAU)\s+")
    while True:
        updated = prefix_re.sub("", norm).strip()
        if updated == norm:
            break
        norm = updated
    return norm


def normalize_vessel_name_for_compare(name: str) -> str:
    """Giữ tên hàm cũ để tương thích ngược với các module khác nếu gọi tới."""
    return normalize_vessel_name(name)


def is_same_vessel(vessel_in_file: str, current_vessel: str) -> bool:
    """So khớp hai tên tàu sau khi đã chuẩn hóa."""
    v1 = normalize_vessel_name(vessel_in_file)
    v2 = normalize_vessel_name(current_vessel)
    if not v1 or not v2:
        return False
    return v1 == v2


def _contains_token_with_boundary(text: str, token: str) -> bool:
    """Kiểm tra từ khóa theo ranh giới không phải chữ-số."""
    escaped = re.escape(token)
    pattern = rf"(?:^|[^A-Z0-9]){escaped}(?:$|[^A-Z0-9])"
    return bool(re.search(pattern, text))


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
            cleaned_cells = [re.sub(r"\s+", " ", c).strip() for c in cells if c.strip()]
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


def extract_document_parts(file_path: str, ext: str = "") -> Dict[str, Any]:
    """
    Trích xuất có cấu trúc phục vụ cả Phân loại Theo Vùng lẫn Kiểm tra Tên tàu:
    - page1_clean: CHỈ nội dung Trang 1 sạch (không lặp dòng) để chia Vùng 1 & Vùng 3 chính xác.
    - first_page_text: Trang 1 + dòng ghép bảng biểu (xem trước & tương thích ngược).
    - full_text: Tối đa 3 trang PDF / toàn bộ Word / toàn bộ sheet Excel (dùng kiểm tra tên tàu).
    - raw_char_count: Tổng ký tự thô để phát hiện PDF scan không có lớp văn bản (< 20 ký tự).
    """
    use_ext = (ext or os.path.splitext(file_path)[1]).lower()
    page1_clean = ""
    first_page_text = ""
    full_text = ""
    raw_char_count = 0

    if use_ext == ".pdf":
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
        raw_char_count = len("".join(raw_parts).strip())

    elif use_ext == ".docx":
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
        raw_char_count = len(full_text)

    elif use_ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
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
        raw_char_count = len(full_text)

    return {
        "page1_clean": page1_clean,
        "first_page_text": first_page_text,
        "full_text": full_text,
        "raw_char_count": raw_char_count,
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
    parts = extract_document_parts(file_path, ".docx")
    return parts["first_page_text"], parts["full_text"]


def extract_text_from_excel(file_path: str, max_rows_per_sheet: int = 80) -> Tuple[str, str]:
    """Đọc tối đa max_rows_per_sheet dòng đầu của các sheet Excel (.xlsx), nối ô bằng ': '."""
    if max_rows_per_sheet == 80:
        parts = extract_document_parts(file_path, ".xlsx")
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
    """Hàm hợp nhất trích xuất văn bản + bảng biểu theo định dạng (.pdf, .docx, .xlsx)."""
    parts = extract_document_parts(file_path, ext)
    return parts["first_page_text"], parts["full_text"]


# ==================== PHÂN LOẠI 21 MÃ CHỨNG TỪ THEO VÙNG TRỌNG SỐ ====================

def _split_page1_zones(page1_clean: str) -> Tuple[List[str], List[str]]:
    """
    Tách Trang 1 thành Vùng 1 (Tiêu đề Trang 1: 15 dòng đầu hoặc 35% ký tự đầu)
    và Vùng 3 (Thân Trang 1 — tự động cắt bỏ các mục 'Tình trạng hồ sơ', 'Đang bổ sung',
    'Attachments', 'Pre-Arrival list' để tránh nhận diện nhầm tên chứng từ liệt kê).
    """
    if not page1_clean or not page1_clean.strip():
        return [], []

    raw_lines = [ln.strip() for ln in normalize_extracted_text(page1_clean).splitlines() if ln.strip()]
    if not raw_lines:
        return [], []

    # Cắt bỏ mục liệt kê hồ sơ / đính kèm nếu xuất hiện sau phần đầu trang (>= dòng thứ 4)
    cutoff_idx = len(raw_lines)
    for idx, ln in enumerate(raw_lines):
        if idx >= 4 and _ATTACHMENT_SECTION_CUTOFF_RE.search(strip_accents(ln)):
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
        # Luôn bảo đảm giữ ít nhất 3 dòng tiêu đề đầu tiên nếu tài liệu ngắn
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
        if re.search(r"(?:XIN\s+NEO|DE\s+NGHI\s+NEO|XIN\s+PHEP\s+NEO|ANCHORAGE\s+(?:APPLICATION|REQUEST)|PERMISSION\s+TO\s+ANCHOR)", line_unacc):
            return False
        if re.match(r"^[\-•\*]?\s*(?:ANCHORAGE|VI\s+TRI\s+NEO|NEO\s+DAU)\s*[:\|=]", line_unacc):
            return True
        return False

    if doc_type == "BILL_OF_LADING":
        if any(tok in line_unacc for tok in ("AUTHORIZATION", "AUTHORITY", "UY QUYEN", "DONG DAU", "SHIPPING INSTRUCTION", "LAP VAN DON")):
            return True
        return False

    if doc_type in ("ARRIVAL_DRAFT", "ROB"):
        # Nếu cùng dòng có phân cách bảng/nhãn (:, |, =) KÈM số đo hoặc từ khóa trường dữ liệu -> dòng thông số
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
        # Dòng kiểu "Arrival Draft: 9.5" / "Arrival Draft | TBA" / "ROB on Arrival | 450"
        if re.search(r"[:\|=]\s*(?:\d|TBA|TBN|NIL|NONE|N/?A\b)", line_unacc):
            return True
        return False

    return False


def _find_keyword_pos(ln_upper: str, ln_unacc: str, kw: str) -> int:
    """Tìm vị trí từ khóa trong dòng, bắt buộc ranh giới từ cho mã viết tắt ngắn (COC, COE, GOC, SSO, PASSPORT...)."""
    kw_upper = kw.upper()
    kw_unacc = strip_accents(kw_upper)
    if len(kw_unacc) <= 4 or kw_unacc in ("PASSPORT", "GMDSS", "WATCHKEEPING"):
        m = re.search(rf"(?:^|[^A-Z0-9]){re.escape(kw_upper)}(?:$|[^A-Z0-9])", ln_upper)
        if m:
            return m.start()
        m2 = re.search(rf"(?:^|[^A-Z0-9]){re.escape(kw_unacc)}(?:$|[^A-Z0-9])", ln_unacc)
        return m2.start() if m2 else -1
    pos = ln_upper.find(kw_upper)
    if pos >= 0:
        return pos
    return ln_unacc.find(kw_unacc)


def classify_document(
    first_page_text: str,
    original_filename: str,
    full_text: str = "",
    page1_clean: Optional[str] = None,
) -> Tuple[str, str, str]:
    """
    Phân loại chứng từ theo Vùng Trọng Số (Zone-Weighted Scoring):
    - Vùng 1 (Tiêu đề Trang 1: 15 dòng đầu hoặc 35% ký tự đầu Trang 1): +100 điểm
    - Vùng 2 (Tên file gốc): +40 điểm
    - Vùng 3 (Thân Trang 1, ĐÃ CẮT bỏ Trang 2 & mục đính kèm/đang bổ sung): +10 điểm
    - Chọn mã có tổng điểm cao nhất nếu >= 30 điểm; dưới 30 điểm -> UNCLASSIFIED.
    """
    ext = os.path.splitext(original_filename or "")[1].lower()
    is_excel = ext in (".xlsx", ".xlsm", ".xltx", ".xltm", ".xls")

    # Tuyệt đối KHÔNG quét Trang 2+ (full_text) để phân loại chứng từ
    page1_src = page1_clean if page1_clean is not None else (first_page_text or "")
    zone1_lines, zone3_lines = _split_page1_zones(page1_src)

    scores: Dict[str, int] = {}
    best_kw: Dict[str, str] = {}
    zone1_line_pos: Dict[str, int] = {}
    zone1_char_pos: Dict[str, int] = {}
    has_zone1_hit: Dict[str, bool] = {}
    has_content_hit: Dict[str, bool] = {}

    def _add_score(
        dt: str,
        pts: int,
        kw_label: str,
        is_content: bool,
        z1_line_idx: int = 99999,
        z1_offset: int = 999999,
    ) -> None:
        scores[dt] = scores.get(dt, 0) + pts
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

    # ---- VÙNG 1: TIÊU ĐỀ TRANG 1 (+100 điểm mỗi loại chứng từ) ----
    if zone1_lines:
        z1_pairs = [(idx, ln.upper(), strip_accents(ln)) for idx, ln in enumerate(zone1_lines)]
        for doc_type, keywords in ANCHOR_KEYWORDS_PRIMARY:
            best_match: Optional[Tuple[int, int, str]] = None
            for idx, ln_upper, ln_unacc in z1_pairs:
                if _is_field_or_spec_line(doc_type, ln_unacc):
                    continue
                for kw in keywords:
                    pos = _find_keyword_pos(ln_upper, ln_unacc, kw)
                    if pos >= 0:
                        cand_pair = (idx, pos, kw)
                        if best_match is None or cand_pair[:2] < best_match[:2]:
                            best_match = cand_pair
            if best_match is not None:
                _add_score(
                    doc_type,
                    100,
                    best_match[2],
                    is_content=True,
                    z1_line_idx=best_match[0],
                    z1_offset=best_match[1],
                )

        if is_excel and "LIST_OF_CERTS" not in has_zone1_hit:
            for idx, _, ln_unacc in z1_pairs:
                if "CERT" in ln_unacc or "CHUNG NHAN" in ln_unacc or "PRE ARRIVAL" in ln_unacc:
                    _add_score(
                        "LIST_OF_CERTS",
                        100,
                        "Excel Certificate List",
                        is_content=True,
                        z1_line_idx=idx,
                        z1_offset=0,
                    )
                    break

    # ---- VÙNG 2: TÊN FILE GỐC (+40 điểm mỗi loại chứng từ) ----
    base_name = os.path.splitext(original_filename or "")[0]
    upper_name = normalize_extracted_text(base_name).upper()
    unaccented_name = strip_accents(normalize_extracted_text(base_name))
    matched_z2 = set()

    if is_excel and re.search(r"CERT|CHUNG[\s_\-]*NHAN|PRE[\s_\-]*ARRIVAL", unaccented_name):
        if not re.search(r"STOWAGE|MANIFEST|CREW|ROB|DRAFT", unaccented_name):
            _add_score("LIST_OF_CERTS", 40, f"Filename Excel: {base_name}", is_content=False)
            matched_z2.add("LIST_OF_CERTS")

    for doc_type, keywords in ANCHOR_KEYWORDS_PRIMARY:
        if doc_type in matched_z2:
            continue
        if "LOA_BL_AUTH" in matched_z2 and doc_type in ("LOA", "BILL_OF_LADING"):
            continue
        for kw in keywords:
            if doc_type == "CREW_DOCS" and strip_accents(kw) in ("COC", "COE", "GOC", "SSO"):
                continue
            kw_norm = re.escape(kw.upper()).replace(r"\ ", r"[\s_\-\.]*")
            kw_unacc_norm = re.escape(strip_accents(kw)).replace(r"\ ", r"[\s_\-\.]*")
            if re.search(kw_norm, upper_name, re.IGNORECASE) or re.search(kw_unacc_norm, unaccented_name, re.IGNORECASE):
                _add_score(doc_type, 40, f"Filename: {kw}", is_content=False)
                matched_z2.add(doc_type)
                break

    for doc_type, pattern in FILENAME_FALLBACK_PATTERNS:
        if doc_type in matched_z2:
            continue
        if "LOA_BL_AUTH" in matched_z2 and doc_type in ("LOA", "BILL_OF_LADING"):
            continue
        m = re.search(pattern, upper_name, re.IGNORECASE) or re.search(pattern, unaccented_name, re.IGNORECASE)
        if m:
            _add_score(doc_type, 40, f"Filename: {m.group(0)}", is_content=False)
            matched_z2.add(doc_type)

    # ---- VÙNG 3: THÂN TRANG 1 (+10 điểm, đã cắt bỏ Trang 2 & mục đính kèm) ----
    if zone3_lines:
        z3_pairs = [(idx, ln.upper(), strip_accents(ln)) for idx, ln in enumerate(zone3_lines)]
        for doc_type, keywords in ANCHOR_KEYWORDS_PRIMARY:
            # Cầu bến/Hoa tiêu & Xin neo chỉ phân loại khi nằm ở Vùng 1 (Tiêu đề) hoặc Vùng 2 (Tên file)
            if doc_type in ("BERTH_PILOT_TUG_REQ", "ANCHORAGE_REQ"):
                continue
            matched_kw_z3: Optional[str] = None
            for _, ln_upper, ln_unacc in z3_pairs:
                if _is_field_or_spec_line(doc_type, ln_unacc):
                    continue
                for kw in keywords:
                    # Tránh chữ "vận đơn" hoặc mã đơn ngắn (PASSPORT/COC/COE/GOC/SSO) kích hoạt nhầm trong thân file khác
                    if doc_type == "BILL_OF_LADING" and strip_accents(kw) == "VAN DON":
                        continue
                    if doc_type == "CREW_DOCS" and strip_accents(kw) in ("PASSPORT", "COC", "COE", "GOC", "SSO"):
                        continue
                    if _find_keyword_pos(ln_upper, ln_unacc, kw) >= 0:
                        matched_kw_z3 = kw
                        break
                if matched_kw_z3:
                    break
            if matched_kw_z3:
                _add_score(doc_type, 10, matched_kw_z3, is_content=True)

        if is_excel and "LIST_OF_CERTS" not in scores:
            for _, _, ln_unacc in z3_pairs:
                if "CERT" in ln_unacc or "CHUNG NHAN" in ln_unacc or "PRE ARRIVAL" in ln_unacc:
                    _add_score("LIST_OF_CERTS", 10, "Excel Certificate List", is_content=True)
                    break

    if not scores:
        return "UNCLASSIFIED", "UNCLASSIFIED", ""

    order_index = {dt: idx for idx, (dt, _) in enumerate(ANCHOR_KEYWORDS_PRIMARY)}
    best_doc_type = max(
        scores.keys(),
        key=lambda dt: (
            scores[dt],
            1 if has_zone1_hit.get(dt) else 0,
            -zone1_line_pos.get(dt, 99999),
            -zone1_char_pos.get(dt, 999999),
            -order_index.get(dt, 999),
        ),
    )

    if scores[best_doc_type] < 30:
        return "UNCLASSIFIED", "UNCLASSIFIED", ""

    method = "ZONE_SCORING" if has_content_hit.get(best_doc_type) else "FILENAME_FALLBACK"
    return best_doc_type, method, best_kw.get(best_doc_type, best_doc_type)


# ==================== KIỂM TRA TÊN TÀU STRICT 2 NGUỒN + POSITIVE-FIRST ====================

# Nguồn A: Chỉ khớp nhãn tên tàu rõ ràng (hỗ trợ nhãn song ngữ kiểu "Tên tàu (Vessel Name) | MV ONE")
_STRICT_LABEL_VESSEL_RE = re.compile(
    r"(?<!TYPE\s)(?<!LOAI\s)(?<!CHU\s)(?<!MASTER\s)(?<!AGENT\s)(?<!OWNER\s)(?<!PORT\s)(?<!CARGO\s)"
    r"(?:TEN\s+TAU|VESSEL(?:'S)?\s+NAME|NAME\s+OF\s+(?:THE\s+)?(?:SHIP|VESSEL)|SHIP(?:'S)?\s+NAME|"
    r"M\s*/?\s*V\.?\s+NAME|VSL(?:\s+NAME)?)"
    r"(?:[ \t]*\r?\n?[ \t]*\([^\)\n]{1,40}\))?"
    r"(?:[ \t]*[:\-–\|=][ \t]*|[ \t]*\r?\n[ \t]*|[ \t]{2,})"
    r"([A-Z0-9][A-Z0-9 \t\.\-\/]{1,45})"
)

_VESSEL_STOP_LOOKAHEAD = (
    r"(?=(?:[ \t]*(?:\r?\n|,|;|\||:|\(|\)|\-|–|/|$|[ \t]{2,}"
    r"|\b(?:VOY|VOYAGE|IMO|MMSI|FLAG|ETA|ETD|PORT|CALL|AT|ARRIV\w*|BERTH|FROM|TO|"
    r"WILL|IS|WAS|ARE|HAS|ON|OF|FOR|IN|AND|WITH|BY|AS|UPON|DURING|UNDER|SHALL|"
    r"HEREBY|CONFIRM\w*|DECLAR\w*|SUBMIT\w*|REQUEST\w*|CERTIF\w*|SIGN\w*|DATED|"
    r"SE|DANG|CAP|DEN|ROI|CANG|QUOC|LOAI|DA|TREN|DU|KIEN|VA|CUA|TAI|VE|CHO|VAO|RA|LA|CO|"
    r"XAC\s+NHAN|KY\s+TEN|THONG\s+BAO|XIN\s+THONG\s+BAO|KINH\s+CHUYEN)\b)))"
)

# Nguồn B1: Tiền tố tàu biển quốc tế (M/V, MV, M.V., M/T, MT) kèm tên viết liền sau khoảng trắng
_STRICT_PREFIX_VESSEL_RE = re.compile(
    r"(?<![A-Z0-9])(?:M\s*/\s*V\.?|M\.V\.?|MV|M\s*/\s*T\.?|M\.T\.?|MT)[ \t]+"
    r"([A-Z][A-Z0-9 \.\-]{1,35}?)"
    + _VESSEL_STOP_LOOKAHEAD
)

# Nguồn B2: Ngữ cảnh chỉ huy tàu trực tiếp ("Thuyền trưởng tàu ...", "Master of ...")
_CONTEXT_VESSEL_RE = re.compile(
    r"(?<![A-Z0-9])(?:THUYEN\s+TRUONG\s+TAU|MASTER\s+OF(?:\s+(?:THE\s+)?(?:VESSEL|SHIP))?)[ \t]+"
    r"((?:(?:M\s*/\s*V\.?|M\.V\.?|MV|M\s*/\s*T\.?|M\.T\.?|MT)[ \t]+)?[A-Z][A-Z0-9 \.\-]{1,35}?)"
    + _VESSEL_STOP_LOOKAHEAD
)

_TRAILING_FIELD_SPLIT_RE = re.compile(
    r"\s+(?:\d+\.\s*)?(?:VOYAGE\s*NO|VOYAGE|VOY|ETA|ETD|PORT\s+OF|PORT|CALL\s+SIGN|"
    r"IMO\s*(?:NO|NUMBER)?|MMSI|FLAG|NATIONALITY|QUOC\s+TICH|SO\s+IMO|HO\s+HIEU|LOAI\s+TAU|LOAI\s+HANG|"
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
    - Nguồn A: Nhãn tường minh (Tên tàu (Vessel Name), Vessel Name, Name of Ship, Ship's Name...).
    - Nguồn B: Tiền tố tàu biển (M/V, MV, M/T, MT) hoặc ngữ cảnh (Thuyền trưởng tàu..., Master of...).
    Tuyệt đối KHÔNG dùng regex bắt lỏng lẻo theo chữ 'Tàu ...' tránh bắt nhầm 'Vung Tau Pilot Station'.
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

    # Nguồn A: Nhãn tên tàu tường minh (ưu tiên cao nhất)
    for m in _STRICT_LABEL_VESSEL_RE.finditer(upper_lines_txt):
        _add(m.group(1))

    # Nguồn B1: Tiền tố tàu biển hàng hải (M/V, MV, M/T, MT)
    for m in _STRICT_PREFIX_VESSEL_RE.finditer(upper_lines_txt):
        prefix_word = m.group(0).split()[0].rstrip(".")
        if prefix_word == "MT":
            before = upper_lines_txt[max(0, m.start() - 18) : m.start()]
            if re.search(r"(?:\d[\s.,]*|FO\s+|DO\s+|FW\s+)$", before):
                continue
        _add(m.group(0))

    # Nguồn B2: Ngữ cảnh chỉ huy tàu trực tiếp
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


def _is_candidate_compatible_with_target(cand_norm: str, target_norm: str) -> bool:
    """
    Xác định ứng viên có khớp với tên tàu mục tiêu hay xung đột:
    - Khớp chính xác sau normalize_vessel_name -> Compatible (True).
    - Nếu một bên là 'BINH HOA' và bên kia 'BINH HOA 02' hay 'EVER GIVEN' -> Conflict (False).
    """
    if not cand_norm or not target_norm:
        return False
    if cand_norm == target_norm:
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
    - Trường hợp 1 (Khớp dương tính ưu tiên): Nếu có >= 1 ứng viên từ Nguồn A/B khớp tên tàu mục tiêu -> ĐẠT NGAY LẬP TỨC.
    - Trường hợp 2 (Sai tàu rõ ràng): Nếu không có ứng viên nào khớp VÀ có ứng viên hợp lệ khác tên tàu mục tiêu -> WRONG_VESSEL.
    - Trường hợp 3 (Fail-Closed khi Nguồn A/B không trích xuất được): Kiểm tra tên tàu mục tiêu có xuất hiện
      trong ngữ cảnh hợp lệ (hoặc trong tên file nếu là PDF scan ảnh < 20 ký tự); nếu không -> UNVERIFIED_VESSEL.
    """
    target_norm = normalize_vessel_name(current_vessel_name)
    text_stripped = (full_text or "").strip()

    norm_full_text = re.sub(r"[^A-Z0-9\s]", " ", strip_accents(normalize_extracted_text(text_stripped)))
    norm_full_text = re.sub(r"\s+", " ", norm_full_text).strip()

    norm_filename = re.sub(
        r"[^A-Z0-9\s]",
        " ",
        strip_accents(normalize_extracted_text(os.path.splitext(original_filename or "")[0])),
    )
    norm_filename = re.sub(r"\s+", " ", norm_filename).strip()

    target_found_in_filename = _whole_phrase_in(target_norm, norm_filename) if target_norm else False
    candidates = extract_vessel_candidates(text_stripped)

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

    # Trường hợp 1 (Positive-First): Có nhãn/tiền tố khớp đúng tên tàu mục tiêu -> ĐẠT ngay lập tức
    if matching_candidates:
        return {
            "detected_vessel_name": matching_candidates[0],
            "is_wrong_vessel": 0,
            "error_code": "",
            "error_message": "",
            "target_found_in_text": True,
        }

    # Trường hợp 2 (Sai tàu rõ ràng): Nguồn A/B trích xuất được tàu khác hợp lệ (không nằm trong blacklist)
    if conflicting_candidates:
        detected = conflicting_candidates[0]
        return {
            "detected_vessel_name": detected,
            "is_wrong_vessel": 1,
            "error_code": "WRONG_VESSEL",
            "error_message": f"Cảnh báo: Nội dung file ghi tàu {detected}, không khớp với tàu {current_vessel_name}!",
            "target_found_in_text": False,
        }

    # Trường hợp 3: Nguồn A/B không trích xuất được ứng viên nào -> Kiểm tra dự phòng Fail-Closed
    effective_raw_chars = raw_char_count if raw_char_count is not None else len(text_stripped)
    is_scan_pdf = effective_raw_chars < 20

    if is_scan_pdf:
        if target_found_in_filename:
            return {
                "detected_vessel_name": current_vessel_name,
                "is_wrong_vessel": 0,
                "error_code": "",
                "error_message": "",
                "target_found_in_text": False,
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
        }

    # Với tên tàu đơn ngắn dễ trùng từ tiếng Anh thông dụng (VD: "ONE"), bắt buộc xuất hiện dạng IN HOA
    if target_norm in _AMBIGUOUS_SINGLE_WORD_VESSELS:
        target_found_in_text = _exact_uppercase_word_in(target_norm, text_stripped)
    else:
        target_found_in_text = _whole_phrase_in(target_norm, norm_full_text) if target_norm else False

    if target_found_in_text:
        return {
            "detected_vessel_name": current_vessel_name,
            "is_wrong_vessel": 0,
            "error_code": "",
            "error_message": "",
            "target_found_in_text": True,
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
    }


def parse_and_validate_file(
    file_path: str,
    original_filename: str,
    current_vessel_name: str,
    forced_doc_type: str = "",
) -> Dict[str, Any]:
    """
    Hàm tổng hợp xử lý 1 file (.pdf, .xlsx, .docx):
    1. Trích xuất phân tách Trang 1 sạch & Toàn văn bảng biểu (3 trang đầu PDF / Word / Excel).
    2. Phân loại tự động theo Vùng Trọng Số (+100 Vùng 1, +40 Vùng 2, +10 Vùng 3) hoặc UNCLASSIFIED.
    3. Kiểm tra chéo tên tàu Strict 2-Source Positive-First & Fail-Closed (WRONG_VESSEL / UNVERIFIED_VESSEL).
    """
    ext = os.path.splitext(original_filename or file_path)[1].lower()
    parts = extract_document_parts(file_path, ext)
    first_page_text = parts["first_page_text"]
    page1_clean = parts["page1_clean"]
    full_text = parts["full_text"]
    raw_char_count = parts["raw_char_count"]

    if forced_doc_type and forced_doc_type != "UNCLASSIFIED":
        doc_type = forced_doc_type
        detected_method = "MANUAL_1CLICK"
        detected_keyword = f"Manual: {forced_doc_type}"
    else:
        doc_type, detected_method, detected_keyword = classify_document(
            first_page_text=first_page_text,
            original_filename=original_filename,
            full_text=full_text,
            page1_clean=page1_clean,
        )

    vessel_check = verify_vessel_in_document(
        full_text=full_text or first_page_text,
        original_filename=original_filename,
        current_vessel_name=current_vessel_name,
        raw_char_count=raw_char_count,
    )

    is_wrong_vessel = vessel_check["is_wrong_vessel"]
    error_code = vessel_check["error_code"]
    error_message = vessel_check["error_message"]

    if doc_type == "UNCLASSIFIED":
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

    return {
        "doc_type": doc_type,
        "detected_method": detected_method,
        "detected_keyword": detected_keyword,
        "detected_vessel_name": vessel_check["detected_vessel_name"],
        "is_wrong_vessel": is_wrong_vessel,
        "error_code": error_code,
        "error_message": error_message,
        "extracted_count": 0,
        "extracted_codes": [],
        "extracted_text_preview": preview_text,
    }
