import os
import re
import sys
import warnings
import unicodedata
from typing import Dict, Any, List, Tuple

warnings.filterwarnings("ignore", category=FutureWarning)
import fitz  # PyMuPDF
import openpyxl
import docx  # python-docx


# 10 chứng từ Pre-Arrival chuẩn quốc tế (tầng 1: cụm từ khóa đa từ đặc hiệu; tầng 2: từ khóa ngắn có ranh giới từ)
ANCHOR_KEYWORDS_PRIMARY: List[Tuple[str, List[str]]] = [
    ("SHIP_PARTICULARS", ["SHIP'S PARTICULARS", "SHIP PARTICULARS", "THÔNG TIN TÀU"]),
    ("LOA", ["LETTER OF APPOINTMENT", "LETTER APPOINTMENT", "ỦY QUYỀN ĐẠI LÝ", "GIẤY ỦY QUYỀN ĐẠI LÝ"]),
    ("SI", ["SHIPPING INSTRUCTIONS", "SHIPPING INSTRUCTION"]),
    (
        "CREW_LIST",
        [
            "CREW LIST",
            "CREW EFFECT",
            "IMO FAL FORM 5",
            "IMO FAL FORM 4",
            "DANH SÁCH THUYỀN VIÊN",
            "BẢN KHAI HÀNH LÝ",
        ],
    ),
    (
        "SPECIAL_DECLARATION",
        ["DANH MỤC ĐẶC BIỆT", "ARMS AND AMMUNITION", "SHIP'S STORES", "VŨ KHÍ", "TIỀN MẶT"],
    ),
    (
        "HEALTH_DECLARATION",
        ["MARITIME DECLARATION OF HEALTH", "DECLARATION OF HEALTH", "KIỂM DỊCH Y TẾ", "Y TẾ TÀU"],
    ),
    ("NOA", ["NOTICE OF ARRIVAL", "THÔNG BÁO TÀU ĐẾN"]),
    ("STOWAGE_PLAN", ["STOWAGE PLAN", "HOLD PLAN", "HATCH COVER", "SƠ ĐỒ XẾP HÀNG", "SƠ ĐỒ HẦM HÀNG"]),
    ("CARGO_MANIFEST", ["CARGO MANIFEST", "LƯỢC KHAI HÀNG HÓA"]),
    ("BILL_OF_LADING", ["BILL OF LADING", "OCEAN BILL", "VẬN ĐƠN ĐƯỜNG BIỂN", "VẬN ĐƠN"]),
]

ANCHOR_KEYWORDS_SECONDARY: List[Tuple[str, List[str]]] = [
    ("SHIP_PARTICULARS", ["PARTICULARS"]),
    ("LOA", ["LOA"]),
    ("NOA", ["NOA"]),
    ("SPECIAL_DECLARATION", ["CURRENCY"]),
    ("CARGO_MANIFEST", ["MANIFEST"]),
]

# Danh sách tổng hợp (tương thích ngược)
ANCHOR_KEYWORDS: List[Tuple[str, List[str]]] = [
    (
        doc_type,
        kws + next((sk for st, sk in ANCHOR_KEYWORDS_SECONDARY if st == doc_type), []),
    )
    for doc_type, kws in ANCHOR_KEYWORDS_PRIMARY
]

# Từ khóa dự phòng (Fallback) khi quét tên file gốc nếu nội dung không khớp
FILENAME_FALLBACK_PATTERNS: List[Tuple[str, str]] = [
    ("SHIP_PARTICULARS", r"(?:SHIP'?S?[\s_\-]*PARTICULARS|THONG[\s_\-]*TIN[\s_\-]*TAU|(?:^|[^A-Z0-9])PARTICULARS(?:$|[^A-Z0-9]))"),
    ("LOA", r"(?:LETTER[\s_\-]*(?:OF[\s_\-]*)?APPOINTMENT|UY[\s_\-]*QUYEN|(?:^|[^A-Z0-9])LOA(?:$|[^A-Z0-9]))"),
    ("SI", r"(?:SHIPPING[\s_\-]*INSTRUCTIONS?|(?:^|[^A-Z0-9])SI(?:$|[^A-Z0-9]))"),
    (
        "CREW_LIST",
        r"(?:CREW[\s_\-]*(?:LIST|EFFECT)|IMO[\s_\-]*FAL[\s_\-]*FORM[\s_\-]*[45]|THUYEN[\s_\-]*VIEN|HANH[\s_\-]*LY|(?:^|[^A-Z0-9])CREW(?:$|[^A-Z0-9]))",
    ),
    (
        "SPECIAL_DECLARATION",
        r"(?:SPECIAL[\s_\-]*DECLARATION|DANH[\s_\-]*MUC[\s_\-]*DAC[\s_\-]*BIET|ARMS[\s_\-]*(?:AND[\s_\-]*)?AMMUNITION|SHIP'?S?[\s_\-]*STORES|VU[\s_\-]*KHI|(?:^|[^A-Z0-9])CURRENCY(?:$|[^A-Z0-9]))",
    ),
    (
        "HEALTH_DECLARATION",
        r"(?:(?:MARITIME[\s_\-]*)?DECLARATION[\s_\-]*OF[\s_\-]*HEALTH|KIEM[\s_\-]*DICH[\s_\-]*Y[\s_\-]*TE|Y[\s_\-]*TE[\s_\-]*TAU|(?:^|[^A-Z0-9])HEALTH(?:$|[^A-Z0-9]))",
    ),
    ("NOA", r"(?:NOTICE[\s_\-]*OF[\s_\-]*ARRIVAL|THONG[\s_\-]*BAO[\s_\-]*TAU[\s_\-]*DEN|(?:^|[^A-Z0-9])NOA(?:$|[^A-Z0-9]))"),
    (
        "STOWAGE_PLAN",
        r"(?:STOWAGE[\s_\-]*PLAN|HOLD[\s_\-]*PLAN|HATCH[\s_\-]*COVER|SO[\s_\-]*DO[\s_\-]*(?:XEP|HAM)[\s_\-]*HANG|(?:^|[^A-Z0-9])STOWAGE(?:$|[^A-Z0-9]))",
    ),
    ("CARGO_MANIFEST", r"(?:CARGO[\s_\-]*MANIFEST|LUOC[\s_\-]*KHAI|(?:^|[^A-Z0-9])MANIFEST(?:$|[^A-Z0-9]))"),
    ("BILL_OF_LADING", r"(?:BILL[\s_\-]*OF[\s_\-]*LADING|OCEAN[\s_\-]*BILL|VAN[\s_\-]*DON|(?:^|[^A-Z0-9])B[_\-]?L(?:$|[^A-Z0-9]))"),
]


def sanitize_token(text: str) -> str:
    """Chuẩn hóa chuỗi để đặt tên file chuẩn an toàn."""
    if not text:
        return "UNKNOWN"
    cleaned = re.sub(r"[^\w\-]", "_", text.strip())
    cleaned = re.sub(r"_+", "_", cleaned).strip("_")
    return cleaned.upper() if cleaned else "UNKNOWN"


def build_standardized_filename(doc_type: str, vessel_name: str, seq_num: int = 1, ext: str = ".pdf") -> str:
    """
    Quy tắc đặt tên file chuẩn rút gọn:
    - File thứ nhất (seq_num == 1): [{LOAI_GIAY_TO}]_{Ten_Tau}.{ext}
      Ví dụ: [CARGO_MANIFEST]_MV_BINH_HOA.pdf
    - File thứ 2 trở đi cùng loại & cùng định dạng (seq_num >= 2): [{LOAI_GIAY_TO}]_{Ten_Tau}_({seq_num}).{ext}
      Ví dụ: [CARGO_MANIFEST]_MV_BINH_HOA_(2).pdf
    """
    clean_ext = ext if ext.startswith(".") else f".{ext}"
    clean_vessel = sanitize_token(vessel_name)
    clean_type = sanitize_token(doc_type)
    if seq_num <= 1:
        return f"[{clean_type}]_{clean_vessel}{clean_ext.lower()}"
    return f"[{clean_type}]_{clean_vessel}_({seq_num}){clean_ext.lower()}"


def strip_accents(text: str) -> str:
    """Loại bỏ dấu tiếng Việt và chuẩn hóa chuỗi để đối chiếu không phân biệt hoa thường/dấu."""
    if not text:
        return ""
    text = text.replace("Đ", "D").replace("đ", "d")
    normalized = unicodedata.normalize("NFD", text)
    without_accents = "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", without_accents).strip().upper()


def normalize_vessel_name_for_compare(name: str) -> str:
    """Chuẩn hóa tên tàu để so sánh (không phân biệt hoa/thường, dấu, khoảng trắng thừa)."""
    norm = strip_accents(name)
    norm = re.sub(r"[^A-Z0-9\s]", " ", norm)
    norm = re.sub(r"\s+", " ", norm).strip()
    return norm


def is_same_vessel(vessel_in_file: str, current_vessel: str) -> bool:
    """
    So sánh tên tàu trong file và tên tàu hiện tại.
    Trả về True nếu khớp (kể cả khi một bên có/không có tiền tố MV / M/V), False nếu khác tàu.
    """
    v1 = normalize_vessel_name_for_compare(vessel_in_file)
    v2 = normalize_vessel_name_for_compare(current_vessel)
    if not v1 or not v2:
        return True
    if v1 == v2:
        return True
    v1_core = re.sub(r"^(?:MV|M\s+V)\s+", "", v1).strip()
    v2_core = re.sub(r"^(?:MV|M\s+V)\s+", "", v2).strip()
    return bool(v1_core and v2_core and v1_core == v2_core)


def normalize_extracted_text(text: str) -> str:
    """Chuẩn hóa khoảng trắng đặc biệt (\\xa0), dấu nháy đơn Unicode (’‘) và dấu gạch ngang (–—) khi rút trích."""
    if not text:
        return ""
    text = text.replace("\xa0", " ").replace("\u200b", "")
    text = text.replace("\u2018", "'").replace("\u2019", "'").replace("\u02bc", "'")
    text = re.sub(r"[\xad\u2010\u2011\u2012\u2013\u2014\u2212]", "-", text)
    return text


def _contains_token_with_boundary(text: str, token: str) -> bool:
    """Kiểm tra từ khóa ngắn (như LOA, NOA, MANIFEST) theo ranh giới không phải chữ-số để tránh khớp nhầm từ khác."""
    escaped = re.escape(token)
    pattern = rf"(?:^|[^A-Z0-9]){escaped}(?:$|[^A-Z0-9])"
    return bool(re.search(pattern, text))


def extract_text_from_pdf(file_path: str) -> Tuple[str, str]:
    """
    Đọc text từ file PDF bằng PyMuPDF (fitz).
    Trả về (first_page_text, full_text).
    """
    first_page_text = ""
    all_pages = []
    try:
        doc = fitz.open(file_path)
        for idx, page in enumerate(doc):
            page_txt = normalize_extracted_text(page.get_text("text") or "")
            if idx == 0:
                first_page_text = page_txt
            all_pages.append(page_txt)
        doc.close()
    except Exception as exc:
        print(f"[ParserEngine] Lỗi đọc PDF {file_path}: {exc}")
    full_text = "\n".join(all_pages)
    return first_page_text, full_text


def extract_text_from_excel(file_path: str) -> Tuple[str, str]:
    """
    Đọc text từ file Excel (.xlsx) bằng openpyxl.
    Trả về (first_sheet_text, full_text).
    """
    first_sheet_text = ""
    all_sheets = []
    try:
        wb = openpyxl.load_workbook(file_path, data_only=True)
        for idx, sheet_name in enumerate(wb.sheetnames):
            ws = wb[sheet_name]
            lines = []
            for row in ws.iter_rows(values_only=True):
                row_vals = [
                    normalize_extracted_text(str(cell).strip())
                    for cell in row
                    if cell is not None and str(cell).strip() != ""
                ]
                if row_vals:
                    lines.append(" ".join(row_vals))
            sheet_txt = "\n".join(lines)
            if idx == 0:
                first_sheet_text = sheet_txt
            all_sheets.append(sheet_txt)
        wb.close()
    except Exception as exc:
        print(f"[ParserEngine] Lỗi đọc Excel {file_path}: {exc}")
    full_text = "\n".join(all_sheets)
    return first_sheet_text, full_text


def extract_text_from_docx(file_path: str) -> Tuple[str, str]:
    """
    Đọc text từ file Word (.docx) bằng python-docx (bao gồm đoạn văn, header và bảng biểu).
    Giữ nguyên định dạng gốc của file tải lên.
    Trả về (first_section_text, full_text).
    """
    para_lines = []
    table_lines = []
    try:
        doc = docx.Document(file_path)
        for section in doc.sections:
            for p in section.header.paragraphs:
                txt = normalize_extracted_text(p.text.strip())
                if txt:
                    para_lines.append(txt)

        for p in doc.paragraphs:
            txt = normalize_extracted_text(p.text.strip())
            if txt:
                para_lines.append(txt)

        for table in doc.tables:
            for row in table.rows:
                row_cells = []
                last_val = None
                for cell in row.cells:
                    c_txt = normalize_extracted_text(cell.text.strip().replace("\n", " "))
                    if c_txt and c_txt != last_val:
                        row_cells.append(c_txt)
                        last_val = c_txt
                if row_cells:
                    table_lines.append(" | ".join(row_cells))
    except Exception as exc:
        print(f"[ParserEngine] Lỗi đọc Word (.docx) {file_path}: {exc}")

    all_lines = para_lines + table_lines
    full_text = "\n".join(all_lines)
    first_page_text = "\n".join(all_lines[:50])
    return first_page_text, full_text


def classify_document(first_page_text: str, original_filename: str) -> Tuple[str, str, str]:
    """
    Phân loại chứng từ dựa trên bộ 10 chứng từ Pre-Arrival:
    1. Quét cụm từ khóa mỏ neo đa từ đặc hiệu ở trang đầu tiên (Primary).
    2. Quét từ khóa ngắn theo ranh giới từ (Secondary).
    3. Fallback: Quét tên file gốc nếu nội dung không khớp.
    4. Nếu vẫn không nhận diện được -> UNCLASSIFIED (Ngoài checklist tiêu chuẩn).
    """
    if first_page_text and first_page_text.strip():
        upper_text = first_page_text.upper()
        unaccented_text = strip_accents(first_page_text)

        for doc_type, keywords in ANCHOR_KEYWORDS_PRIMARY:
            for kw in keywords:
                kw_upper = kw.upper()
                kw_unacc = strip_accents(kw_upper)
                if kw_upper in upper_text or kw_unacc in unaccented_text:
                    return doc_type, "CONTENT_REGEX", kw

        for doc_type, keywords in ANCHOR_KEYWORDS_SECONDARY:
            for kw in keywords:
                kw_upper = kw.upper()
                kw_unacc = strip_accents(kw_upper)
                if _contains_token_with_boundary(upper_text, kw_upper) or _contains_token_with_boundary(unaccented_text, kw_unacc):
                    return doc_type, "CONTENT_REGEX", kw

    base_name = os.path.splitext(original_filename or "")[0]
    upper_name = normalize_extracted_text(base_name).upper()
    unaccented_name = strip_accents(normalize_extracted_text(base_name))

    for doc_type, keywords in ANCHOR_KEYWORDS_PRIMARY:
        for kw in keywords:
            kw_norm = re.escape(kw.upper()).replace(r"\ ", r"[\s_\-\.]*")
            kw_unacc_norm = re.escape(strip_accents(kw)).replace(r"\ ", r"[\s_\-\.]*")
            if re.search(kw_norm, upper_name, re.IGNORECASE) or re.search(kw_unacc_norm, unaccented_name, re.IGNORECASE):
                return doc_type, "FILENAME_FALLBACK", f"Filename: {kw}"

    for doc_type, pattern in FILENAME_FALLBACK_PATTERNS:
        m = re.search(pattern, upper_name, re.IGNORECASE) or re.search(pattern, unaccented_name, re.IGNORECASE)
        if m:
            return doc_type, "FILENAME_FALLBACK", f"Filename: {m.group(0)}"

    return "UNCLASSIFIED", "UNCLASSIFIED", ""


def extract_vessel_name_from_text(text: str) -> str:
    """
    Dùng Regex tìm chuỗi đứng sau 'Vessel Name:', 'Vessel:', 'M/V:' hoặc 'Name of Ship:' trong nội dung file.
    """
    if not text:
        return ""
    pattern = re.compile(
        r"(?:Vessel\s*Name|Name\s*of\s*Ship|Vessel|M/V)\s*[:\-]\s*([^\r\n\|\;\,]+)",
        re.IGNORECASE,
    )
    match = pattern.search(text)
    if not match:
        return ""
    raw_vessel = match.group(1).strip()
    raw_vessel = re.split(
        r"\s+(?:Voyage\s*No|Voyage|VOY|ETA|Port\s+of|Call\s+Sign|IMO\s+No|Flag|Date)\b",
        raw_vessel,
        flags=re.IGNORECASE,
    )[0].strip()
    raw_vessel = raw_vessel.strip(" .,-_|")
    return raw_vessel


def parse_and_validate_file(
    file_path: str,
    original_filename: str,
    current_vessel_name: str,
    forced_doc_type: str = "",
) -> Dict[str, Any]:
    """
    Hàm tổng hợp xử lý 1 file (.pdf, .xlsx, .docx):
    1. Trích xuất văn bản (PyMuPDF cho PDF, openpyxl cho Excel, python-docx cho Word).
    2. Tự động phân loại chứng từ theo bộ 10 chứng từ Pre-Arrival (hoặc UNCLASSIFIED nếu ngoài checklist).
    3. Kiểm tra chéo tên tàu (Cross-validation WRONG_VESSEL).
    """
    ext = os.path.splitext(original_filename or file_path)[1].lower()
    if ext == ".pdf":
        first_page_text, full_text = extract_text_from_pdf(file_path)
    elif ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        first_page_text, full_text = extract_text_from_excel(file_path)
    elif ext == ".docx":
        first_page_text, full_text = extract_text_from_docx(file_path)
    else:
        first_page_text, full_text = "", ""

    if forced_doc_type and forced_doc_type != "UNCLASSIFIED":
        doc_type = forced_doc_type
        detected_method = "MANUAL_1CLICK"
        detected_keyword = f"Manual: {forced_doc_type}"
    else:
        doc_type, detected_method, detected_keyword = classify_document(first_page_text, original_filename)

    detected_vessel = extract_vessel_name_from_text(first_page_text)
    if not detected_vessel and full_text:
        detected_vessel = extract_vessel_name_from_text(full_text)

    is_wrong_vessel = 0
    error_code = ""
    error_message = ""

    vessel_mismatch = bool(detected_vessel and not is_same_vessel(detected_vessel, current_vessel_name))

    if vessel_mismatch and doc_type == "UNCLASSIFIED":
        is_wrong_vessel = 1
        error_code = "WRONG_VESSEL"
        error_message = (
            f"Cảnh báo: File không nằm trong checklist tiêu chuẩn! "
            f"(Nội dung file ghi tàu {detected_vessel}, không khớp với tàu {current_vessel_name})"
        )
    elif vessel_mismatch:
        is_wrong_vessel = 1
        error_code = "WRONG_VESSEL"
        error_message = (
            f"Cảnh báo: Nội dung file ghi tàu {detected_vessel}, "
            f"không khớp với tàu {current_vessel_name}!"
        )
    elif doc_type == "UNCLASSIFIED":
        error_code = "UNCLASSIFIED"
        error_message = "Cảnh báo: File không nằm trong checklist tiêu chuẩn!"

    preview_source = (first_page_text or full_text or "").strip()
    preview_text = re.sub(r"\n{3,}", "\n\n", preview_source)[:600]

    return {
        "doc_type": doc_type,
        "detected_method": detected_method,
        "detected_keyword": detected_keyword,
        "detected_vessel_name": detected_vessel,
        "is_wrong_vessel": is_wrong_vessel,
        "error_code": error_code,
        "error_message": error_message,
        "extracted_count": 0,
        "extracted_codes": [],
        "extracted_text_preview": preview_text,
    }
