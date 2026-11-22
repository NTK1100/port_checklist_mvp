import os
import re
import warnings
import unicodedata
from typing import Dict, Any, List, Tuple

warnings.filterwarnings("ignore", category=FutureWarning)
import fitz  # PyMuPDF
import openpyxl
import docx  # python-docx


# ==================== BỘ 18 CHỨNG TỪ CHUẨN (LOADING / DISCHARGING + PHITO) ====================
# Thứ tự ưu tiên Tầng 1 (đa từ đặc hiệu) — sắp xếp để tránh bắt chéo từ khóa
ANCHOR_KEYWORDS_PRIMARY: List[Tuple[str, List[str]]] = [
    (
        "LOA",
        [
            "LETTER OF APPOINTMENT",
            "LETTER APPOINTMENT",
            "AGENCY APPOINTMENT",
            "GIẤY ỦY QUYỀN ĐẠI LÝ",
            "ỦY QUYỀN ĐẠI LÝ",
            "ĐẠI LÝ TÀU BIỂN",
        ],
    ),
    (
        "NOA",
        [
            "NOTICE OF ARRIVAL",
            "PRE-ARRIVAL NOTIFICATION",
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
        "PILOTAGE_INWARD",
        [
            "PILOTAGE ORDER",
            "INWARD PILOTAGE",
            "PILOTAGE REQUEST",
            "ORDER HOA TIÊU",
            "PHIẾU ĐẶT HOA TIÊU",
            "YÊU CẦU HOA TIÊU",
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
            "TỜ KHAI",
        ],
    ),
    (
        "CREW_LICENSES",
        [
            "CREW LICENSES",
            "CREW LICENSE",
            "CERTIFICATE OF COMPETENCY",
            "CERTIFICATE OF ENDORSEMENT",
            "COE/COC",
            "COC/COE",
            "CHỨNG CHỈ THUYỀN VIÊN",
            "CHỨNG CHỈ CHUYÊN MÔN THUYỀN VIÊN",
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

# Tầng 2: Từ khóa ngắn có kiểm tra ranh giới từ
ANCHOR_KEYWORDS_SECONDARY: List[Tuple[str, List[str]]] = [
    ("PHYTOSANITARY", ["PHITO", "PHYTO"]),
    ("CREW_LICENSES", ["COE", "COC"]),
    ("NOA", ["NOA"]),
    ("ROB", ["ROB"]),
    ("CARGO_MANIFEST", ["MANIFEST"]),
    ("LOA", ["LOA"]),
]

# Tầng 3: Dự phòng quét theo tên file gốc (hữu ích cho file PDF scan không có lớp text)
FILENAME_FALLBACK_PATTERNS: List[Tuple[str, str]] = [
    ("LOA", r"(?:LETTER[\s_\-]*(?:OF[\s_\-]*)?APPOINTMENT|AGENCY[\s_\-]*APPOINTMENT|UY[\s_\-]*QUYEN|(?:^|[^A-Z0-9])LOA(?:$|[^A-Z0-9]))"),
    ("NOA", r"(?:NOTICE[\s_\-]*OF[\s_\-]*ARRIVAL|THONG[\s_\-]*BAO[\s_\-]*TAU[\s_\-]*DEN|(?:^|[^A-Z0-9])NOA(?:$|[^A-Z0-9]))"),
    ("SI", r"(?:SHIPPING[\s_\-]*INSTRUCTIONS?|(?:^|[^A-Z0-9])SI(?:$|[^A-Z0-9]))"),
    ("CARGO_MANIFEST", r"(?:CARGO[\s_\-]*MANIFEST|LUOC[\s_\-]*KHAI|(?:^|[^A-Z0-9])MANIFEST(?:$|[^A-Z0-9]))"),
    ("BILL_OF_LADING", r"(?:BILL[\s_\-]*OF[\s_\-]*LADING|OCEAN[\s_\-]*BILL|VAN[\s_\-]*DON|(?:^|[^A-Z0-9])B[_\-]?L(?:$|[^A-Z0-9]))"),
    ("PHYTOSANITARY", r"(?:PHYTOSANITARY|KIEM[\s_\-]*DICH[\s_\-]*THUC[\s_\-]*VAT|(?:^|[^A-Z0-9])PHI?TO(?:$|[^A-Z0-9]))"),
    ("STOWAGE_PLAN", r"(?:STOWAGE[\s_\-]*PLAN|HOLD[\s_\-]*PLAN|HATCH[\s_\-]*COVER|SO[\s_\-]*DO[\s_\-]*(?:XEP|HAM)[\s_\-]*HANG|(?:^|[^A-Z0-9])STOWAGE(?:$|[^A-Z0-9]))"),
    ("MATES_RECEIPT", r"(?:MATE'?S?[\s_\-]*RECEIPT|BIEN[\s_\-]*LAI[\s_\-]*THUYEN[\s_\-]*PHO)"),
    ("PILOTAGE_INWARD", r"(?:PILOTAGE[\s_\-]*(?:ORDER|REQUEST)|INWARD[\s_\-]*PILOTAGE|ORDER[\s_\-]*HOA[\s_\-]*TIEU|HOA[\s_\-]*TIEU)"),
    ("VOYAGE_MEMO", r"(?:VOYAGE[\s_\-]*MEMO|HANH[\s_\-]*TRINH)"),
    ("LAST_PORT_CLEARANCE", r"(?:(?:LAST[\s_\-]*)?PORT[\s_\-]*CLEARANCE|ROI[\s_\-]*CANG)"),
    ("GENERAL_DECL", r"(?:GENERAL[\s_\-]*DECL(?:ARATION)?|IMO[\s_\-]*FAL[\s_\-]*FORM[\s_\-]*1|BAN[\s_\-]*KHAI[\s_\-]*CHUNG)"),
    ("VN_DECLARATION", r"(?:VIETNAM[\s_\-]*DECLARATION|DECLARATION[\s_\-]*FORM|TO[\s_\-]*KHAI)"),
    ("CREW_LICENSES", r"(?:CREW[\s_\-]*LICENSES?|COC[\s_\-]*COE|COE[\s_\-]*COC|(?:^|[^A-Z0-9])(?:COE|COC)(?:$|[^A-Z0-9]))"),
    ("LIST_OF_CERTS", r"(?:LIST[\s_\-]*(?:OF[\s_\-]*)?CERT(?:IFICATE)?S?|CERT(?:IFICATE)?[\s_\-]*LIST|PRE[\s_\-]*ARRIVAL[\s_\-]*DOCS)"),
    ("SHIPS_CERTS", r"(?:SHIP'?S?[\s_\-]*CERT(?:IFICATE)?S?|REGISTRY[\s_\-]*CERT|SAFETY[\s_\-]*MANAGEMENT|TONNAGE|LOAD[\s_\-]*LINE)"),
    ("ARRIVAL_DRAFT", r"(?:ARRIVAL[\s_\-]*DRAFT|MON[\s_\-]*NUOC)"),
    ("ROB", r"(?:REMAINING[\s_\-]*ON[\s_\-]*BOARD|BUNKER[\s_\-]*ROB|FO[\s_\-]*DO[\s_\-]*FW|(?:^|[^A-Z0-9])ROB(?:$|[^A-Z0-9]))"),
]

# Từ rác & từ mở đầu không phải tên tàu (lọc ứng viên sai)
_VESSEL_GARBAGE_TOKENS = {
    "PARTICULARS",
    "CERTIFICATE",
    "CERTIFICATES",
    "ARRIVAL",
    "NAME",
    "INFORMATION",
    "DETAILS",
    "TYPE",
    "FLAG",
    "BIEN",
    "DEN",
    "ROI",
    "CAP",
    "HANG ROI",
    "HANG THIET BI",
    "HANG DONG BAO",
    "THIET BI",
    "DONG BAO",
    "VUA ROI",
    "DU KIEN",
    "CAP CANG",
    "CHU TAU",
    "DAI LY",
    "HIEN TRUONG",
    "NIL",
    "NONE",
    "N A",
    "NA",
    "TBD",
    "TBN",
    "UNKNOWN",
    "SHIP",
    "VESSEL",
    "PORT",
    "CARGO",
    "MASTER",
    "OWNERS",
    "CHARTERERS",
    "AGENCY",
    "VOYAGE",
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
}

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


def strip_accents(text: str) -> str:
    """Khử dấu tiếng Việt (kể cả Đ/đ) và chuyển in hoa, gom khoảng trắng."""
    if not text:
        return ""
    text = text.replace("Đ", "D").replace("đ", "d")
    normalized = unicodedata.normalize("NFD", text)
    without_accents = "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")
    return re.sub(r"\s+", " ", without_accents).strip().upper()


def strip_accents_preserve_lines(text: str) -> str:
    """Khử dấu tiếng Việt và chuyển IN HOA nhưng GIỮ NGUYÊN xuống dòng để bắt nhãn + dòng kế tiếp."""
    if not text:
        return ""
    text = text.replace("Đ", "D").replace("đ", "d")
    normalized = unicodedata.normalize("NFD", text)
    without_accents = "".join(ch for ch in normalized if unicodedata.category(ch) != "Mn")
    lines = [re.sub(r"[ \t]+", " ", ln).strip() for ln in without_accents.splitlines()]
    return "\n".join(ln for ln in lines if ln != "").upper()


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
    Chuẩn hóa tên tàu (Mục 6):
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
    # Loại bỏ lặp các tiền tố hàng hải đứng đầu
    prefix_re = re.compile(r"^(?:M\s+V|MV|M\s+T|MT|S\s+S|SS|VESSEL|SHIP|TAU)\s+")
    while True:
        updated = prefix_re.sub("", norm).strip()
        if updated == norm:
            break
        norm = updated
    return norm


# Giữ tên hàm cũ để tương thích ngược với các module khác nếu gọi tới
def normalize_vessel_name_for_compare(name: str) -> str:
    return normalize_vessel_name(name)


def is_same_vessel(vessel_in_file: str, current_vessel: str) -> bool:
    """So khớp hai tên tàu sau khi đã chuẩn hóa."""
    v1 = normalize_vessel_name(vessel_in_file)
    v2 = normalize_vessel_name(current_vessel)
    if not v1 or not v2:
        return False
    return v1 == v2


def _contains_token_with_boundary(text: str, token: str) -> bool:
    """Kiểm tra từ khóa ngắn theo ranh giới không phải chữ-số."""
    escaped = re.escape(token)
    pattern = rf"(?:^|[^A-Z0-9]){escaped}(?:$|[^A-Z0-9])"
    return bool(re.search(pattern, text))


def _contains_loa_agency_appointment(upper_text: str) -> bool:
    """
    Chỉ khớp từ khóa ngắn 'LOA' cho Giấy ủy quyền Đại lý khi KHÔNG phải là thông số chiều dài tàu
    như 'LOA: 189.99m' hay 'LOA (Length Overall): 182.50 m'.
    """
    for m in re.finditer(r"(?:^|[^A-Z0-9])LOA(?:$|[^A-Z0-9])", upper_text):
        start = max(0, m.start() - 20)
        end = min(len(upper_text), m.end() + 45)
        ctx = upper_text[start:end]
        if re.search(
            r"LOA\s*(?:\([^\)]*LENGTH[^\)]*\)|[:\-]?\s*\d+(?:[.,]\d+)?\s*(?:M|METERS?|METRES?|FT)\b)",
            ctx,
        ) or "LENGTH OVERALL" in ctx:
            continue
        return True
    return False


# ==================== TRÍCH XUẤT VĂN BẢN + BẢNG BIỂU ĐA ĐỊNH DẠNG ====================

def _extract_pdf_page_table_lines(page: Any) -> List[str]:
    """
    Gom các span chữ trên trang PDF theo dòng ngang (tọa độ y0 sai lệch <= 4pt)
    và ghép các ô cột trái/phải để đọc chính xác bảng biểu PDF 2+ cột.
    """
    lines_out: List[str] = []
    try:
        pdict = page.get_text("dict")
        spans = []
        for blk in pdict.get("blocks", []):
            if blk.get("type") != 0:
                continue
            for ln in blk.get("lines", []):
                for sp in ln.get("spans", []):
                    txt = normalize_extracted_text((sp.get("text") or "").strip())
                    if txt:
                        bbox = sp.get("bbox", [0, 0, 0, 0])
                        spans.append((round(bbox[1], 1), round(bbox[0], 1), txt))
        if not spans:
            return []
        spans.sort(key=lambda item: (item[0], item[1]))
        rows: List[List[Tuple[float, float, str]]] = []
        for sp in spans:
            if not rows or abs(sp[0] - rows[-1][0][0]) > 4.5:
                rows.append([sp])
            else:
                rows[-1].append(sp)
        for r in rows:
            r.sort(key=lambda item: item[1])
            row_texts = [item[2] for item in r]
            if len(row_texts) >= 2:
                lines_out.append(": ".join(row_texts))
                lines_out.append(" | ".join(row_texts))
            elif row_texts:
                lines_out.append(row_texts[0])
    except Exception:
        pass
    return lines_out


def extract_text_from_pdf(file_path: str, max_pages: int = 3) -> Tuple[str, str]:
    """Đọc tối đa 3 trang đầu của file PDF (văn bản chuẩn + dòng ghép bảng biểu theo tọa độ)."""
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


def _extract_docx_table_lines(tables: List[Any]) -> List[str]:
    """Đọc toàn bộ bảng trong Word (kể cả header tables), xuất cả cặp 'ô trái: ô phải'."""
    out_lines: List[str] = []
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
            if not row_cells:
                continue
            out_lines.append(" | ".join(row_cells))
            if len(row_cells) >= 2:
                for i in range(0, len(row_cells) - 1):
                    out_lines.append(f"{row_cells[i]}: {row_cells[i + 1]}")
    return out_lines


def extract_text_from_docx(file_path: str) -> Tuple[str, str]:
    """Đọc toàn bộ paragraphs, tables và section.header (paragraphs + tables) trong file Word (.docx)."""
    header_lines: List[str] = []
    para_lines: List[str] = []
    table_lines: List[str] = []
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

        table_lines = _extract_docx_table_lines(doc.tables)
    except Exception as exc:
        print(f"[ParserEngine] Lỗi đọc Word (.docx) {file_path}: {exc}")

    all_lines = header_lines + para_lines + table_lines
    full_text = "\n".join(all_lines).strip()
    first_page_lines = header_lines + para_lines[:40] + table_lines[:60]
    first_page_text = "\n".join(first_page_lines).strip()
    return first_page_text, full_text


def extract_text_from_excel(file_path: str, max_rows_per_sheet: int = 80) -> Tuple[str, str]:
    """Đọc tối đa 80 dòng đầu của tất cả các sheet Excel (.xlsx), nối ô bằng ': '."""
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
    use_ext = (ext or os.path.splitext(file_path)[1]).lower()
    if use_ext == ".pdf":
        return extract_text_from_pdf(file_path, max_pages=3)
    if use_ext in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        return extract_text_from_excel(file_path, max_rows_per_sheet=80)
    if use_ext == ".docx":
        return extract_text_from_docx(file_path)
    return "", ""


# ==================== PHÂN LOẠI 18 MÃ CHỨNG TỪ ====================

def classify_document(first_page_text: str, original_filename: str, full_text: str = "") -> Tuple[str, str, str]:
    """
    Phân loại chứng từ theo bộ 18 mã chứng từ Loading / Discharging + PHYTOSANITARY:
    1. Quét Tầng 1 (cụm từ khóa đa từ đặc hiệu) trên trang đầu, rồi toàn văn.
    2. Ưu tiên file Excel chứa CERTIFICATE LIST / CERT -> LIST_OF_CERTS.
    3. Quét Tầng 2 (từ khóa ngắn theo ranh giới từ, loại trừ LOA chiều dài tàu).
    4. Fallback: Quét tên file gốc.
    5. Nếu vẫn không khớp -> UNCLASSIFIED.
    """
    ext = os.path.splitext(original_filename or "")[1].lower()
    is_excel = ext in (".xlsx", ".xlsm", ".xltx", ".xltm", ".xls")

    search_scopes: List[str] = []
    if first_page_text and first_page_text.strip():
        search_scopes.append(first_page_text)
    if full_text and full_text.strip() and full_text.strip() != (first_page_text or "").strip():
        search_scopes.append(full_text)

    for scope_txt in search_scopes:
        upper_text = scope_txt.upper()
        unaccented_text = strip_accents(scope_txt)

        # Kiểm tra nhanh các mã không phải LIST_OF_CERTS trước hoặc ưu tiên Excel cho LIST_OF_CERTS
        for doc_type, keywords in ANCHOR_KEYWORDS_PRIMARY:
            for kw in keywords:
                kw_upper = kw.upper()
                kw_unacc = strip_accents(kw_upper)
                if kw_upper in upper_text or kw_unacc in unaccented_text:
                    return doc_type, "CONTENT_REGEX", kw

        # File Excel có nhắc CERTIFICATE LIST / PRE ARRIVAL DOCS -> LIST_OF_CERTS
        if is_excel and (
            "CERT" in unaccented_text or "CHUNG NHAN" in unaccented_text or "PRE ARRIVAL" in unaccented_text
        ):
            return "LIST_OF_CERTS", "CONTENT_REGEX", "Excel Certificate List"

        for doc_type, keywords in ANCHOR_KEYWORDS_SECONDARY:
            for kw in keywords:
                kw_upper = kw.upper()
                kw_unacc = strip_accents(kw_upper)
                if doc_type == "LOA" and kw_upper == "LOA":
                    if _contains_loa_agency_appointment(upper_text):
                        return "LOA", "CONTENT_REGEX", "LOA"
                    continue
                if _contains_token_with_boundary(upper_text, kw_upper) or _contains_token_with_boundary(unaccented_text, kw_unacc):
                    return doc_type, "CONTENT_REGEX", kw

    base_name = os.path.splitext(original_filename or "")[0]
    upper_name = normalize_extracted_text(base_name).upper()
    unaccented_name = strip_accents(normalize_extracted_text(base_name))

    if is_excel and re.search(r"CERT|CHUNG[\s_\-]*NHAN|PRE[\s_\-]*ARRIVAL", unaccented_name):
        if not re.search(r"STOWAGE|MANIFEST|CREW|ROB|DRAFT", unaccented_name):
            return "LIST_OF_CERTS", "FILENAME_FALLBACK", f"Filename Excel: {base_name}"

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


# ==================== KIỂM TRA TÊN TÀU FAIL-CLOSED 3 TẦNG (MỤC 6) ====================

_LABEL_VESSEL_RE = re.compile(
    r"(?<!TYPE\s)(?<!LOAI\s)"
    r"(?:VESSEL(?:'S)?\s*NAME|NAME\s*OF\s*(?:THE\s*)?(?:SHIP|VESSEL)|SHIP(?:'S)?\s*NAME|"
    r"VSL(?:\s*NAME)?|TEN\s*TAU)"
    r"(?:\s*[:\-–\|]\s*|\s*\r?\n\s*|\s{2,})"
    r"([A-Z0-9][A-Z0-9\s\.\-\/]{1,45})",
)

_PREFIX_VESSEL_RE = re.compile(
    r"\b(?:M\s*/\s*V|M\.V\.?|MV|M\s*/\s*T|M\.T\.?|MT)\s+"
    r"([A-Z][A-Z0-9\s\.\-]{1,35}?)"
    r"(?=\s*(?:\r?\n|,|;|\||\-|–|/|(?:\b(?:VOY|VOYAGE|IMO|FLAG|ETA|ETD|PORT|CALL|AT|ARRIV|ARRIVING|ARRIVED|ARRIVAL|BERTH|FROM|TO|WILL|IS|WAS|ARE|HAS|ON|OF|FOR|IN|AND|WITH|BY|AS|UPON|DURING|UNDER|SHALL|SE|DANG|CAP|DEN|ROI)\b)|$))"
)

_VN_TAU_EXPLICIT_RE = re.compile(
    r"(?<![A-Z0-9])(?:TAU)\s*[:\-]\s*"
    r"([A-Z][A-Z0-9\s\.\-]{1,35}?)"
    r"(?=\s*(?:\r?\n|,|;|\||\-|–|(?:\b(?:CAP|DEN|ROI|VOY|VOYAGE|CHUYEN|DU|KIEN|TAI|CANG|HANG|BIEN|SE|DANG|LA|CO|VA)\b)|$))"
)

_VN_TAU_PROPER_RE = re.compile(
    r"(?<![A-Za-zÀ-Ỹà-ỹ0-9])(?:[Tt]àu|[Tt]au|TÀU|TAU)\s+"
    r"([A-ZÀ-Ỹ][A-Za-zÀ-Ỹà-ỹ0-9\s\.\-]{1,35}?)"
    r"(?=\s*(?:\r?\n|,|;|\||\-|–|(?:\b(?:cập|cap|đến|den|rời|roi|VOY|VOYAGE|chuyến|chuyen|dự|du|kiến|kien|tại|tai|cảng|cang|hàng|hang|biển|bien|sẽ|se|đang|dang|là|la)\b)|$))"
)

_TRAILING_FIELD_SPLIT_RE = re.compile(
    r"\s+(?:\d+\.\s*)?(?:VOYAGE\s*NO|VOYAGE|VOY|ETA|ETD|PORT\s+OF|PORT|CALL\s+SIGN|"
    r"IMO\s*(?:NO|NUMBER)?|FLAG|NATIONALITY|DATE|GRT|NRT|GT|NT|DWT|LOA|MASTER|"
    r"AGENT|TYPE|BUILT|DRAFT|BERTH|NEXT\s+PORT|LAST\s+PORT)\b",
    re.IGNORECASE,
)


def _clean_vessel_candidate(raw_val: str) -> str:
    """Làm sạch ứng viên tên tàu sau khi bắt từ regex và loại bỏ từ rác."""
    if not raw_val:
        return ""
    val = raw_val.splitlines()[0].strip()
    val = _TRAILING_FIELD_SPLIT_RE.split(val)[0].strip()
    val = val.strip(" .,-_|:/;")
    if not val:
        return ""
    norm = normalize_vessel_name(val)
    if not norm or len(norm) < 2 or len(norm.split()) > 5:
        return ""
    if norm in _VESSEL_GARBAGE_TOKENS:
        return ""
    if norm.isdigit():
        return ""
    first_word = norm.split()[0]
    if first_word in _NON_VESSEL_FIRST_WORDS:
        return ""
    return val


def extract_vessel_candidates(text: str) -> List[str]:
    """
    Bước A: Trích xuất danh sách ứng viên tên tàu trong nội dung văn bản (đa mẫu & đa dòng).
    Trả về danh sách tên gốc giữ thứ tự xuất hiện (đã khử trùng theo dạng chuẩn hóa).
    """
    if not text or not text.strip():
        return []

    raw_norm_txt = normalize_extracted_text(text)
    upper_lines_txt = strip_accents_preserve_lines(raw_norm_txt)
    mixed_lines_txt = "\n".join(re.sub(r"[ \t]+", " ", ln).strip() for ln in raw_norm_txt.splitlines() if ln.strip())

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

    # 1. Mẫu có nhãn (cùng dòng hoặc dòng kế tiếp, bảng 2 cột 'Name of Ship: ...')
    for m in _LABEL_VESSEL_RE.finditer(upper_lines_txt):
        _add(m.group(1))

    # 2. Mẫu tiền tố hàng hải đứng trước tên tàu (VD: M/V EVER GIVEN, MV BINH HOA)
    for m in _PREFIX_VESSEL_RE.finditer(upper_lines_txt):
        prefix_word = m.group(0).split()[0]
        if prefix_word == "MT":
            before = upper_lines_txt[max(0, m.start() - 15) : m.start()]
            if re.search(r"\d\s+$", before):
                continue
        _add(m.group(0))

    # 3. Mẫu tiếng Việt 'TÀU: ...' hoặc 'Tàu <ViếtHoaTênTàu>'
    for m in _VN_TAU_EXPLICIT_RE.finditer(upper_lines_txt):
        _add(m.group(1))
    for m in _VN_TAU_PROPER_RE.finditer(mixed_lines_txt):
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


def _is_candidate_compatible_with_target(cand_norm: str, target_norm: str) -> bool:
    """
    Xác định ứng viên có cùng tên tàu mục tiêu hay xung đột:
    - Khớp chính xác sau normalize_vessel_name -> Compatible (True).
    - Nếu một bên là 'BINH HOA' và bên kia 'BINH HOA 02' hay 'EVER GIVEN' -> Conflict (False).
    """
    if not cand_norm or not target_norm:
        return False
    if cand_norm == target_norm:
        return True
    # Cho phép khớp khi ứng viên chỉ dư các từ mô tả không phải tên/số tàu mới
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
) -> Dict[str, Any]:
    """
    Thuật toán Kiểm tra Tên tàu Fail-Closed 3 Tầng (Mục 6):
    - Bước A: Trích xuất ứng viên tên tàu (đa mẫu, đa dòng, bảng biểu, tiền tố M/V).
    - Bước B: So khớp dương tính & phát hiện xung đột -> WRONG_VESSEL.
    - Bước C: Chống Fail-Open -> nếu không tìm thấy tên tàu mục tiêu trong nội dung file -> UNVERIFIED_VESSEL.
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

    target_found_in_text = _whole_phrase_in(target_norm, norm_full_text) if target_norm else False
    target_found_in_filename = _whole_phrase_in(target_norm, norm_filename) if target_norm else False

    candidates = extract_vessel_candidates(text_stripped)

    # Bước B: Phát hiện tên tàu xung đột
    conflicting_candidates: List[str] = []
    matching_candidates: List[str] = []
    for cand in candidates:
        cand_norm = normalize_vessel_name(cand)
        if not cand_norm:
            continue
        if _is_candidate_compatible_with_target(cand_norm, target_norm):
            matching_candidates.append(cand)
        else:
            conflicting_candidates.append(cand)

    if conflicting_candidates:
        detected = conflicting_candidates[0]
        return {
            "detected_vessel_name": detected,
            "is_wrong_vessel": 1,
            "error_code": "WRONG_VESSEL",
            "error_message": f"Cảnh báo: Nội dung file ghi tàu {detected}, không khớp với tàu {current_vessel_name}!",
            "target_found_in_text": target_found_in_text,
        }

    # Bước C: Chống Fail-Open (không có xung đột rõ ràng, nhưng tên tàu mục tiêu không tồn tại)
    is_scan_pdf = len(text_stripped) < 20
    if not target_found_in_text:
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
                    f"File scan không có lớp văn bản & tên file không chứa tên tàu {current_vessel_name} "
                    f"— Vui lòng mở kiểm tra và xác nhận thủ công"
                ),
                "target_found_in_text": False,
            }

        return {
            "detected_vessel_name": "",
            "is_wrong_vessel": 1,
            "error_code": "UNVERIFIED_VESSEL",
            "error_message": (
                f"Không tìm thấy tên tàu {current_vessel_name} trong nội dung file "
                f"— Vui lòng kiểm tra tránh nộp nhầm tàu"
            ),
            "target_found_in_text": False,
        }

    # Hợp lệ: Đã tìm thấy đúng tên tàu mục tiêu và không có tên tàu xung đột
    detected_ok = matching_candidates[0] if matching_candidates else current_vessel_name
    return {
        "detected_vessel_name": detected_ok,
        "is_wrong_vessel": 0,
        "error_code": "",
        "error_message": "",
        "target_found_in_text": True,
    }


def parse_and_validate_file(
    file_path: str,
    original_filename: str,
    current_vessel_name: str,
    forced_doc_type: str = "",
) -> Dict[str, Any]:
    """
    Hàm tổng hợp xử lý 1 file (.pdf, .xlsx, .docx):
    1. Trích xuất đầy đủ văn bản + bảng biểu (3 trang đầu PDF, toàn bộ bảng/header/đoạn Word, 80 dòng Excel).
    2. Phân loại tự động theo 18 mã chứng từ (Loading/Discharging + Phito) hoặc UNCLASSIFIED.
    3. Kiểm tra chéo tên tàu theo cơ chế Fail-Closed 3 tầng (WRONG_VESSEL & UNVERIFIED_VESSEL).
    """
    ext = os.path.splitext(original_filename or file_path)[1].lower()
    first_page_text, full_text = extract_document_text(file_path, ext)

    if forced_doc_type and forced_doc_type != "UNCLASSIFIED":
        doc_type = forced_doc_type
        detected_method = "MANUAL_1CLICK"
        detected_keyword = f"Manual: {forced_doc_type}"
    else:
        doc_type, detected_method, detected_keyword = classify_document(
            first_page_text,
            original_filename,
            full_text=full_text,
        )

    vessel_check = verify_vessel_in_document(
        full_text=full_text or first_page_text,
        original_filename=original_filename,
        current_vessel_name=current_vessel_name,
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
