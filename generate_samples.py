import os
import sys
import shutil
import warnings
from datetime import datetime, timezone, timedelta

warnings.filterwarnings("ignore", category=FutureWarning)
if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

import fitz  # PyMuPDF
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import docx

from database import init_db, get_connection, create_vessel, STORAGE_ROOT

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SAMPLE_DIR = os.path.join(BASE_DIR, "sample_files_for_demo")
FONTS_DIR = os.path.join(BASE_DIR, "fonts")

SAMPLE_DESCRIPTIONS = {
    "01_loa_appointment.pdf": "LOA - Letter of Appointment (PDF)",
    "02_noa_notice_of_arrival.pdf": "NOA - Notice of Arrival (PDF)",
    "03_shipping_instruction.docx": "SI - Shipping Instruction (Word .docx)",
    "04_general_declaration.docx": "General Declaration + LOA 189.99m (Word .docx)",
    "05_ships_certificates.pdf": "Ship's Certificates (PDF)",
    "06_list_of_certificates.xlsx": "List of Certificates (Excel .xlsx)",
    "07_crew_licenses_coe_coc.docx": "Crew Documents - Passport & Certificates COC/GOC/GMDSS/SSO (.docx)",
    "08_estimated_arrival_draft.pdf": "Estimated Arrival Draft (PDF)",
    "09_rob_bunker_freshwater.pdf": "ROB FO/DO/FW (PDF)",
    "10_last_port_clearance.pdf": "Last Port Clearance (PDF)",
    "11_vietnam_declaration_form.pdf": "Vietnam - Declaration Form (PDF)",
    "12_voyage_memo.pdf": "Voyage Memo (PDF)",
    "13_pilotage_order_inward.pdf": "Yêu cầu cầu bến, hoa tiêu & tàu lai (PDF)",
    "14_cargo_manifest.pdf": "Cargo Manifest (PDF)",
    "15_bill_of_lading.pdf": "B/L - Bill of Lading (PDF)",
    "16_stowage_plan.xlsx": "SP - Stowage Plan (Excel .xlsx)",
    "17_phytosanitary_certificate.pdf": "Phytosanitary Certificate - Kiểm dịch thực vật (PDF)",
    "18_mates_receipt.pdf": "Mate's Receipt (PDF)",
    "19_loa_bl_authorization.pdf": "LOA - Letter of Authorization / Thư ủy quyền đóng dấu B/L (PDF)",
    "20_veterinary_health_certificate.pdf": "Veterinary Health Certificate - Kiểm dịch động vật (PDF)",
    "21_anchorage_request.pdf": "Công văn xin neo đậu tàu - Anchorage Application (PDF)",
    "phu_luc_hop_dong_bo_sung.pdf": "ℹ Ngoài checklist (Test Hồ sơ bổ sung)",
    "test_noa_wrong_vessel_prefix.pdf": "⚠ Test NOA sai tàu dạng M/V EVER GIVEN",
    "test_noa_wrong_vessel_table.docx": "⚠ Test NOA sai tàu bảng Word 2 cột",
    "test_noa_no_vessel_name.pdf": "⚠ Test NOA thiếu tên tàu (Fail-Closed)",
}

WRONG_VESSEL_TEST_FILES = {
    "test_noa_wrong_vessel_prefix.pdf",
    "test_noa_wrong_vessel_table.docx",
    "test_noa_no_vessel_name.pdf",
}

LEGACY_SAMPLE_FILENAMES = [
    "01_ship_particulars.pdf",
    "02_loa_appointment.pdf",
    "03_shipping_instruction.docx",
    "04_crew_list_effect.docx",
    "05_special_declaration.pdf",
    "06_maritime_health_decl.pdf",
    "07_notice_of_arrival.pdf",
    "08_stowage_hatch_plan.xlsx",
    "09_cargo_manifest.pdf",
    "10_bill_of_lading.pdf",
    "file_nham_tau.pdf",
]


def _find_sample_pdf_font() -> str:
    candidates = [
        os.path.join(FONTS_DIR, "DejaVuSans.ttf"),
        os.path.join(FONTS_DIR, "VietnameseSans-Regular.ttf"),
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "C:/Windows/Fonts/arial.ttf",
    ]
    return next((p for p in candidates if os.path.exists(p)), "")


def create_pdf_file(filepath: str, title: str, subtitle: str, lines: list[str]) -> None:
    """Tạo file PDF mẫu bằng PyMuPDF hỗ trợ đầy đủ Unicode Tiếng Việt."""
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)

    font_path = _find_sample_pdf_font()
    try:
        f_obj = fitz.Font(fontfile=font_path) if font_path else fitz.Font("helv")
    except Exception:
        f_obj = fitz.Font("helv")

    def draw_text(x: float, y: float, txt: str, size: float = 10.0, color=(0.15, 0.15, 0.15)):
        clean = "".join(ch if f_obj.has_glyph(ord(ch)) > 0 else " " for ch in str(txt))
        tw = fitz.TextWriter(page.rect)
        tw.append(fitz.Point(x, y), clean, font=f_obj, fontsize=size)
        tw.write_text(page, color=color)

    rect = fitz.Rect(36, 36, 559, 115)
    page.draw_rect(rect, color=(0.1, 0.25, 0.5), fill=(0.93, 0.96, 1.0), width=1.5)

    draw_text(50, 68, title, size=14.0, color=(0.05, 0.18, 0.4))
    draw_text(50, 92, subtitle, size=9.8, color=(0.25, 0.35, 0.5))

    y = 145
    for line in lines:
        if line.startswith("==="):
            page.draw_line(fitz.Point(45, y - 6), fitz.Point(550, y - 6), color=(0.7, 0.75, 0.8), width=0.8)
            y += 8
            continue
        is_bold_header = line.startswith("[") or line.startswith("Vessel Name:") or line.startswith("Document")
        fsize = 10.5 if is_bold_header else 9.8
        color = (0.05, 0.1, 0.25) if is_bold_header else (0.15, 0.15, 0.15)
        draw_text(48, y, line, size=fsize, color=color)
        y += 20

    page.draw_line(fitz.Point(36, 790), fitz.Point(559, 790), color=(0.8, 0.8, 0.8), width=0.5)
    draw_text(48, 808, "PortCall Docs - SGCL Port-Call Document Checklist", size=8.5, color=(0.45, 0.45, 0.45))

    doc.save(filepath)
    doc.close()


def _create_excel_list_of_certs(filepath: str, vessel_name: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "List_of_Certificates"
    ws["A1"] = "LIST OF CERTIFICATES - PRE ARRIVAL DOCS REGISTER"
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="0F172A")
    ws["A2"] = f"Vessel Name: {vessel_name}"
    ws["A2"].font = Font(name="Calibri", size=11, bold=True)

    headers = ["No.", "Certificate Name", "Certificate No.", "Issue Date", "Expiry Date"]
    for c_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=4, column=c_idx, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True)
        cell.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")

    rows = [
        [1, "Certificate of Registry", "REG-9482716", "2020-05-12", "Permanent"],
        [2, "International Tonnage Certificate (ITC 1969)", "ITC-2020-881", "2020-05-12", "Permanent"],
        [3, "Safety Management Certificate (SMC)", "SMC-2024-312", "2024-03-01", "2029-02-28"],
        [4, "International Ship Security Certificate (ISSC)", "ISSC-2024-315", "2024-03-01", "2029-02-28"],
    ]
    for r_idx, row_vals in enumerate(rows, start=5):
        for c_idx, val in enumerate(row_vals, start=1):
            ws.cell(row=r_idx, column=c_idx, value=val)
    for col in ["A", "B", "C", "D", "E"]:
        ws.column_dimensions[col].width = 24
    wb.save(filepath)
    wb.close()


def _create_excel_stowage_plan(filepath: str, vessel_name: str) -> None:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Stowage_Plan"

    header_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws["A1"] = "STOWAGE PLAN & HATCH COVER / HOLD PLAN (SƠ ĐỒ XẾP HÀNG)"
    ws["A1"].font = header_font
    ws["A1"].fill = header_fill
    ws.merge_cells("A1:E1")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws["A2"] = f"Vessel Name: {vessel_name}"
    ws["A3"] = "Port of Loading: PHU MY   |   Port of Discharge: CAT LAI PORT"

    headers = ["Hold No.", "Hatch Cover Dimension", "Cargo Commodity", "Gross Weight (MT)", "Stowage Position"]
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=5, column=col_idx, value=text)
        cell.font = Font(name="Calibri", size=10.5, bold=True)
        cell.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        cell.border = thin_border

    rows = [
        ["Hold No. 1", "18.2m x 14.0m", "Bulk Clinker / Bagged Rice", 7500, "Lower Hold"],
        ["Hold No. 2", "20.4m x 16.0m", "Bulk Clinker / Bagged Rice", 9200, "Lower Hold"],
        ["Hold No. 3", "20.4m x 16.0m", "Bulk Cargo", 8800, "Lower Hold"],
        ["Hold No. 4", "18.2m x 14.0m", "Bulk Cargo", 7100, "Lower Hold"],
    ]
    for r_idx, r_data in enumerate(rows, start=6):
        for c_idx, val in enumerate(r_data, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = thin_border
    for col in ["A", "B", "C", "D", "E"]:
        ws.column_dimensions[col].width = 24
    wb.save(filepath)
    wb.close()


def _create_docx_si(filepath: str, vessel_name: str) -> None:
    doc = docx.Document()
    doc.add_heading("SHIPPING INSTRUCTION (SI)", level=1)
    doc.add_paragraph(f"Vessel Name: {vessel_name}")
    doc.add_paragraph("Shipper: SGCL MARITIME EXPORT CORP.")
    doc.add_paragraph("Consignee: PACIFIC TRADING CO., LTD")
    doc.add_paragraph("Detailed SHIPPING INSTRUCTIONS for Bill of Lading issuance.")
    doc.save(filepath)


def _create_docx_general_decl(filepath: str, vessel_name: str) -> None:
    doc = docx.Document()
    doc.add_heading("IMO FAL FORM 1 - GENERAL DECLARATION", level=1)
    table = doc.add_table(rows=4, cols=2)
    table.rows[0].cells[0].text = "Name of Ship"
    table.rows[0].cells[1].text = vessel_name
    table.rows[1].cells[0].text = "IMO Number / Call Sign"
    table.rows[1].cells[1].text = "9482716 / 3WAB9"
    table.rows[2].cells[0].text = "Length Overall (LOA)"
    table.rows[2].cells[1].text = "LOA: 189.99 m"
    table.rows[3].cells[0].text = "Master Name"
    table.rows[3].cells[1].text = "CAPT. NGUYEN VAN MINH"
    doc.add_paragraph("General Declaration verifying overall vessel particulars.")
    doc.save(filepath)


def _create_docx_crew_licenses(filepath: str, vessel_name: str) -> None:
    doc = docx.Document()
    doc.add_heading("CREW DOCUMENTS - PASSPORT & CERTIFICATES (COC, GOC/GMDSS, SSO)", level=1)
    doc.add_paragraph(f"Vessel Name: {vessel_name}")
    table = doc.add_table(rows=1, cols=4)
    hdr = table.rows[0].cells
    hdr[0].text = "No."
    hdr[1].text = "Full Name / Passport"
    hdr[2].text = "Rank"
    hdr[3].text = "Certificate (COC, GOC/GMDSS, SSO, Watchkeeping)"
    rows = [
        ("1", "CAPT. NGUYEN VAN MINH (P-881201)", "Master", "COC-VN-1001 / SSO-2026"),
        ("2", "TRAN DUC THANG (P-881202)", "Chief Officer", "COC-VN-1002 / GOC/GMDSS-2026"),
        ("3", "LE HOANG NAM (P-881203)", "Chief Engineer", "COC-VN-1003 / Watchkeeping"),
    ]
    for r in rows:
        rc = table.add_row().cells
        for i, val in enumerate(r):
            rc[i].text = val
    doc.save(filepath)


def _create_docx_wrong_vessel_table_noa(filepath: str) -> None:
    """Tạo file test Mục 6: NOA dạng bảng Word 2 cột ghi tàu EVER GIVEN (không khớp tàu chọn)."""
    doc = docx.Document()
    doc.add_heading("PRE-ARRIVAL NOTICE OF ARRIVAL (NOA)", level=1)
    table = doc.add_table(rows=4, cols=2)
    table.rows[0].cells[0].text = "Name of Ship"
    table.rows[0].cells[1].text = "EVER GIVEN"
    table.rows[1].cells[0].text = "IMO Number"
    table.rows[1].cells[1].text = "9811000"
    table.rows[2].cells[0].text = "Flag"
    table.rows[2].cells[1].text = "PANAMA"
    table.rows[3].cells[0].text = "Next Port of Call"
    table.rows[3].cells[1].text = "CAT LAI PORT"
    doc.add_paragraph("Notice of Arrival submitted in structured 2-column table format.")
    doc.save(filepath)


def generate_sample_file_for_vessel(filename: str, dest_path: str, vessel_name: str = "MV BINH HOA") -> str:
    """Sinh nội dung của từng file mẫu cụ thể, tự động chèn tên tàu (trừ các file test_noa_*)."""
    fname = os.path.basename(filename)
    vname = vessel_name.strip().upper() or "MV BINH HOA"

    if fname == "01_loa_appointment.pdf":
        create_pdf_file(
            dest_path,
            title="LETTER OF APPOINTMENT (LOA)",
            subtitle="Giấy ủy quyền Đại lý Tàu biển (Agency Appointment)",
            lines=[
                f"Vessel Name: {vname}",
                "Date of Issue: 2026-11-20",
                "===",
                "Owners / Charterers hereby appoint SGCL as official port agent.",
                "This Letter of Appointment covers all port clearance and berth formalities.",
            ],
        )
    elif fname == "02_noa_notice_of_arrival.pdf":
        create_pdf_file(
            dest_path,
            title="NOTICE OF ARRIVAL (NOA)",
            subtitle="Thông báo tàu đến - Pre-Arrival Notification",
            lines=[
                f"Vessel Name: {vname}",
                "Next Port of Call: PHU MY PORT   |   Last Port: SINGAPORE",
                "===",
                "ETA Pilot Station: Upcoming Port Call",
                "Notice of Arrival submitted by Master prior to entry.",
            ],
        )
    elif fname == "03_shipping_instruction.docx":
        _create_docx_si(dest_path, vname)
    elif fname == "04_general_declaration.docx":
        _create_docx_general_decl(dest_path, vname)
    elif fname == "05_ships_certificates.pdf":
        create_pdf_file(
            dest_path,
            title="SHIP'S CERTIFICATES PORTFOLIO",
            subtitle="Certificate of Registry, Classification & Safety Management Certificate",
            lines=[
                f"Vessel Name: {vname}",
                "IMO Number: 9482716   |   Gross Tonnage: 23,450 GT",
                "===",
                "1. Certificate of Registry - Valid",
                "2. Safety Management Certificate (SMC) - Valid",
                "3. International Load Line Certificate - Valid",
            ],
        )
    elif fname == "06_list_of_certificates.xlsx":
        _create_excel_list_of_certs(dest_path, vname)
    elif fname == "07_crew_licenses_coe_coc.docx":
        _create_docx_crew_licenses(dest_path, vname)
    elif fname == "08_estimated_arrival_draft.pdf":
        create_pdf_file(
            dest_path,
            title="ESTIMATED ARRIVAL DRAFT REPORT",
            subtitle="Mớn nước dự kiến khi tàu đến cảng",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Estimated Arrival Draft Forward: 9.85 m",
                "Estimated Arrival Draft Aft: 10.15 m",
                "Max Air Draft: 38.20 m",
            ],
        )
    elif fname == "09_rob_bunker_freshwater.pdf":
        create_pdf_file(
            dest_path,
            title="REMAINING ON BOARD (ROB - FO/DO/FW)",
            subtitle="Báo cáo lượng nhiên liệu, dầu và nước ngọt còn lại trên tàu",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Bunker ROB Summary on Arrival:",
                "- Heavy Fuel Oil (FO): 620.5 MTS",
                "- Marine Diesel Oil (DO): 115.0 MTS",
                "- Fresh Water (FW): 280.0 MTS",
            ],
        )
    elif fname == "10_last_port_clearance.pdf":
        create_pdf_file(
            dest_path,
            title="LAST PORT CLEARANCE",
            subtitle="Giấy phép rời cảng cuối cùng",
            lines=[
                f"Vessel Name: {vname}",
                "Last Port Departed: PORT OF SINGAPORE (SGSIN)",
                "===",
                "Port Clearance Certificate issued by Maritime and Port Authority.",
                "Confirmed cleared outwards without outstanding deficiencies.",
            ],
        )
    elif fname == "11_vietnam_declaration_form.pdf":
        create_pdf_file(
            dest_path,
            title="VIETNAM - DECLARATION FORM",
            subtitle="Tờ khai thủ tục Cảng vụ & Biên phòng Việt Nam",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Vietnam - Declaration Form completed in accordance with Maritime Code.",
                "Covers Ship Stores, Crew Effects and Narcotics Nil list.",
            ],
        )
    elif fname == "12_voyage_memo.pdf":
        create_pdf_file(
            dest_path,
            title="VOYAGE MEMO",
            subtitle="Thông tin hành trình phục vụ phối hợp nghiệp vụ",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Voyage Memorandum & Port Rotation History (Last 10 Ports of Call).",
                "No security incidents reported during current voyage.",
            ],
        )
    elif fname == "13_pilotage_order_inward.pdf":
        create_pdf_file(
            dest_path,
            title="YÊU CẦU CẦU BẾN, HOA TIÊU VÀ TÀU LAI",
            subtitle="Berth, Inward Pilotage & Tugboat Request (Pilotage Order)",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Đăng ký bố trí cầu bến, hoa tiêu và tàu lai điều động cập cảng.",
                "Pilot boarding position: Buoy No. 0 | Tugboat Order: 2 x 4000HP.",
            ],
        )
    elif fname == "14_cargo_manifest.pdf":
        create_pdf_file(
            dest_path,
            title="CARGO MANIFEST - BẢN LƯỢC KHAI HÀNG HÓA",
            subtitle="Manifest of Bulk / Bagged / Project Cargo",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "1. B/L No: SGCL-001 | Cargo: Bagged Long Grain Rice | 50,000 MTS",
                "2. B/L No: SGCL-002 | Cargo: Bagged Jasmine Rice | 50,000 MTS",
            ],
        )
    elif fname == "15_bill_of_lading.pdf":
        create_pdf_file(
            dest_path,
            title="OCEAN BILL OF LADING (B/L)",
            subtitle="Vận đơn đường biển",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "B/L Reference: SGCL-001 / SGCL-002",
                "Clean On Board Bill of Lading issued by Master.",
            ],
        )
    elif fname == "16_stowage_plan.xlsx":
        _create_excel_stowage_plan(dest_path, vname)
    elif fname == "17_phytosanitary_certificate.pdf":
        create_pdf_file(
            dest_path,
            title="PHYTOSANITARY CERTIFICATE (PHITO)",
            subtitle="Giấy chứng nhận kiểm dịch thực vật đối với hàng nông sản",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Plant Quarantine Inspection passed in compliance with IPPC standards.",
                "Commodity: Agricultural Cargo / Bagged Rice - Pest Free Certified.",
            ],
        )
    elif fname == "18_mates_receipt.pdf":
        create_pdf_file(
            dest_path,
            title="MATE'S RECEIPT",
            subtitle="Biên lai thuyền phó xác nhận hàng hóa thực tế",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Mate's Receipt confirming cargo tally and apparent good order & condition.",
            ],
        )
    elif fname == "19_loa_bl_authorization.pdf":
        create_pdf_file(
            dest_path,
            title="LOA - LETTER OF AUTHORIZATION (B/L STAMPING)",
            subtitle="Thư ủy quyền đóng dấu vận đơn (Authorization to Sign Bill of Lading)",
            lines=[
                f"Vessel Name: {vname}",
                "Date of Issue: 2026-11-20",
                "===",
                "Master / Owners hereby grant Letter of Authorization to SGCL Agent",
                "to sign and stamp original Bills of Lading on behalf of the Master.",
            ],
        )
    elif fname == "20_veterinary_health_certificate.pdf":
        create_pdf_file(
            dest_path,
            title="VETERINARY HEALTH CERTIFICATE",
            subtitle="Giấy chứng nhận kiểm dịch động vật & sản phẩm động vật",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Animal Quarantine Clearance issued by Department of Animal Health.",
                "Commodity: Animal Products / Meat & Bone Meal - Inspected & Approved.",
            ],
        )
    elif fname == "21_anchorage_request.pdf":
        create_pdf_file(
            dest_path,
            title="CÔNG VĂN XIN NEO ĐẬU TÀU (ANCHORAGE APPLICATION)",
            subtitle="Đề nghị chấp thuận vị trí và kế hoạch neo đậu tàu",
            lines=[
                f"Vessel Name: {vname}",
                "===",
                "Kính gửi Cảng vụ Hàng hải: Công văn xin neo đậu tàu chờ cầu bến làm hàng.",
                "Permission to Anchor requested at designated outer anchorage.",
            ],
        )
    elif fname == "phu_luc_hop_dong_bo_sung.pdf":
        create_pdf_file(
            dest_path,
            title="DRAFT SURVEY REPORT & CONTRACT ADDENDUM",
            subtitle="Tài liệu giám định mớn nước & phụ lục hợp đồng đính kèm",
            lines=[
                f"Vessel Name: {vname}",
                "Reference Code: SGCL-ADDENDUM-2026",
                "===",
                "Additional attachment outside the standard port-call checklist.",
                "Independent surveyor report prepared for Hồ sơ bổ sung.",
            ],
        )
    elif fname == "test_noa_wrong_vessel_prefix.pdf":
        create_pdf_file(
            dest_path,
            title="PRE-ARRIVAL NOTICE OF ARRIVAL (NOA)",
            subtitle="Automated Master Notification",
            lines=[
                "Please be advised that M/V EVER GIVEN will arrive at Pilot Station on 2026-11-24.",
                "Notice of Arrival submitted without explicit 'Vessel Name:' key label.",
                "Arrival Draft: 11.2m | Last Port: KAOHSIUNG.",
            ],
        )
    elif fname == "test_noa_wrong_vessel_table.docx":
        _create_docx_wrong_vessel_table_noa(dest_path)
    elif fname == "test_noa_no_vessel_name.pdf":
        create_pdf_file(
            dest_path,
            title="NOTICE OF ARRIVAL (NOA)",
            subtitle="Incomplete Header Template (Missing Ship Name)",
            lines=[
                "IMO Number: 9999999   |   Call Sign: XXXX9",
                "ETA Pilot Station: 2026-11-25 14:00 (GMT+7)",
                "===",
                "Notice of Arrival document intentionally omitting ship identity",
                "to verify Fail-Closed UNVERIFIED_VESSEL protection.",
            ],
        )
    return dest_path


def generate_all_sample_files() -> list[str]:
    """Sinh đầy đủ 21 chứng từ chuẩn + 3 file test NOA sai/thiếu tàu + 1 file Hồ sơ bổ sung."""
    os.makedirs(SAMPLE_DIR, exist_ok=True)
    for legacy_name in LEGACY_SAMPLE_FILENAMES + list(SAMPLE_DESCRIPTIONS.keys()):
        old_p = os.path.join(SAMPLE_DIR, legacy_name)
        if os.path.isfile(old_p):
            try:
                os.remove(old_p)
            except Exception:
                pass

    generated: list[str] = []
    for fname in SAMPLE_DESCRIPTIONS.keys():
        fpath = os.path.join(SAMPLE_DIR, fname)
        generate_sample_file_for_vessel(fname, fpath, vessel_name="MV BINH HOA")
        generated.append(fpath)
    return generated


def seed_initial_vessels(reset_existing: bool = True) -> None:
    """
    Khởi tạo 3 tàu mẫu đại diện cho nghiệp vụ SGCL (ETA tính tương đối theo giờ hiện tại
    để minh họa trực quan chức năng ETA Alarm và Checklist Cảng xếp/dỡ + Phito).
    """
    init_db()
    conn = get_connection()
    cursor = conn.cursor()

    if reset_existing:
        cursor.execute("DELETE FROM uploaded_files")
        cursor.execute("DELETE FROM checklist_items")
        cursor.execute("DELETE FROM vessels")
        conn.commit()
        if os.path.exists(STORAGE_ROOT):
            for entry in os.listdir(STORAGE_ROOT):
                full_p = os.path.join(STORAGE_ROOT, entry)
                if os.path.isdir(full_p):
                    shutil.rmtree(full_p, ignore_errors=True)
    else:
        cursor.execute("SELECT COUNT(*) AS cnt FROM vessels")
        if cursor.fetchone()["cnt"] > 0:
            conn.close()
            return

    conn.close()

    now_utc = datetime.now(timezone.utc).replace(minute=0, second=0, microsecond=0)
    eta_1 = (now_utc + timedelta(hours=10, minutes=30)).strftime("%Y-%m-%dT%H:%M:%SZ")
    eta_2 = (now_utc + timedelta(hours=72)).strftime("%Y-%m-%dT%H:%M:%SZ")
    eta_3 = (now_utc + timedelta(hours=18)).strftime("%Y-%m-%dT%H:%M:%SZ")

    create_vessel(
        vessel_name="MV BINH HOA",
        eta=eta_1,
        vessel_type="BULK_CARRIER",
        port_operation="LOADING_PORT",
        port_name="Cảng Phú Mỹ",
        cargo_info="Hàng rời - Clinker - 45.000 MTS",
        sub_agent="",
        boarding_agent="Nguyễn Văn Hùng",
        is_agricultural=False,
        alert_before_hours=24.0,
        alert_enabled=True,
    )
    create_vessel(
        vessel_name="MV HAI AN",
        eta=eta_2,
        vessel_type="BAGGED_CARGO",
        port_operation="DISCHARGING_PORT",
        port_name="Cảng Cát Lái",
        cargo_info="Hàng đóng bao - Gạo - 100.000 MTS",
        sub_agent="Đại lý Hàng hải Phương Nam",
        boarding_agent="Trần Minh Tuấn",
        is_agricultural=True,
        alert_before_hours=24.0,
        alert_enabled=True,
    )
    create_vessel(
        vessel_name="MV PACIFIC STAR",
        eta=eta_3,
        vessel_type="EQUIPMENT_CARGO",
        port_operation="DISCHARGING_PORT",
        port_name="Cảng Hải Phòng",
        cargo_info="Hàng thiết bị - Thiết bị cảng - 12 kiện",
        sub_agent="",
        boarding_agent="Lê Quốc Bảo",
        is_agricultural=False,
        alert_before_hours=24.0,
        alert_enabled=True,
    )


if __name__ == "__main__":
    print("=== KHỞI TẠO DỮ LIỆU MẪU SGCL (21 MÃ CHỨNG TỪ + 3 FILE TEST NOA FAIL-CLOSED) ===")
    files = generate_all_sample_files()
    print(f"Đã tạo {len(files)} file mẫu tại ./sample_files_for_demo/:")
    for f in files:
        print(" -", os.path.basename(f))
