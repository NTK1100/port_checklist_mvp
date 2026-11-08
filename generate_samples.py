import os
import sys
import shutil
import warnings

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
    "01_ship_particulars.pdf": "1. Ship’s Particulars (PDF)",
    "02_loa_appointment.pdf": "2. Letter of Appointment - LOA (PDF)",
    "03_shipping_instruction.docx": "3. Shipping Instruction - SI (Word .docx)",
    "04_crew_list_effect.docx": "4. Crew List & Effect Declaration (Word .docx)",
    "05_special_declaration.pdf": "5. Special Declarations: Vũ khí, Tiền mặt (PDF)",
    "06_maritime_health_decl.pdf": "6. Maritime Declaration of Health (PDF)",
    "07_notice_of_arrival.pdf": "7. Notice of Arrival - NOA (PDF)",
    "08_stowage_hatch_plan.xlsx": "8. Stowage & Hatch/Hold Plan (Excel .xlsx)",
    "09_cargo_manifest.pdf": "9. Cargo Manifest (PDF)",
    "10_bill_of_lading.pdf": "10. Bill of Lading - B/L (PDF)",
    "file_nham_tau.pdf": "⚠ File sai tên tàu (MV EVER GIVEN)",
    "phu_luc_hop_dong_bo_sung.pdf": "ℹ File ngoài checklist (Test Hồ sơ bổ sung)",
}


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

    draw_text(50, 68, title, size=14.5, color=(0.05, 0.18, 0.4))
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
    draw_text(48, 808, "PortCall Docs - Pre-Arrival Maritime Document Verification", size=8.5, color=(0.45, 0.45, 0.45))

    doc.save(filepath)
    doc.close()


def create_excel_stowage_file(filepath: str) -> None:
    """Tạo file Excel (.xlsx) mẫu: 08_stowage_hatch_plan.xlsx."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Stowage_Hatch_Plan"

    header_font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    sub_font = Font(name="Calibri", size=11, bold=True, color="1E293B")
    tbl_header_font = Font(name="Calibri", size=10.5, bold=True, color="0F172A")
    tbl_header_fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    ws["A1"] = "STOWAGE PLAN & HATCH COVER / HOLD PLAN (SƠ ĐỒ XẾP HÀNG & SƠ ĐỒ HẦM HÀNG)"
    ws["A1"].font = header_font
    ws["A1"].fill = header_fill
    ws.merge_cells("A1:E1")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws["A2"] = "Vessel Name: MV BINH HOA"
    ws["A2"].font = sub_font
    ws["A3"] = "Port of Loading: QUANG NINH   |   Port of Discharge: HAI PHONG PORT"

    headers = ["Hold No.", "Hatch Cover Dimension", "Cargo Commodity", "Gross Weight (MT)", "Stowage Position"]
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=5, column=col_idx, value=text)
        cell.font = tbl_header_font
        cell.fill = tbl_header_fill
        cell.border = thin_border
        cell.alignment = Alignment(horizontal="center")

    rows = [
        ["Hold No. 1", "18.2m x 14.0m (Folding)", "Bulk Clinker Grade 1", 7500, "Lower Hold"],
        ["Hold No. 2", "20.4m x 16.0m (Folding)", "Bulk Clinker Grade 1", 9200, "Lower Hold"],
        ["Hold No. 3", "20.4m x 16.0m (Folding)", "Bulk Limestone", 8800, "Lower Hold"],
        ["Hold No. 4", "18.2m x 14.0m (Folding)", "Bulk Coal", 7100, "Lower Hold"],
    ]

    for r_idx, r_data in enumerate(rows, start=6):
        for c_idx, val in enumerate(r_data, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(horizontal="center" if c_idx in (1, 4) else "left")

    for col in ["A", "B", "C", "D", "E"]:
        ws.column_dimensions[col].width = 24

    wb.save(filepath)
    wb.close()


def create_docx_si_file(filepath: str) -> None:
    """Tạo file Word (.docx) mẫu: 03_shipping_instruction.docx."""
    doc = docx.Document()
    doc.add_heading("SHIPPING INSTRUCTION (SI)", level=1)
    doc.add_paragraph("Vessel Name: MV BINH HOA")
    doc.add_paragraph("Shipper: VIETNAM MARITIME EXPORT CORP.")
    doc.add_paragraph("Consignee: PACIFIC TRADING CO., LTD")
    doc.add_paragraph("Port of Loading: HAI PHONG, VIETNAM  |  Port of Discharge: SINGAPORE")
    doc.add_paragraph("Detailed SHIPPING INSTRUCTIONS for Pre-Arrival cargo documentation clearance.")
    doc.save(filepath)


def create_docx_crew_file(filepath: str) -> None:
    """Tạo file Word (.docx) mẫu: 04_crew_list_effect.docx."""
    doc = docx.Document()
    doc.add_heading("IMO FAL FORM 5 & 4 - CREW LIST & CREW EFFECT DECLARATION", level=1)
    doc.add_paragraph("DANH SÁCH THUYỀN VIÊN & BẢN KHAI HÀNH LÝ")
    doc.add_paragraph("Vessel Name: MV BINH HOA")
    doc.add_paragraph("Nationality of Ship: VIETNAM | IMO Number: 9482716 | Call Sign: 3WAB9")

    table = doc.add_table(rows=1, cols=4)
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = "No."
    hdr_cells[1].text = "Full Name"
    hdr_cells[2].text = "Rank / Rating"
    hdr_cells[3].text = "Passport / Crew Effects"

    crew_data = [
        ("1", "CAPT. NGUYEN VAN MINH", "Master", "B8821901 / Personal Electronics"),
        ("2", "TRAN DUC THANG", "Chief Officer", "B7719202 / Nil"),
        ("3", "LE HOANG NAM", "Chief Engineer", "B6610293 / Watches"),
        ("4", "PHAM MINH TUAN", "Second Officer", "B5591824 / Nil"),
    ]
    for no, name, rank, pp in crew_data:
        row_cells = table.add_row().cells
        row_cells[0].text = no
        row_cells[1].text = name
        row_cells[2].text = rank
        row_cells[3].text = pp

    doc.add_paragraph("Declared complete Crew List & Crew Effect Declaration upon Pre-Arrival.")
    doc.save(filepath)


def generate_all_sample_files() -> list[str]:
    """Sinh đầy đủ 10 chứng từ Pre-Arrival mẫu + 1 file sai tàu + 1 file ngoài checklist (Hồ sơ bổ sung)."""
    os.makedirs(SAMPLE_DIR, exist_ok=True)
    for existing in os.listdir(SAMPLE_DIR):
        p = os.path.join(SAMPLE_DIR, existing)
        if os.path.isfile(p):
            try:
                os.remove(p)
            except Exception:
                pass

    generated = []

    # 1. SHIP_PARTICULARS (có cả từ LOA: 182.5 m bên trong để xác minh Tier 1 ưu tiên SHIP'S PARTICULARS)
    f1 = os.path.join(SAMPLE_DIR, "01_ship_particulars.pdf")
    create_pdf_file(
        f1,
        title="SHIP'S PARTICULARS - BẢN KHAI THÔNG TIN TÀU",
        subtitle="Vessel Technical & Registry Certificate (Bulk Carrier)",
        lines=[
            "Vessel Name: MV BINH HOA",
            "IMO Number: 9482716   |   Call Sign: 3WAB9   |   Flag: VIETNAM",
            "Port of Registry: HAI PHONG   |   Year Built: 2018",
            "===",
            "[PRINCIPAL DIMENSIONS & TONNAGE]",
            "LOA (Length Overall): 182.50 m   |   Breadth Moulded: 30.20 m",
            "Summer Draft: 10.85 m   |   Summer Deadweight (DWT): 38,500 MT",
            "Gross Tonnage (GT): 23,450   |   Net Tonnage (NT): 12,180",
            "Number of Cargo Holds / Hatches: 5 Holds / 5 Hatches",
        ],
    )
    generated.append(f1)

    # 2. LOA (Letter of Appointment)
    f2 = os.path.join(SAMPLE_DIR, "02_loa_appointment.pdf")
    create_pdf_file(
        f2,
        title="LETTER OF APPOINTMENT (LOA) - GIẤY ỦY QUYỀN ĐẠI LÝ",
        subtitle="Authorized Port Agency Appointment Letter",
        lines=[
            "Vessel Name: MV BINH HOA",
            "Date of Issue: 2026-10-25",
            "===",
            "[OFFICIAL AGENCY APPOINTMENT]",
            "We, Owners / Charterers of MV BINH HOA, hereby appoint",
            "VIETNAM PORT AGENCY JSC as our protective & port agent at Hai Phong Port.",
            "This Letter of Appointment (LOA) covers all Pre-Arrival port formalities,",
            "customs clearance, pilotage, and berth arrangements.",
        ],
    )
    generated.append(f2)

    # 3. SI (Shipping Instruction - Word .docx)
    f3 = os.path.join(SAMPLE_DIR, "03_shipping_instruction.docx")
    create_docx_si_file(f3)
    generated.append(f3)

    # 4. CREW_LIST (Crew List & Effect Declaration - Word .docx)
    f4 = os.path.join(SAMPLE_DIR, "04_crew_list_effect.docx")
    create_docx_crew_file(f4)
    generated.append(f4)

    # 5. SPECIAL_DECLARATION
    f5 = os.path.join(SAMPLE_DIR, "05_special_declaration.pdf")
    create_pdf_file(
        f5,
        title="BẢN KHAI CÁC DANH MỤC ĐẶC BIỆT (SPECIAL DECLARATIONS)",
        subtitle="IMO FAL Form 3 (Ship's Stores) | Arms, Ammunition & Currency Declaration",
        lines=[
            "Vessel Name: MV BINH HOA",
            "IMO Number: 9482716   |   Flag: VIETNAM",
            "===",
            "[SPECIAL ITEMS DECLARATION ON ARRIVAL]",
            "1. Arms and Ammunition (Vũ khí & Đạn dược): NIL",
            "2. Ship's Cash / Foreign Currency (Tiền mặt trên tàu): USD 12,500 (Safe Custody)",
            "3. Narcotics & Controlled Medicines: Vessel Medical Chest Only (Sealed)",
            "4. Ship's Stores (Bonded Stores): Cigarettes 120 cartons, Spirits 24 bottles",
        ],
    )
    generated.append(f5)

    # 6. HEALTH_DECLARATION
    f6 = os.path.join(SAMPLE_DIR, "06_maritime_health_decl.pdf")
    create_pdf_file(
        f6,
        title="MARITIME DECLARATION OF HEALTH",
        subtitle="Thông báo tình trạng y tế tàu & Kiểm dịch Y tế Quốc tế",
        lines=[
            "Vessel Name: MV BINH HOA",
            "Submitted to Port Health Authority: HAI PHONG QUARANTINE CENTER",
            "===",
            "[HEALTH & SANITATION QUESTIONS]",
            "1. Valid Ship Sanitation Control Exemption Certificate on board? YES",
            "2. Has any person died or fallen ill during the voyage? NO",
            "3. Are there any signs of infectious disease on board? NO",
            "Declaration signed by Ship's Master - Maritime Declaration of Health confirmed healthy.",
        ],
    )
    generated.append(f6)

    # 7. NOA (Notice of Arrival)
    f7 = os.path.join(SAMPLE_DIR, "07_notice_of_arrival.pdf")
    create_pdf_file(
        f7,
        title="NOTICE OF ARRIVAL (NOA) - THÔNG BÁO TÀU ĐẾN",
        subtitle="Pre-Arrival 48-Hour Maritime Authority Notification",
        lines=[
            "Vessel Name: MV BINH HOA",
            "Next Port of Call: HAI PHONG PORT (VNHPH)",
            "Last Port of Call: SINGAPORE (SGSIN)",
            "===",
            "[ARRIVAL DETAILS]",
            "ETA Pilot Station: 2026-10-26 08:30 (GMT+7)",
            "Arrival Draft Fwd/Aft: 9.80 m / 10.10 m",
            "Security Level (ISPS): Level 1",
            "Notice of Arrival submitted prior to entry clearance.",
        ],
    )
    generated.append(f7)

    # 8. STOWAGE_PLAN (Excel .xlsx)
    f8 = os.path.join(SAMPLE_DIR, "08_stowage_hatch_plan.xlsx")
    create_excel_stowage_file(f8)
    generated.append(f8)

    # 9. CARGO_MANIFEST
    f9 = os.path.join(SAMPLE_DIR, "09_cargo_manifest.pdf")
    create_pdf_file(
        f9,
        title="CARGO MANIFEST - BẢN LƯỢC KHAI HÀNG HÓA",
        subtitle="IMO FAL Form 2 | Pre-Arrival Bulk & Breakbulk Cargo Declaration",
        lines=[
            "Vessel Name: MV BINH HOA",
            "Port of Loading: SINGAPORE   |   Port of Discharge: HAI PHONG",
            "===",
            "[MANIFEST SUMMARY]",
            "1. B/L No: BULK-001 | Cargo: Bulk Clinker | Quantity: 16,700 MT",
            "2. B/L No: BULK-002 | Cargo: Bulk Limestone | Quantity: 8,800 MT",
            "3. B/L No: BULK-003 | Cargo: Bulk Industrial Coal | Quantity: 7,100 MT",
            "===",
            "Total Manifest Tonnage: 32,600 MT.",
        ],
    )
    generated.append(f9)

    # 10. BILL_OF_LADING
    f10 = os.path.join(SAMPLE_DIR, "10_bill_of_lading.pdf")
    create_pdf_file(
        f10,
        title="OCEAN BILL OF LADING - VẬN ĐƠN ĐƯỜNG BIỂN",
        subtitle="Negotiable Combined / Bulk Cargo Bill of Lading Set",
        lines=[
            "Vessel Name: MV BINH HOA",
            "Port of Loading: SINGAPORE   |   Port of Discharge: HAI PHONG",
            "===",
            "[BILL OF LADING DETAILS]",
            "B/L Reference: BULK-001 / BULK-002 / BULK-003",
            "Notify Party: NORTHERN INDUSTRIAL TRADING JSC",
            "Clean On Board Bill of Lading issued by Master.",
        ],
    )
    generated.append(f10)

    # 11. file_nham_tau.pdf (Wrong vessel test)
    f11 = os.path.join(SAMPLE_DIR, "file_nham_tau.pdf")
    create_pdf_file(
        f11,
        title="CARGO MANIFEST - WRONG VESSEL DEMO",
        subtitle="Cross-validation Test Attachment",
        lines=[
            "Vessel Name: MV EVER GIVEN",
            "Port of Loading: KAOHSIUNG   |   Port of Discharge: ROTTERDAM",
            "===",
            "WARNING TEST: Document belongs to MV EVER GIVEN (NOT MV BINH HOA).",
        ],
    )
    generated.append(f11)

    # 12. phu_luc_hop_dong_bo_sung.pdf (Out-of-checklist test file for Sky-Blue "Hồ sơ bổ sung")
    f12 = os.path.join(SAMPLE_DIR, "phu_luc_hop_dong_bo_sung.pdf")
    create_pdf_file(
        f12,
        title="DRAFT SURVEY REPORT & CONTRACT ADDENDUM",
        subtitle="Tài liệu giám định mớn nước & phụ lục hợp đồng đính kèm",
        lines=[
            "Vessel Name: MV BINH HOA",
            "Reference Code: ADDENDUM-2026-HP-88",
            "===",
            "[ADDITIONAL ATTACHMENT OUTSIDE STANDARD CHECKLIST]",
            "Independent Marine Surveyor Certificate of Hold Cleanliness and Draft Weighting.",
            "Inspector: SGS Vietnam Maritime Inspection Team.",
            "This file intentionally contains no standard Pre-Arrival classification keywords",
            "so users can assign it to Supplementary Docs (Hồ sơ bổ sung) in Drive.",
        ],
    )
    generated.append(f12)

    return generated


def seed_initial_vessels(reset_existing: bool = True) -> None:
    """Khởi tạo 3 tàu mẫu đại diện cho 3 loại tàu mới (ETA lưu chuẩn UTC ISO tương ứng GMT+7)."""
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

    create_vessel(
        vessel_name="MV BINH HOA",
        eta="2026-10-26T01:30:00Z",  # 08:30 GMT+7
        vessel_type="BULK_CARRIER",
        eta_date_override="2026-10-26",
    )
    create_vessel(
        vessel_name="MV HAI AN",
        eta="2026-10-26T07:00:00Z",  # 14:00 GMT+7
        vessel_type="EQUIPMENT_CARGO",
        eta_date_override="2026-10-26",
    )
    create_vessel(
        vessel_name="MV PACIFIC STAR",
        eta="2026-10-27T02:15:00Z",  # 09:15 GMT+7
        vessel_type="BAGGED_CARGO",
        eta_date_override="2026-10-27",
    )


if __name__ == "__main__":
    print("=== KHỞI TẠO DỮ LIỆU MẪU: 3 LOẠI TÀU & 10 CHỨNG TỪ PRE-ARRIVAL ===")
    seed_initial_vessels(reset_existing=True)
    files = generate_all_sample_files()
    from main import simulate_sample_upload, SimulateSampleRequest, list_vessels

    ops_ctx = {"id": 2, "username": "ops_kien", "full_name": "Nguyễn Trung Kiên", "role": "OPS", "is_active": True}
    vessels = list_vessels(current_user=ops_ctx)["vessels"]
    if vessels:
        simulate_sample_upload(
            vessels[0]["id"],
            SimulateSampleRequest(
                filenames=[
                    "01_ship_particulars.pdf",
                    "02_loa_appointment.pdf",
                    "03_shipping_instruction.docx",
                    "04_crew_list_effect.docx",
                    "05_special_declaration.pdf",
                    "06_maritime_health_decl.pdf",
                    "07_notice_of_arrival.pdf",
                    "08_stowage_hatch_plan.xlsx",
                ]
            ),
            current_user=ops_ctx,
        )
    print(f"Đã tạo 3 tàu mẫu và {len(files)} file mẫu tại ./sample_files_for_demo/:")
    for f in files:
        print(" -", os.path.basename(f))
    print("=== HOÀN TẤT ===")
