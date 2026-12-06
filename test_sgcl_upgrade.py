import io
import os
import re
import shutil
import sqlite3
import tempfile
import unittest
from datetime import datetime, timezone, timedelta

# Tuyệt đối tắt Google Drive Bridge thật trong suốt quá trình chạy kiểm thử
os.environ["GDRIVE_BRIDGE_URL"] = ""
os.environ["PORTCALL_SECRET_KEY"] = "test-sgcl-secret-key-2026"

import docx
import fitz
import openpyxl
from fastapi.testclient import TestClient

import auth
import database
import main
import gdrive_bridge_client
import parser_engine
from generate_samples import SAMPLE_DIR, generate_all_sample_files, create_pdf_file
from parser_engine import extract_vessel_candidates, normalize_vessel_name, parse_and_validate_file


def _create_blank_scan_pdf_bytes() -> bytes:
    """Tạo file PDF hợp lệ nhưng không có lớp text (giả lập file scan ảnh)."""
    doc = fitz.open()
    page = doc.new_page(width=400, height=400)
    page.draw_rect(fitz.Rect(20, 20, 380, 380), color=(0.5, 0.5, 0.5))
    raw = doc.tobytes()
    doc.close()
    return raw


def _create_multiline_wrong_noa_pdf_bytes() -> bytes:
    """Tạo PDF có nhãn 'Vessel Name:' ở dòng trên và 'MV EVER GIVEN' ở dòng kế tiếp."""
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    tw = fitz.TextWriter(page.rect)
    tw.append(fitz.Point(50, 80), "NOTICE OF ARRIVAL (NOA)", fontsize=14)
    tw.append(fitz.Point(50, 110), "Vessel Name:", fontsize=11)
    tw.append(fitz.Point(50, 128), "MV EVER GIVEN", fontsize=11)
    tw.append(fitz.Point(50, 160), "Arrival Port: Hai Phong", fontsize=10)
    tw.write_text(page)
    raw = doc.tobytes()
    doc.close()
    return raw


def _create_valid_vn_tau_noa_pdf_bytes(line_text: str) -> bytes:
    doc = fitz.open()
    page = doc.new_page(width=595, height=842)
    font_path = os.path.join(main.FONTS_DIR, "DejaVuSans.ttf")
    f_obj = fitz.Font(fontfile=font_path) if os.path.exists(font_path) else fitz.Font("helv")
    tw = fitz.TextWriter(page.rect)
    tw.append(fitz.Point(50, 80), "NOTICE OF ARRIVAL (NOA)", font=f_obj, fontsize=14)
    tw.append(fitz.Point(50, 115), line_text, font=f_obj, fontsize=11)
    tw.append(fitz.Point(50, 145), "Next Port: Phu My", font=f_obj, fontsize=10)
    tw.write_text(page)
    raw = doc.tobytes()
    doc.close()
    return raw


def _create_real_noa_mv_one_pdf_bytes() -> bytes:
    """
    Mô phỏng chính xác cấu trúc file thực tế [NOA]_MV_ONE.pdf (2 trang):
    - Trang 1: Tiêu đề Notice of Arrival + bảng 2 cột 'Tên tàu (Vessel Name) | MV ONE',
      có nhắc tới LOA / Beam, Arrival Draft, ROB on Arrival, Mũi Vũng Tàu (Vung Tau Pilot Station), Hoa tiêu (Pilotage).
    - Trang 2: Mục 'Tình trạng hồ sơ / Đang bổ sung' liệt kê 9 chứng từ (LOA, Manifest, B/L...).
    """
    doc = fitz.open()
    font_path = os.path.join(main.FONTS_DIR, "DejaVuSans.ttf")
    f_obj = fitz.Font(fontfile=font_path) if os.path.exists(font_path) else fitz.Font("helv")

    def draw(page, x: float, y: float, txt: str, size: float = 10.0):
        clean = "".join(ch if f_obj.has_glyph(ord(ch)) > 0 else " " for ch in txt)
        tw = fitz.TextWriter(page.rect)
        tw.append(fitz.Point(x, y), clean, font=f_obj, fontsize=size)
        tw.write_text(page)

    p1 = doc.new_page(width=595, height=842)
    draw(p1, 48, 56, "THÔNG BÁO TÀU ĐẾN CẢNG", 14)
    draw(p1, 48, 78, "NOTICE OF ARRIVAL (NOA)", 12)
    draw(p1, 48, 112, "Tên tàu (Vessel Name)", 10)
    draw(p1, 250, 112, "MV ONE", 10)
    draw(p1, 48, 134, "LOA / Beam", 10)
    draw(p1, 250, 134, "185.0 m / 30.2 m", 10)
    draw(p1, 48, 156, "Mớn nước khi tàu đến (Arrival Draft)", 10)
    draw(p1, 250, 156, "9.5 m Fwd / 9.8 m Aft", 10)
    draw(p1, 48, 178, "Nhiên liệu còn lại (ROB on Arrival)", 10)
    draw(p1, 250, 178, "FO 450 MT / DO 80 MT / FW 120 MT", 10)
    draw(p1, 48, 200, "Điểm đón hoa tiêu", 10)
    draw(p1, 250, 200, "Mũi Vũng Tàu (Vung Tau Pilot Station)", 10)
    draw(p1, 48, 224, "Hoa tiêu (Pilotage): Yêu cầu hoa tiêu dẫn tàu vào cảng theo kế hoạch.", 10)

    p2 = doc.new_page(width=595, height=842)
    draw(p2, 48, 56, "Tình trạng hồ sơ / Đang bổ sung:", 12)
    pending_docs = [
        "1. Letter of Appointment (LOA)",
        "2. Cargo Manifest",
        "3. Bill of Lading",
        "4. General Declaration",
        "5. Last Port Clearance",
        "6. Crew Licenses (COE/COC)",
        "7. Ship's Certificates",
        "8. Stowage Plan",
        "9. Phytosanitary Certificate",
    ]
    for idx, line in enumerate(pending_docs):
        draw(p2, 48, 90 + idx * 22, line, 10)

    raw = doc.tobytes()
    doc.close()
    return raw


class TestSGCLUpgrade(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp_root = tempfile.mkdtemp(prefix="sgcl_test_")
        cls.orig_db_path = database.DB_PATH
        cls.orig_storage_root = database.STORAGE_ROOT
        cls.orig_main_db_path = main.DB_PATH
        cls.orig_main_storage_root = main.STORAGE_ROOT
        cls.orig_gdrive_db = gdrive_bridge_client.DB_PATH
        cls.orig_parser_db = parser_engine.DEFAULT_DB_PATH
        cls.orig_bridge_fn = main.is_bridge_enabled
        cls.orig_db_bridge_fn = gdrive_bridge_client.is_bridge_enabled

        test_db = os.path.join(cls.tmp_root, "test_sgcl.db")
        test_storage = os.path.join(cls.tmp_root, "storage")
        os.makedirs(test_storage, exist_ok=True)

        database.DB_PATH = test_db
        database.STORAGE_ROOT = test_storage
        main.DB_PATH = test_db
        main.STORAGE_ROOT = test_storage
        gdrive_bridge_client.DB_PATH = test_db
        parser_engine.DEFAULT_DB_PATH = test_db
        parser_engine.invalidate_keyword_rules_cache()

        # Khóa cứng bridge disabled trong suốt suite test
        gdrive_bridge_client.is_bridge_enabled = lambda: False
        main.is_bridge_enabled = lambda: False

        generate_all_sample_files()
        database.init_db()
        main.seed_initial_vessels(reset_existing=True)

    @classmethod
    def tearDownClass(cls) -> None:
        database.DB_PATH = cls.orig_db_path
        database.STORAGE_ROOT = cls.orig_storage_root
        main.DB_PATH = cls.orig_main_db_path
        main.STORAGE_ROOT = cls.orig_main_storage_root
        gdrive_bridge_client.DB_PATH = cls.orig_gdrive_db
        parser_engine.DEFAULT_DB_PATH = cls.orig_parser_db
        parser_engine.invalidate_keyword_rules_cache()
        main.is_bridge_enabled = cls.orig_bridge_fn
        gdrive_bridge_client.is_bridge_enabled = cls.orig_db_bridge_fn
        shutil.rmtree(cls.tmp_root, ignore_errors=True)

    def _login(self, client: TestClient, username: str, password: str) -> dict:
        res = client.post("/api/auth/login", json={"username": username, "password": password})
        self.assertEqual(res.status_code, 200, res.text)
        return res.json()["user"]

    # -------------------- TEST MỤC 6: FAIL-CLOSED 3 TẦNG --------------------
    def test_01_fail_closed_vessel_verification_all_cases(self) -> None:
        # 1. Chuẩn hóa tên tàu
        self.assertEqual(normalize_vessel_name("M/V Hải An 01"), "HAI AN 01")
        self.assertEqual(normalize_vessel_name("MV HAI AN 01"), "HAI AN 01")
        self.assertEqual(normalize_vessel_name("Tàu Hải An 01"), "HAI AN 01")
        self.assertEqual(normalize_vessel_name("M.T. Pacific Star"), "PACIFIC STAR")

        # 2. NOA sai tàu dạng prefix M/V EVER GIVEN (không có nhãn)
        res_prefix = parse_and_validate_file(
            os.path.join(SAMPLE_DIR, "test_noa_wrong_vessel_prefix.pdf"),
            "test_noa_wrong_vessel_prefix.pdf",
            "MV BINH HOA",
        )
        self.assertEqual(res_prefix["doc_type"], "NOA")
        self.assertEqual(res_prefix["is_wrong_vessel"], 1)
        self.assertEqual(res_prefix["error_code"], "WRONG_VESSEL")

        # 3. NOA sai tàu dạng bảng Word 2 cột Name of Ship | EVER GIVEN
        res_table = parse_and_validate_file(
            os.path.join(SAMPLE_DIR, "test_noa_wrong_vessel_table.docx"),
            "test_noa_wrong_vessel_table.docx",
            "MV BINH HOA",
        )
        self.assertEqual(res_table["doc_type"], "NOA")
        self.assertEqual(res_table["is_wrong_vessel"], 1)
        self.assertEqual(res_table["error_code"], "WRONG_VESSEL")

        # 4. NOA có text bình thường nhưng thiếu tên tàu hoàn toàn -> UNVERIFIED_VESSEL (Fail-Closed)
        res_missing = parse_and_validate_file(
            os.path.join(SAMPLE_DIR, "test_noa_no_vessel_name.pdf"),
            "test_noa_no_vessel_name.pdf",
            "MV BINH HOA",
        )
        self.assertEqual(res_missing["doc_type"], "NOA")
        self.assertEqual(res_missing["is_wrong_vessel"], 1)
        self.assertEqual(res_missing["error_code"], "UNVERIFIED_VESSEL")

        # 5. NOA đa dòng: "Vessel Name:\nMV EVER GIVEN"
        ml_path = os.path.join(self.tmp_root, "multiline_noa.pdf")
        with open(ml_path, "wb") as f:
            f.write(_create_multiline_wrong_noa_pdf_bytes())
        res_ml = parse_and_validate_file(ml_path, "multiline_noa.pdf", "MV BINH HOA")
        self.assertEqual(res_ml["doc_type"], "NOA")
        self.assertEqual(res_ml["is_wrong_vessel"], 1)
        self.assertEqual(res_ml["error_code"], "WRONG_VESSEL")

        # 6. File PDF scan ảnh rỗng chữ: không có tên tàu ở filename -> UNVERIFIED_VESSEL; có tên tàu -> Đạt
        scan_path = os.path.join(self.tmp_root, "scan_blank.pdf")
        with open(scan_path, "wb") as f:
            f.write(_create_blank_scan_pdf_bytes())
        res_scan_bad = parse_and_validate_file(scan_path, "scan_001.pdf", "MV BINH HOA")
        self.assertEqual(res_scan_bad["doc_type"], "UNCLASSIFIED")
        self.assertEqual(res_scan_bad["is_wrong_vessel"], 1)

        res_scan_named = parse_and_validate_file(scan_path, "NOA_MV_BINH_HOA_scan.pdf", "MV BINH HOA")
        self.assertEqual(res_scan_named["doc_type"], "NOA")
        self.assertEqual(res_scan_named["is_wrong_vessel"], 0)

        # 7. Tên tiếng Việt có dấu 'Tàu Bình Hòa' khớp với 'MV BINH HOA'
        vn_path = os.path.join(self.tmp_root, "vn_tau_noa.pdf")
        with open(vn_path, "wb") as f:
            f.write(_create_valid_vn_tau_noa_pdf_bytes("Tàu Bình Hòa cập cảng Phú Mỹ"))
        res_vn = parse_and_validate_file(vn_path, "vn_tau_noa.pdf", "MV BINH HOA")
        self.assertEqual(res_vn["doc_type"], "NOA")
        self.assertEqual(res_vn["is_wrong_vessel"], 0)

    # -------------------- TEST MỤC 4: 2 ROLES (SGCL & ADMIN) + MIGRATION --------------------
    def test_02_two_role_rbac_and_legacy_migration(self) -> None:
        # Chèn 2 user legacy role OPS và VIEWER vào DB rồi chạy init_db() -> tự migrate sang SGCL
        conn = database.get_connection()
        conn.execute(
            "INSERT OR REPLACE INTO users (username, full_name, password_hash, role, is_active, created_at) VALUES (?, ?, ?, ?, 1, ?)",
            ("legacy_ops", "Legacy Ops", auth.hash_password("Ops@123"), "OPS", database.now_utc_iso()),
        )
        conn.execute(
            "INSERT OR REPLACE INTO users (username, full_name, password_hash, role, is_active, created_at) VALUES (?, ?, ?, ?, 1, ?)",
            ("legacy_viewer", "Legacy Viewer", auth.hash_password("View@123"), "VIEWER", database.now_utc_iso()),
        )
        # Bảng vessels giả lập không mất dữ liệu
        conn.commit()
        conn.close()

        database.init_db()
        self.assertEqual(database.get_user_by_username("legacy_ops")["role"], "SGCL")
        self.assertEqual(database.get_user_by_username("legacy_viewer")["role"], "SGCL")

        client = TestClient(main.app)

        # Đăng nhập SGCL
        sgcl_user = self._login(client, "sgcl_member", "Sgcl@123")
        self.assertEqual(sgcl_user["role"], "SGCL")

        # SGCL bị chặn 403 ở User Mgmt & Admin Drive Config/Sync
        self.assertEqual(client.get("/api/users").status_code, 403)
        self.assertEqual(
            client.post("/api/users", json={"username": "u_test", "full_name": "U", "password": "Password1", "role": "SGCL"}).status_code,
            403,
        )
        self.assertEqual(client.post("/api/admin/gdrive-config", json={"bridge_url": ""}).status_code, 403)
        self.assertEqual(client.post("/api/admin/gdrive-sync", json={"direction": "PUSH"}).status_code, 403)

        # SGCL được phép xem Audit Logs, tạo tàu, sửa tàu VÀ xóa tàu
        self.assertEqual(client.get("/api/audit-logs").status_code, 200)
        c_res = client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV TEST SGCL DEL",
                        "eta": (datetime.now(timezone.utc) + timedelta(hours=15)).strftime("%Y-%m-%dT%H:%M:%SZ"),
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "LOADING_PORT",
                        "port_name": "Cảng Quy Nhơn",
                        "cargo_info": "Gỗ dăm - 20.000 MTS",
                        "sub_agent": "",
                        "boarding_agent": "Nguyễn Bảo",
                        "is_agricultural": False,
                        "alert_before_hours": 18,
                        "alert_enabled": True,
                    }
                ]
            },
        )
        self.assertEqual(c_res.status_code, 200)
        vid = c_res.json()["created_vessels"][0]["id"]
        self.assertEqual(client.delete(f"/api/vessels/{vid}").status_code, 200)

        # Đăng nhập ADMIN
        admin_user = self._login(client, "admin", "Admin@123")
        self.assertEqual(admin_user["role"], "ADMIN")
        self.assertEqual(client.get("/api/users").status_code, 200)

        # Tạo user với role cũ 'OPS' phải bị từ chối 400
        bad_role = client.post(
            "/api/users",
            json={"username": "badrole_user", "full_name": "Bad", "password": "Password1", "role": "OPS"},
        )
        self.assertEqual(bad_role.status_code, 400)

        # Admin tạo user SGCL mới, khóa tài khoản đó và thử tự khóa mình (400)
        ok_u = client.post(
            "/api/users",
            json={"username": "sgcl_staff_2", "full_name": "Staff 2", "password": "Password123", "role": "SGCL"},
        )
        self.assertEqual(ok_u.status_code, 200)
        new_uid = next(u["id"] for u in ok_u.json()["users"] if u["username"] == "sgcl_staff_2")

        # Chặn admin tự khóa chính mình
        self.assertEqual(client.put(f"/api/users/{admin_user['id']}", json={"is_active": False}).status_code, 400)
        # Khóa user khác -> login trả 403
        self.assertEqual(client.put(f"/api/users/{new_uid}", json={"is_active": False}).status_code, 200)
        locked_login = client.post("/api/auth/login", json={"username": "sgcl_staff_2", "password": "Password123"})
        self.assertEqual(locked_login.status_code, 403)

    # -------------------- TEST MỤC 1, 3, 5: ALARM, METADATA, CHECKLIST LOADING/DISCHARGING/PHITO & EXPORTS --------------------
    def test_03_checklists_metadata_alarm_upload_and_exports(self) -> None:
        client = TestClient(main.app)
        self._login(client, "sgcl_member", "Sgcl@123")

        eta_soon = (datetime.now(timezone.utc) + timedelta(hours=8)).strftime("%Y-%m-%dT%H:%M:%SZ")

        # Tạo 1 tàu Cảng xếp hàng (không Phito -> 13 mục) và 1 tàu Cảng dỡ hàng (có Phito -> 17 mục)
        batch_res = client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV SGCL LOADING",
                        "eta": eta_soon,
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "LOADING_PORT",
                        "port_name": "Cảng Phú Mỹ",
                        "cargo_info": "Hàng rời - Clinker - 45.000 MTS",
                        "sub_agent": "",
                        "boarding_agent": "Nguyễn Văn Hùng",
                        "is_agricultural": False,
                        "alert_before_hours": 12.0,
                        "alert_enabled": True,
                    },
                    {
                        "vessel_name": "MV SGCL DISCHARGING",
                        "eta": eta_soon,
                        "vessel_type": "BAGGED_CARGO",
                        "port_operation": "DISCHARGING_PORT",
                        "port_name": "Cảng Cát Lái",
                        "cargo_info": "Hàng đóng bao - Gạo - 100.000 MTS",
                        "sub_agent": "Đại lý Phương Nam",
                        "boarding_agent": "Trần Minh Tuấn",
                        "is_agricultural": True,
                        "alert_before_hours": 24.0,
                        "alert_enabled": True,
                    },
                ]
            },
        )
        self.assertEqual(batch_res.status_code, 200)
        created = batch_res.json()["created_vessels"]
        v_load, v_disch = created[0], created[1]

        # Kiểm tra đúng số lượng & thứ tự Checklist Loading (15) và Discharging+Phito (20, Phito ngay sau B/L tại #6)
        load_codes = [c["doc_type"] for c in v_load["checklist"]]
        disch_codes = [c["doc_type"] for c in v_disch["checklist"]]
        self.assertEqual(len(load_codes), 15)
        self.assertEqual(load_codes, database.LOADING_PORT_CODES)
        self.assertNotIn("PHYTOSANITARY", load_codes)
        self.assertNotIn("VETERINARY_CERT", load_codes)

        self.assertEqual(len(disch_codes), 20)
        self.assertEqual(disch_codes[3], "LOA_BL_AUTH")
        self.assertEqual(disch_codes[4], "BILL_OF_LADING")
        self.assertEqual(disch_codes[5], "PHYTOSANITARY")
        self.assertEqual(disch_codes[6], "STOWAGE_PLAN")

        # Test PATCH /api/vessels/{id}/alarm (Mục 1)
        alarm_res = client.patch(
            f"/api/vessels/{v_load['id']}/alarm",
            json={"alert_before_hours": 36.0, "alert_enabled": True},
        )
        self.assertEqual(alarm_res.status_code, 200)
        self.assertEqual(alarm_res.json()["vessel"]["alert_before_hours"], 36.0)
        self.assertTrue(alarm_res.json()["vessel"]["alert_enabled"])
        self.assertEqual(
            client.patch(f"/api/vessels/{v_load['id']}/alarm", json={"alert_before_hours": -5}).status_code,
            400,
        )

        # Test nạp đủ 15/15 file cho tàu LOADING_PORT -> GREEN 100%
        loading_samples = [
            "01_loa_appointment.pdf",
            "02_noa_notice_of_arrival.pdf",
            "03_shipping_instruction.docx",
            "04_general_declaration.docx",
            "05_ships_certificates.pdf",
            "06_list_of_certificates.xlsx",
            "07_crew_licenses_coe_coc.docx",
            "08_estimated_arrival_draft.pdf",
            "09_rob_bunker_freshwater.pdf",
            "10_last_port_clearance.pdf",
            "11_vietnam_declaration_form.pdf",
            "12_voyage_memo.pdf",
            "16_stowage_plan.xlsx",
            "21_anchorage_request.pdf",
            "13_pilotage_order_inward.pdf",
        ]
        sim_load = client.post(
            f"/api/vessels/{v_load['id']}/simulate-sample",
            json={"filenames": loading_samples},
        )
        self.assertEqual(sim_load.status_code, 200)
        v_load_after = sim_load.json()["vessel"]
        self.assertEqual(v_load_after["completed_checklist_count"], 15)
        self.assertEqual(v_load_after["total_checklist_count"], 15)
        self.assertEqual(v_load_after["status_color"], "GREEN")

        # Chuyển tàu LOADING sang DISCHARGING + bật cả 2 checkbox kiểm dịch -> 21 mục, bảo toàn đủ 15 file đã nộp
        edit_res = client.put(
            f"/api/vessels/{v_load['id']}",
            json={
                "vessel_name": "MV SGCL LOADING",
                "eta": eta_soon,
                "vessel_type": "BULK_CARRIER",
                "port_operation": "DISCHARGING_PORT",
                "port_name": "Cảng Phú Mỹ",
                "cargo_info": "Hàng rời - Đậu nành - 45.000 MTS",
                "sub_agent": "",
                "boarding_agent": "Nguyễn Văn Hùng",
                "is_agricultural": True,
                "is_animal_product": True,
                "alert_before_hours": 36.0,
                "alert_enabled": True,
            },
        )
        self.assertEqual(edit_res.status_code, 200)
        v_switched = edit_res.json()["vessel"]
        self.assertEqual(v_switched["total_checklist_count"], 21)
        self.assertEqual(v_switched["completed_checklist_count"], 15)

        # Nạp đủ 20/20 chứng từ cho tàu MV SGCL DISCHARGING (is_agricultural=True) -> GREEN
        disch_samples = [
            "01_loa_appointment.pdf",
            "02_noa_notice_of_arrival.pdf",
            "14_cargo_manifest.pdf",
            "19_loa_bl_authorization.pdf",
            "15_bill_of_lading.pdf",
            "17_phytosanitary_certificate.pdf",
            "16_stowage_plan.xlsx",
            "04_general_declaration.docx",
            "05_ships_certificates.pdf",
            "06_list_of_certificates.xlsx",
            "07_crew_licenses_coe_coc.docx",
            "08_estimated_arrival_draft.pdf",
            "09_rob_bunker_freshwater.pdf",
            "10_last_port_clearance.pdf",
            "11_vietnam_declaration_form.pdf",
            "12_voyage_memo.pdf",
            "18_mates_receipt.pdf",
            "03_shipping_instruction.docx",
            "21_anchorage_request.pdf",
            "13_pilotage_order_inward.pdf",
        ]
        sim_disch = client.post(
            f"/api/vessels/{v_disch['id']}/simulate-sample",
            json={"filenames": disch_samples},
        )
        self.assertEqual(sim_disch.status_code, 200)
        v_disch_after = sim_disch.json()["vessel"]
        self.assertEqual(v_disch_after["completed_checklist_count"], 20)
        self.assertEqual(v_disch_after["total_checklist_count"], 20)
        self.assertEqual(v_disch_after["status_color"], "GREEN")

        # Upload 3 file test NOA sai/thiếu tên tàu vào tàu DISCHARGING -> đều bị giữ lại (RED + pending_files)
        for bad_fname in [
            "test_noa_wrong_vessel_prefix.pdf",
            "test_noa_wrong_vessel_table.docx",
            "test_noa_no_vessel_name.pdf",
        ]:
            r_bad = client.post(
                f"/api/vessels/{v_disch['id']}/simulate-sample",
                json={"filenames": [bad_fname]},
            )
            self.assertEqual(r_bad.status_code, 200)
            pf = r_bad.json()["processed_files"][0]
            self.assertEqual(pf["doc_type"], "NOA")
            self.assertEqual(pf["is_wrong_vessel"], 1)
            self.assertEqual(pf["sync_status"], "STAGED_WARNING")
            self.assertEqual(r_bad.json()["vessel"]["status_color"], "RED")

        # Xuất báo cáo đơn & gộp (PDF, DOCX, XLSX) + kiểm tra metadata mới có mặt trong file xuất
        for url in [
            f"/api/vessels/{v_disch['id']}/export/pdf?lang=vi&tz_offset=7",
            f"/api/vessels/{v_disch['id']}/export/docx?lang=vi&tz_offset=7",
            f"/api/vessels/{v_disch['id']}/export/xlsx?lang=vi&tz_offset=7",
            f"/api/vessels/batch-export/pdf?ids={v_load['id']},{v_disch['id']}&lang=en&tz_offset=8",
            f"/api/vessels/batch-export/docx?ids={v_load['id']},{v_disch['id']}&lang=vi&tz_offset=7",
            f"/api/vessels/batch-export/xlsx?ids={v_load['id']},{v_disch['id']}&lang=vi&tz_offset=7",
        ]:
            resp = client.get(url)
            self.assertEqual(resp.status_code, 200, url)
            self.assertGreater(len(resp.content), 500)

        # Kiểm tra nội dung metadata mới trong file DOCX và XLSX xuất ra
        docx_bytes = client.get(f"/api/vessels/{v_disch['id']}/export/docx?lang=vi&tz_offset=7").content
        d_obj = docx.Document(io.BytesIO(docx_bytes))
        docx_parts = [p.text for p in d_obj.paragraphs]
        for tbl in d_obj.tables:
            for row in tbl.rows:
                for cell in row.cells:
                    docx_parts.append(cell.text)
        docx_text = "\n".join(docx_parts)
        self.assertIn("Cảng Cát Lái", docx_text)
        self.assertIn("Loại hàng:", docx_text)
        self.assertIn("Hàng đóng bao", docx_text)
        self.assertIn("Hàng đóng bao - Gạo - 100.000 MTS", docx_text)
        self.assertIn("Đại lý Phương Nam", docx_text)
        self.assertIn("Trần Minh Tuấn", docx_text)
        self.assertIn("Kiểm dịch thực vật", docx_text)
        self.assertNotIn("Loại tàu:", docx_text)

        xlsx_bytes = client.get(f"/api/vessels/{v_load['id']}/export/xlsx?lang=vi&tz_offset=7").content
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
        ws = wb.active
        xlsx_dump = " ".join(str(v) for row in ws.iter_rows(values_only=True) for v in row if v is not None)
        self.assertIn("Loại hàng:", xlsx_dump)
        self.assertIn("Hàng rời", xlsx_dump)
        self.assertIn("SGCL trực tiếp", xlsx_dump)
        self.assertIn("Cảng Phú Mỹ", xlsx_dump)
        self.assertIn("Nguyễn Văn Hùng", xlsx_dump)
        self.assertNotIn("Loại tàu:", xlsx_dump)

        pdf_bytes = client.get(f"/api/vessels/{v_disch['id']}/export/pdf?lang=vi&tz_offset=7").content
        p_doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        pdf_text = "\n".join(page.get_text("text") for page in p_doc)
        p_doc.close()
        self.assertIn("Cảng Cát Lái", pdf_text)
        self.assertIn("Trần Minh Tuấn", pdf_text)
        self.assertIn("Loại hàng:", pdf_text)
        self.assertNotIn("Loại tàu:", pdf_text)

    def test_04_real_multipart_upload_verify_and_legacy_schema_migration(self) -> None:
        client = TestClient(main.app)
        self._login(client, "sgcl_member", "Sgcl@123")

        eta_str = (datetime.now(timezone.utc) + timedelta(hours=20)).strftime("%Y-%m-%dT%H:%M:%SZ")
        c_res = client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV MULTIPART VERIFY",
                        "eta": eta_str,
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "LOADING_PORT",
                        "port_name": "Cảng Dung Quất",
                        "cargo_info": "Thép cuộn - 30.000 MTS",
                        "sub_agent": "",
                        "boarding_agent": "Phạm Quang Hải",
                        "is_agricultural": False,
                        "alert_before_hours": 24.0,
                        "alert_enabled": True,
                    }
                ]
            },
        )
        self.assertEqual(c_res.status_code, 200)
        vid = c_res.json()["created_vessels"][0]["id"]

        # Upload thực tế dạng multipart cả 3 file NOA sai/thiếu tên tàu
        upload_targets = [
            ("test_noa_wrong_vessel_prefix.pdf", "application/pdf", "WRONG_VESSEL"),
            (
                "test_noa_wrong_vessel_table.docx",
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                "WRONG_VESSEL",
            ),
            ("test_noa_no_vessel_name.pdf", "application/pdf", "UNVERIFIED_VESSEL"),
        ]
        for fname, mime, exp_err in upload_targets:
            with open(os.path.join(SAMPLE_DIR, fname), "rb") as fh:
                up = client.post(
                    f"/api/vessels/{vid}/upload",
                    files={"files": (fname, fh.read(), mime)},
                    data={"replace_existing": "false"},
                )
            self.assertEqual(up.status_code, 200, up.text)
            pf = up.json()["processed_files"][0]
            self.assertEqual(pf["doc_type"], "NOA")
            self.assertEqual(pf["is_wrong_vessel"], 1)
            self.assertEqual(pf["sync_status"], "STAGED_WARNING")
            noa_row = next(it for it in up.json()["vessel"]["checklist"] if it["doc_type"] == "NOA")
            self.assertEqual(noa_row["match_state"], "ORANGE")
            self.assertTrue(any(p["error_code"] == exp_err for p in noa_row["pending_files"]))

        # Xác nhận Đạt cho hạng mục NOA đang có pending_files -> chuyển sang GREEN
        ver = client.post(f"/api/vessels/{vid}/checklist/NOA/verify", json={"verified": True})
        self.assertEqual(ver.status_code, 200, ver.text)
        noa_after = next(it for it in ver.json()["vessel"]["checklist"] if it["doc_type"] == "NOA")
        self.assertEqual(noa_after["match_state"], "GREEN")
        self.assertEqual(len(noa_after["pending_files"]), 0)
        self.assertEqual(len(noa_after["files"]), 3)

        # Kiểm tra Legacy DB ALTER TABLE migration không làm mất dữ liệu tàu & file cũ
        legacy_db_path = os.path.join(self.tmp_root, "legacy_schema.db")
        l_conn = sqlite3.connect(legacy_db_path)
        l_conn.executescript(
            """
            CREATE TABLE users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                username TEXT UNIQUE NOT NULL,
                full_name TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                role TEXT NOT NULL,
                is_active INTEGER DEFAULT 1,
                created_at TEXT NOT NULL
            );
            CREATE TABLE audit_logs (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                timestamp TEXT NOT NULL,
                username TEXT NOT NULL,
                role TEXT NOT NULL,
                action TEXT NOT NULL,
                details TEXT NOT NULL
            );
            CREATE TABLE vessels (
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
            );
            CREATE TABLE checklist_items (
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
                note TEXT DEFAULT '✕ Chưa nộp'
            );
            CREATE TABLE uploaded_files (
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
                uploaded_at TEXT NOT NULL
            );
            """
        )
        now_s = database.now_utc_iso()
        l_conn.execute(
            "INSERT INTO users (username, full_name, password_hash, role, is_active, created_at) VALUES (?, ?, ?, 'OPS', 1, ?)",
            ("old_ops", "Old Ops", auth.hash_password("OldPass123"), now_s),
        )
        l_conn.execute(
            "INSERT INTO vessels (vessel_name, voyage_no, eta, eta_date, vessel_type, vessel_type_label, storage_folder, created_at) VALUES (?, '', ?, '2026-11-22', 'BULK_CARRIER', 'Tàu hàng rời', './storage/2026-11-22_MV_LEGACY_SAFE/', ?)",
            ("MV LEGACY SAFE", eta_str, now_s),
        )
        legacy_vid = l_conn.execute("SELECT last_insert_rowid()").fetchone()[0]
        l_conn.execute(
            "INSERT INTO uploaded_files (vessel_id, original_filename, stored_filename, file_path, file_ext, doc_type, uploaded_at) VALUES (?, 'crew.docx', '[CREW_LICENSES]_MV_LEGACY_SAFE.docx', '[CREW_LICENSES]_MV_LEGACY_SAFE.docx', '.docx', 'CREW_LICENSES', ?)",
            (legacy_vid, now_s),
        )
        l_conn.execute(
            "INSERT INTO uploaded_files (vessel_id, original_filename, stored_filename, file_path, file_ext, doc_type, uploaded_at) VALUES (?, 'pilot.pdf', '[PILOTAGE_INWARD]_MV_LEGACY_SAFE.pdf', '[PILOTAGE_INWARD]_MV_LEGACY_SAFE.pdf', '.pdf', 'PILOTAGE_INWARD', ?)",
            (legacy_vid, now_s),
        )
        l_conn.commit()
        l_conn.close()

        saved_db = database.DB_PATH
        try:
            database.DB_PATH = legacy_db_path
            database.init_db()
            self.assertEqual(database.get_user_by_username("old_ops")["role"], "SGCL")
            v_list = database.get_all_vessels()
            self.assertEqual(len(v_list), 1)
            v_mig = v_list[0]
            self.assertEqual(v_mig["vessel_name"], "MV LEGACY SAFE")
            self.assertEqual(v_mig["vessel_type_label"], "Hàng rời")
            self.assertEqual(v_mig["port_operation"], "LOADING_PORT")
            self.assertEqual(v_mig["is_animal_product"], False)
            self.assertEqual(v_mig["alert_before_hours"], 24.0)
            self.assertTrue(v_mig["alert_enabled"])
            self.assertEqual(len(v_mig["checklist"]), 15)
            mig_codes = [c["doc_type"] for c in v_mig["checklist"]]
            self.assertIn("CREW_DOCS", mig_codes)
            self.assertIn("BERTH_PILOT_TUG_REQ", mig_codes)
            self.assertNotIn("CREW_LICENSES", mig_codes)
            self.assertNotIn("PILOTAGE_INWARD", mig_codes)
            self.assertEqual(v_mig["completed_checklist_count"], 2)
        finally:
            database.DB_PATH = saved_db

    # -------------------- TEST MỤC 1, 2, 4: FRONTEND HTML CHECKS --------------------
    def test_05_frontend_ui_features_present(self) -> None:
        html_path = os.path.join(main.STATIC_DIR, "index.html")
        with open(html_path, "r", encoding="utf-8") as f:
            html = f.read()

        # Mục 1: Alarm UI + Test Sound + Repeat Every 60s + Acknowledge
        self.assertIn("navbarAlarmBtn", html)
        self.assertIn("getVesselAlarmState", html)
        self.assertIn("playAlarmChime", html)
        self.assertIn("testAlarmSound", html)
        self.assertIn("toggleAlarmSound", html)
        self.assertIn("acknowledgeVesselAlarm", html)
        self.assertIn("portcall_alarm_sound", html)
        self.assertIn("Notification.requestPermission", html)
        self.assertIn("30000", html)
        self.assertIn("openQuickAlarmModal", html)

        # Mục 2: Search input & Loại hàng (thuần Tiếng Việt, bỏ nút đổi ngôn ngữ EN & bỏ auto-sync 25s)
        self.assertIn("vesselSearchInput", html)
        self.assertIn("normalizeSearchText", html)
        self.assertIn("searchQuery", html)
        self.assertIn("Loại hàng", html)
        self.assertIn("Hàng rời", html)
        self.assertNotIn("Loại tàu", html)
        self.assertNotIn("Vessel Type", html)
        self.assertNotIn("id=\"langSelect\"", html)
        self.assertNotIn("id=\"mobileLangSelect\"", html)
        self.assertNotIn("startDriveAutoSyncTimer", html)

        # UX tối ưu Render Free: Skeleton, Sequential Upload Progress, 6s Undo Toast, Scroll Preservation
        for ux_marker in [
            "isInitialLoading",
            "isDetailLoading",
            "uploadProgress",
            "triggerToastUndo",
            "captureScrollState",
            "restoreScrollState",
            "↺ Hoàn tác",
        ]:
            self.assertIn(ux_marker, html, f"Missing UX marker: {ux_marker}")

        # Mục 3 & 5: Extended metadata inputs, Kiểm dịch động vật & Chủ sở hữu Drive
        for field in [
            "port_operation",
            "port_name",
            "cargo_info",
            "sub_agent",
            "boarding_agent",
            "is_agricultural",
            "is_animal_product",
            "alert_before_hours",
            "alert_enabled",
            "drive_owner_email",
            "driveOwnerEmailLabel",
        ]:
            self.assertIn(field, html)

        # Mục 4: Strictly 2 roles ADMIN & SGCL on login / modals (no ops_kien / viewer demo buttons)
        self.assertIn("sgcl_member", html)
        self.assertNotIn("ops_kien", html)
        self.assertNotIn("View@123", html)

        # Mobile, Tablet & Fluid Zoom-Safe Responsive Master-Detail UI Markers
        for marker in [
            "mobileMenuBtn",
            "mobileMenuOpen",
            "mobileView",
            "mobileBackBtn",
            "backToVesselList",
            "md:hidden",
            "hidden md:block",
            "xl:hidden",
            "mobile-only-1200",
            "workspace-shell",
            "workspace-aside",
            "workspace-main",
            "vessel-meta-grid",
            "minmax(210px, 1fr)",
            "wrap-anywhere",
            "deleteUserTarget",
            "openDeleteUserModal",
            "confirmDeleteUser",
            "max-w-[95vw]",
            "max-h-[90vh]",
            "overflow-x-auto",
        ]:
            self.assertIn(marker, html, f"Missing responsive UI marker: {marker}")
        self.assertNotIn("onedrive", html.lower())

    # -------------------- TEST PHẦN 1: ZONE-WEIGHTED SCORING & STRICT VESSEL PARSER ([NOA]_MV_ONE.pdf) --------------------
    def test_06_real_world_noa_mv_one_zone_scoring_and_strict_vessel(self) -> None:
        noa_path = os.path.join(self.tmp_root, "[NOA]_MV_ONE.pdf")
        noa_bytes = _create_real_noa_mv_one_pdf_bytes()
        with open(noa_path, "wb") as f:
            f.write(noa_bytes)

        # TEST 1: Upload vào tàu MV ONE -> bắt buộc phân loại NOA và HỢP LỆ (không báo Sai tàu: Pilot)
        for test_fname in ["[NOA]_MV_ONE.pdf", "document_001.pdf"]:
            res_ok = parse_and_validate_file(noa_path, test_fname, "MV ONE")
            self.assertEqual(res_ok["doc_type"], "NOA", res_ok)
            self.assertEqual(res_ok["is_wrong_vessel"], 0, res_ok)
            self.assertEqual(res_ok["error_code"], "", res_ok)
            self.assertEqual(normalize_vessel_name(res_ok["detected_vessel_name"]), "ONE", res_ok)
            self.assertNotIn("PILOT", res_ok["detected_vessel_name"].upper())

        # TEST 2: Upload chính file [NOA]_MV_ONE.pdf vào tàu MV HAI AN -> báo WRONG_VESSEL là MV ONE (KHÔNG phải Pilot)
        for test_fname in ["[NOA]_MV_ONE.pdf", "document_001.pdf"]:
            res_wrong = parse_and_validate_file(noa_path, test_fname, "MV HAI AN")
            self.assertEqual(res_wrong["doc_type"], "NOA", res_wrong)
            self.assertEqual(res_wrong["is_wrong_vessel"], 1, res_wrong)
            self.assertEqual(res_wrong["error_code"], "WRONG_VESSEL", res_wrong)
            self.assertEqual(normalize_vessel_name(res_wrong["detected_vessel_name"]), "ONE", res_wrong)
            self.assertNotIn("PILOT", res_wrong["detected_vessel_name"].upper())
            self.assertNotIn("PILOT", res_wrong["error_message"].upper())

        # TEST 3: Upload HTTP thực tế lên tàu MV ONE (hợp lệ -> GREEN) và tàu MV HAI AN (sai tàu -> STAGED_WARNING MV ONE)
        client = TestClient(main.app)
        self._login(client, "sgcl_member", "Sgcl@123")
        eta_str = (datetime.now(timezone.utc) + timedelta(hours=12)).strftime("%Y-%m-%dT%H:%M:%SZ")
        c_res = client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV ONE",
                        "eta": eta_str,
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "DISCHARGING_PORT",
                        "port_name": "Cảng Cái Mép",
                        "cargo_info": "Than đá - 50.000 MTS",
                        "sub_agent": "",
                        "boarding_agent": "Nguyễn Văn Hùng",
                        "is_agricultural": True,
                        "alert_before_hours": 24.0,
                        "alert_enabled": True,
                    }
                ]
            },
        )
        self.assertEqual(c_res.status_code, 200, c_res.text)
        one_id = c_res.json()["created_vessels"][0]["id"]

        up_one = client.post(
            f"/api/vessels/{one_id}/upload",
            files={"files": ("[NOA]_MV_ONE.pdf", noa_bytes, "application/pdf")},
            data={"replace_existing": "false"},
        )
        self.assertEqual(up_one.status_code, 200, up_one.text)
        pf_one = up_one.json()["processed_files"][0]
        self.assertEqual(pf_one["doc_type"], "NOA")
        self.assertEqual(pf_one["is_wrong_vessel"], 0)
        self.assertEqual(pf_one["sync_status"], "LOCAL")
        noa_one_row = next(it for it in up_one.json()["vessel"]["checklist"] if it["doc_type"] == "NOA")
        self.assertEqual(noa_one_row["match_state"], "GREEN")
        self.assertEqual(len(noa_one_row["pending_files"]), 0)

        vessels_list = client.get("/api/vessels").json()["vessels"]
        hai_an = next(v for v in vessels_list if v["vessel_name"] == "MV HAI AN")
        up_haian = client.post(
            f"/api/vessels/{hai_an['id']}/upload",
            files={"files": ("[NOA]_MV_ONE.pdf", noa_bytes, "application/pdf")},
            data={"replace_existing": "false"},
        )
        self.assertEqual(up_haian.status_code, 200, up_haian.text)
        pf_ha = up_haian.json()["processed_files"][0]
        self.assertEqual(pf_ha["doc_type"], "NOA")
        self.assertEqual(pf_ha["is_wrong_vessel"], 1)
        self.assertEqual(pf_ha["sync_status"], "STAGED_WARNING")
        self.assertNotIn("PILOT", pf_ha["error_message"].upper())
        noa_ha_row = next(it for it in up_haian.json()["vessel"]["checklist"] if it["doc_type"] == "NOA")
        self.assertEqual(noa_ha_row["match_state"], "ORANGE")
        self.assertTrue(
            any(
                p["error_code"] == "WRONG_VESSEL"
                and normalize_vessel_name(p["detected_vessel_name"]) == "ONE"
                and "PILOT" not in p["detected_vessel_name"].upper()
                for p in noa_ha_row["pending_files"]
            ),
            noa_ha_row["pending_files"],
        )

        # TEST 4: Blacklist, Fail-Closed với tên tàu ngắn 'ONE', nhãn Việt rõ ràng & bộ 18 file mẫu
        self.assertEqual(
            extract_vessel_candidates("Mũi Vũng Tàu (Vung Tau Pilot Station)\nTàu hàng rời\nPilot Boat\nLOA / Beam: 185m / 30m"),
            [],
        )

        # File có chữ thường 'one copy' nhưng KHÔNG có nhãn/tiền tố MV ONE -> phải chặn UNVERIFIED_VESSEL
        ambig_path = os.path.join(self.tmp_root, "ambig_one.pdf")
        with open(ambig_path, "wb") as f:
            f.write(_create_valid_vn_tau_noa_pdf_bytes("Please submit one copy before berthing at Pilot Station"))
        res_ambig = parse_and_validate_file(ambig_path, "document_ambig.pdf", "MV ONE")
        self.assertEqual(res_ambig["doc_type"], "NOA")
        self.assertEqual(res_ambig["is_wrong_vessel"], 1)
        self.assertEqual(res_ambig["error_code"], "UNVERIFIED_VESSEL")

        # Nhãn tiếng Việt tường minh (Nguồn A & B2): 'Tên tàu: Bình Hòa' & 'Thuyền trưởng tàu Bình Hòa'
        for line_vn in ["Tên tàu: Bình Hòa", "Thuyền trưởng tàu Bình Hòa xác nhận"]:
            vn_strict_path = os.path.join(self.tmp_root, "vn_strict.pdf")
            with open(vn_strict_path, "wb") as f:
                f.write(_create_valid_vn_tau_noa_pdf_bytes(line_vn))
            res_strict = parse_and_validate_file(vn_strict_path, "document_vn.pdf", "MV BINH HOA")
            self.assertEqual(res_strict["is_wrong_vessel"], 0, (line_vn, res_strict))

        # File chỉ chứa thông số kỹ thuật 'LOA / Beam: 185m', 'Arrival Draft: 9.2m', 'Pilot Station' -> UNCLASSIFIED
        spec_only_path = os.path.join(self.tmp_root, "spec_notes.pdf")
        with open(spec_only_path, "wb") as f:
            doc_s = fitz.open()
            pg = doc_s.new_page(width=595, height=842)
            tw_s = fitz.TextWriter(pg.rect)
            tw_s.append(fitz.Point(48, 60), "PORT TECHNICAL SHEET", fontsize=13)
            tw_s.append(fitz.Point(48, 90), "Vessel Name: MV BINH HOA", fontsize=10)
            tw_s.append(fitz.Point(48, 115), "LOA / Beam: 185.0 m / 30.2 m", fontsize=10)
            tw_s.append(fitz.Point(48, 140), "Arrival Draft: 9.2 m", fontsize=10)
            tw_s.append(fitz.Point(48, 165), "ROB on Arrival: FO 450 MT / DO 80 MT", fontsize=10)
            tw_s.append(fitz.Point(48, 190), "Vung Tau Pilot Station", fontsize=10)
            tw_s.write_text(pg)
            f.write(doc_s.tobytes())
            doc_s.close()
        res_spec = parse_and_validate_file(spec_only_path, "technical_sheet.pdf", "MV BINH HOA")
        self.assertEqual(res_spec["doc_type"], "UNCLASSIFIED", res_spec)

        # Kiểm tra toàn bộ 21 file mẫu chuẩn + 1 file bổ sung phân loại chính xác 100%
        expected_samples = {
            "01_loa_appointment.pdf": "LOA",
            "02_noa_notice_of_arrival.pdf": "NOA",
            "03_shipping_instruction.docx": "SI",
            "04_general_declaration.docx": "GENERAL_DECL",
            "05_ships_certificates.pdf": "SHIPS_CERTS",
            "06_list_of_certificates.xlsx": "LIST_OF_CERTS",
            "07_crew_licenses_coe_coc.docx": "CREW_DOCS",
            "08_estimated_arrival_draft.pdf": "ARRIVAL_DRAFT",
            "09_rob_bunker_freshwater.pdf": "ROB",
            "10_last_port_clearance.pdf": "LAST_PORT_CLEARANCE",
            "11_vietnam_declaration_form.pdf": "VN_DECLARATION",
            "12_voyage_memo.pdf": "VOYAGE_MEMO",
            "13_pilotage_order_inward.pdf": "BERTH_PILOT_TUG_REQ",
            "14_cargo_manifest.pdf": "CARGO_MANIFEST",
            "15_bill_of_lading.pdf": "BILL_OF_LADING",
            "16_stowage_plan.xlsx": "STOWAGE_PLAN",
            "17_phytosanitary_certificate.pdf": "PHYTOSANITARY",
            "18_mates_receipt.pdf": "MATES_RECEIPT",
            "19_loa_bl_authorization.pdf": "LOA_BL_AUTH",
            "20_veterinary_health_certificate.pdf": "VETERINARY_CERT",
            "21_anchorage_request.pdf": "ANCHORAGE_REQ",
            "phu_luc_hop_dong_bo_sung.pdf": "UNCLASSIFIED",
        }
        for fname, exp_code in expected_samples.items():
            res_s = parse_and_validate_file(os.path.join(SAMPLE_DIR, fname), fname, "MV BINH HOA")
            self.assertEqual(res_s["doc_type"], exp_code, (fname, res_s))
            if exp_code != "UNCLASSIFIED":
                self.assertEqual(res_s["is_wrong_vessel"], 0, (fname, res_s))

    # -------------------- TEST REPORT WEB NEW: PDF/DOCX/XLSX ZERO OVERLAP & WRAP --------------------
    def test_07_report_exports_zero_overlap_and_wrap(self) -> None:
        client = TestClient(main.app)
        self._login(client, "sgcl_member", "Sgcl@123")

        eta_long = (datetime.now(timezone.utc) + timedelta(hours=18)).strftime("%Y-%m-%dT%H:%M:%SZ")
        c_res = client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV ULTRA LONG METADATA REPORT 2026",
                        "eta": eta_long,
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "LOADING_PORT",
                        "port_name": "Cảng Quốc Tế SP-PSA & Cảng Tân Cảng Cái Mép Thị Vải Bến Số 2",
                        "cargo_info": "Hàng rời nông sản khô - Khô đậu tương Argentina nhập khẩu nguyên tàu - 72.500 MTS",
                        "sub_agent": "Công ty Cổ phần Đại lý Hàng hải Phương Nam Chi nhánh Vũng Tàu",
                        "boarding_agent": "Nguyễn Hoàng Long (SĐT: 0909-123-456 · Ca trực đêm)",
                        "is_agricultural": True,
                        "is_animal_product": True,
                        "alert_before_hours": 24.0,
                        "alert_enabled": True,
                    },
                    {
                        "vessel_name": "MV BATCH SECOND VESSEL 2026",
                        "eta": eta_long,
                        "vessel_type": "EQUIPMENT_CARGO",
                        "port_operation": "DISCHARGING_PORT",
                        "port_name": "Cảng Đình Vũ Hải Phòng - Bến Cầu 3",
                        "cargo_info": "Thiết bị siêu trường siêu trọng - Tua bin điện gió - 18.200 CBM",
                        "sub_agent": "",
                        "boarding_agent": "Lê Quốc Bảo",
                        "is_agricultural": False,
                        "alert_before_hours": 12.0,
                        "alert_enabled": True,
                    },
                ]
            },
        )
        self.assertEqual(c_res.status_code, 200, c_res.text)
        v1 = c_res.json()["created_vessels"][0]
        v2 = c_res.json()["created_vessels"][1]

        # Nạp thêm 1 chứng từ có tên dài để kiểm tra word-wrap trong bảng checklist PDF/DOCX/XLSX
        pdf_doc = fitz.open()
        pg = pdf_doc.new_page(width=595, height=842)
        font_path = os.path.join(main.FONTS_DIR, "DejaVuSans.ttf")
        f_obj = fitz.Font(fontfile=font_path) if os.path.exists(font_path) else fitz.Font("helv")
        tw = fitz.TextWriter(pg.rect)
        tw.append(fitz.Point(50, 80), "NOTICE OF ARRIVAL (NOA)", font=f_obj, fontsize=14)
        tw.append(fitz.Point(50, 110), "Vessel Name: MV ULTRA LONG METADATA REPORT 2026", font=f_obj, fontsize=11)
        tw.append(fitz.Point(50, 135), "Arrival Port: Cai Mep Thi Vai", font=f_obj, fontsize=10)
        tw.write_text(pg)
        long_pdf_bytes = pdf_doc.tobytes()
        pdf_doc.close()

        up_res = client.post(
            f"/api/vessels/{v1['id']}/upload",
            files=[(
                "files",
                ("super_long_sample_filename_without_spaces_for_table_wrap_check_2026.pdf", long_pdf_bytes, "application/pdf"),
            )],
            data={"replace_existing": "false"},
        )
        self.assertEqual(up_res.status_code, 200, up_res.text)

        # 1) Single & Batch PDF: Zero text overlap & Unicode wrap
        for pdf_url in [
            f"/api/vessels/{v1['id']}/export/pdf?lang=vi&tz_offset=7",
            f"/api/vessels/batch-export/pdf?ids={v1['id']},{v2['id']}&lang=vi&tz_offset=7",
        ]:
            resp = client.get(pdf_url)
            self.assertEqual(resp.status_code, 200, pdf_url)
            p_doc = fitz.open(stream=resp.content, filetype="pdf")
            raw_text = "\n".join(page.get_text("text") for page in p_doc)
            flat_text = " ".join(raw_text.split())

            # Tuyệt đối không còn lỗi dính chuỗi ETA + Tiến độ & đã đổi sang Loại hàng
            self.assertNotIn("24hTiến độ", flat_text)
            self.assertNotIn("Loại tàu:", flat_text)
            self.assertIn("Loại hàng:", flat_text)
            self.assertIn("Hàng rời", flat_text)
            self.assertIn("Kiểm dịch thực vật", flat_text)
            self.assertIn("Kiểm dịch động vật", flat_text)
            self.assertIn("Trước 24h", flat_text)
            self.assertIn("Tiến độ", flat_text)
            self.assertIn("Cảng Quốc Tế SP-PSA", flat_text)
            self.assertIn("Khô đậu tương Argentina", flat_text)
            self.assertIn("Nguyễn Hoàng Long", flat_text)

            # Kiểm tra hình học bounding box giữa cột trái và cột phải bảng Metadata trên trang 1
            meta_spans = []
            page0_dict = p_doc[0].get_text("dict")
            for block in page0_dict.get("blocks", []):
                for line in block.get("lines", []):
                    for sp in line.get("spans", []):
                        txt = (sp.get("text") or "").strip()
                        if not txt:
                            continue
                        x0, y0, x1, y1 = sp["bbox"]
                        if 85 <= y0 <= 230:
                            meta_spans.append((txt, x0, y0, x1, y1))

            # Kiểm tra span bên trái (x0 < 280) KHÔNG vượt quá ranh giới giữa 2 cột (~297.5pt) hoặc đè span bên phải
            left_spans = [s for s in meta_spans if s[1] < 285]
            right_spans = [s for s in meta_spans if s[1] >= 285]
            self.assertTrue(left_spans and right_spans, "Expected two metadata columns in PDF")
            min_right_x0 = min(s[1] for s in right_spans)
            for l_txt, lx0, ly0, lx1, ly1 in left_spans:
                # Bỏ qua banner tiêu đề trên cùng nếu nằm < 120pt và dài toàn trang
                if ly0 < 120 and lx1 > 310:
                    continue
                self.assertLessEqual(
                    lx1,
                    min_right_x0 + 0.5,
                    f"Left metadata span '{l_txt}' (x1={lx1:.1f}) overlaps right column (min x0={min_right_x0:.1f})",
                )
            p_doc.close()

        # 2) DOCX: 2-column Metadata table present & long Vietnamese strings preserved
        docx_resp = client.get(f"/api/vessels/{v1['id']}/export/docx?lang=vi&tz_offset=7")
        self.assertEqual(docx_resp.status_code, 200)
        d_obj = docx.Document(io.BytesIO(docx_resp.content))
        self.assertGreaterEqual(len(d_obj.tables), 2)
        meta_tbl_text = "\n".join(c.text for row in d_obj.tables[0].rows for c in row.cells)
        self.assertIn("Cảng Quốc Tế SP-PSA", meta_tbl_text)
        self.assertIn("Khô đậu tương Argentina", meta_tbl_text)

        # 3) XLSX (Single & Batch): wrap_text=True and dynamic row height >= 20
        single_xlsx = client.get(f"/api/vessels/{v1['id']}/export/xlsx?lang=vi&tz_offset=7")
        self.assertEqual(single_xlsx.status_code, 200)
        wb_s = openpyxl.load_workbook(io.BytesIO(single_xlsx.content))
        ws_s = wb_s.active
        self.assertTrue(ws_s["B6"].alignment.wrap_text)
        self.assertTrue(ws_s["D6"].alignment.wrap_text)
        self.assertGreaterEqual(ws_s.row_dimensions[5].height or 0, 22)

        batch_xlsx = client.get(f"/api/vessels/batch-export/xlsx?ids={v1['id']},{v2['id']}&lang=vi&tz_offset=7")
        self.assertEqual(batch_xlsx.status_code, 200)
        wb_b = openpyxl.load_workbook(io.BytesIO(batch_xlsx.content))
        ws_sum = wb_b.active
        self.assertTrue(ws_sum["B5"].alignment.wrap_text)
        self.assertGreaterEqual(ws_sum.row_dimensions[5].height or 0, 18)

    # -------------------- TEST REPORT WEB NEW: SAFE ADMIN ACCOUNT DELETION & NO ONEDRIVE --------------------
    def test_08_delete_user_safety_rules_and_audit(self) -> None:
        from fastapi import BackgroundTasks, HTTPException

        # Xác nhận tuyệt đối KHÔNG có dấu vết OneDrive trong mã nguồn & giao diện
        for rel_path in ["main.py", "database.py", "gdrive_bridge_client.py", os.path.join("static", "index.html")]:
            full_path = os.path.join(os.path.dirname(main.__file__), rel_path)
            with open(full_path, "r", encoding="utf-8") as fh:
                self.assertNotIn("onedrive", fh.read().lower(), f"Found unexpected OneDrive reference in {rel_path}")

        # 1) SGCL user không được quyền xóa tài khoản (403)
        sgcl_client = TestClient(main.app)
        self._login(sgcl_client, "sgcl_member", "Sgcl@123")
        r_forbid = sgcl_client.delete("/api/users/1")
        self.assertEqual(r_forbid.status_code, 403)

        # 2) Admin tạo 1 tài khoản SGCL tạm + 1 tài khoản ADMIN phụ để kiểm tra đầy đủ ràng buộc
        admin_client = TestClient(main.app)
        admin_user = self._login(admin_client, "admin", "Admin@123")

        # Tạo tài khoản SGCL để test xóa & giữ nguyên file/audit log
        r_create_sgcl = admin_client.post(
            "/api/users",
            json={"username": "temp_sgcl_del", "full_name": "Temp SGCL", "password": "Password123", "role": "SGCL"},
        )
        self.assertEqual(r_create_sgcl.status_code, 200, r_create_sgcl.text)
        temp_sgcl = next(u for u in r_create_sgcl.json()["users"] if u["username"] == "temp_sgcl_del")

        # Đăng nhập bằng tài khoản temp_sgcl_del để tạo tàu + upload file nhằm tạo lịch sử & file liên quan
        temp_client = TestClient(main.app)
        self._login(temp_client, "temp_sgcl_del", "Password123")
        eta_iso = (datetime.now(timezone.utc) + timedelta(hours=30)).strftime("%Y-%m-%dT%H:%M:%SZ")
        v_res = temp_client.post(
            "/api/vessels/batch",
            json={
                "vessels": [{
                    "vessel_name": "MV KEEP DOCS AFTER DELETE",
                    "eta": eta_iso,
                    "vessel_type": "BULK_CARRIER",
                    "port_operation": "LOADING_PORT",
                }]
            },
        )
        self.assertEqual(v_res.status_code, 200)
        kept_vid = v_res.json()["created_vessels"][0]["id"]
        sim_res = temp_client.post(
            f"/api/vessels/{kept_vid}/simulate-sample",
            json={"filenames": ["01_loa_appointment.pdf"]},
        )
        self.assertEqual(sim_res.status_code, 200)

        # Chặn tự xóa chính mình (400)
        r_self = admin_client.delete(f"/api/users/{admin_user['id']}")
        self.assertEqual(r_self.status_code, 400)

        # Xóa user không tồn tại (404)
        r_missing = admin_client.delete("/api/users/999999")
        self.assertEqual(r_missing.status_code, 404)

        # Xóa tài khoản temp_sgcl_del -> thành công 200, không mất tàu / file / audit log cũ
        r_del_sgcl = admin_client.delete(f"/api/users/{temp_sgcl['id']}")
        self.assertEqual(r_del_sgcl.status_code, 200, r_del_sgcl.text)
        remaining_usernames = [u["username"] for u in r_del_sgcl.json()["users"]]
        self.assertNotIn("temp_sgcl_del", remaining_usernames)

        # User đã xóa không đăng nhập lại được nữa
        r_relogin = temp_client.post("/api/auth/login", json={"username": "temp_sgcl_del", "password": "Password123"})
        self.assertEqual(r_relogin.status_code, 401)

        # Tàu & chứng từ đã upload bởi temp_sgcl_del vẫn nguyên vẹn
        v_detail = admin_client.get(f"/api/vessels/{kept_vid}").json()
        loa_item = next(it for it in v_detail["checklist"] if it["doc_type"] == "LOA")
        self.assertEqual(len(loa_item["files"]), 1)
        self.assertEqual(loa_item["files"][0]["uploaded_by"], "temp_sgcl_del")

        # Audit logs vẫn còn CREATE_VESSEL và có thêm DELETE_USER
        logs_res = admin_client.get("/api/audit-logs")
        self.assertEqual(logs_res.status_code, 200)
        actions = [l["action"] for l in logs_res.json()["logs"]]
        self.assertIn("CREATE_VESSEL", actions)
        self.assertIn("DELETE_USER", actions)

        # Tạo ADMIN phụ -> count_active_admins == 2 -> xóa ADMIN phụ thành công -> count_active_admins == 1
        r_create_adm2 = admin_client.post(
            "/api/users",
            json={"username": "admin_secondary_del", "full_name": "Admin 2", "password": "Password123", "role": "ADMIN"},
        )
        self.assertEqual(r_create_adm2.status_code, 200)
        adm2 = next(u for u in r_create_adm2.json()["users"] if u["username"] == "admin_secondary_del")
        self.assertGreaterEqual(database.count_active_admins(), 2)
        self.assertEqual(admin_client.delete(f"/api/users/{adm2['id']}").status_code, 200)
        self.assertEqual(database.count_active_admins(), 1)

        # Bảo vệ Quản trị viên hoạt động cuối cùng (kể cả khi được gọi từ phiên hệ thống khác ID)
        with self.assertRaises(HTTPException) as ctx:
            main.api_delete_user(
                user_id=admin_user["id"],
                background_tasks=BackgroundTasks(),
                current_user={"id": 99999, "username": "sys_admin", "role": "ADMIN"},
            )
        self.assertEqual(ctx.exception.status_code, 400)
        self.assertIn("cuối cùng", ctx.exception.detail)

    # -------------------- TEST MỤC 3, 4, 5: CHECKLISTS 15/19+2, PARSER DISAMBIGUATION, DRIVE OWNER & GS ES5 --------------------
    def test_09_new_checklists_parser_disambiguation_and_drive_owner_es5(self) -> None:
        client = TestClient(main.app)
        self._login(client, "sgcl_member", "Sgcl@123")
        eta_iso = (datetime.now(timezone.utc) + timedelta(hours=30)).strftime("%Y-%m-%dT%H:%M:%SZ")

        # 1) Tạo tàu Cảng xếp (15 mặc định) & Cảng dỡ (19 mặc định), bật/tắt 2 checkbox Kiểm dịch -> 17 & 21
        res = client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV TEST QUARANTINE LOAD",
                        "eta": eta_iso,
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "LOADING_PORT",
                        "is_agricultural": False,
                        "is_animal_product": False,
                    },
                    {
                        "vessel_name": "MV TEST QUARANTINE DISCH",
                        "eta": eta_iso,
                        "vessel_type": "EQUIPMENT_CARGO",
                        "port_operation": "DISCHARGING_PORT",
                        "is_agricultural": False,
                        "is_animal_product": False,
                    },
                ]
            },
        )
        self.assertEqual(res.status_code, 200, res.text)
        v_l, v_d = res.json()["created_vessels"]
        self.assertEqual(v_l["vessel_type_label"], "Hàng rời")
        self.assertEqual(v_d["vessel_type_label"], "Hàng thiết bị")
        self.assertEqual(v_l["total_checklist_count"], 15)
        self.assertEqual(v_d["total_checklist_count"], 19)

        # Nạp LOA vào v_d trước khi bật/tắt checkbox kiểm dịch để chứng minh file đã nộp không bị mất
        self.assertEqual(
            client.post(f"/api/vessels/{v_d['id']}/simulate-sample", json={"filenames": ["01_loa_appointment.pdf"]}).status_code,
            200,
        )

        # Bật Nông sản -> Loading=16, Discharging=20
        up_l1 = client.put(
            f"/api/vessels/{v_l['id']}",
            json={"vessel_name": v_l["vessel_name"], "eta": eta_iso, "is_agricultural": True, "is_animal_product": False},
        ).json()["vessel"]
        self.assertEqual(up_l1["total_checklist_count"], 16)
        self.assertEqual([c["doc_type"] for c in up_l1["checklist"]][-1], "PHYTOSANITARY")

        # Bật thêm Động vật -> Loading=17, Discharging=21 (LOA đã nộp vẫn giữ nguyên)
        up_l2 = client.put(
            f"/api/vessels/{v_l['id']}",
            json={"vessel_name": v_l["vessel_name"], "eta": eta_iso, "is_agricultural": True, "is_animal_product": True},
        ).json()["vessel"]
        self.assertEqual(up_l2["total_checklist_count"], 17)
        self.assertEqual([c["doc_type"] for c in up_l2["checklist"]][-2:], ["PHYTOSANITARY", "VETERINARY_CERT"])

        up_d2 = client.put(
            f"/api/vessels/{v_d['id']}",
            json={"vessel_name": v_d["vessel_name"], "eta": eta_iso, "is_agricultural": True, "is_animal_product": True},
        ).json()["vessel"]
        self.assertEqual(up_d2["total_checklist_count"], 21)
        self.assertEqual(up_d2["completed_checklist_count"], 1)
        d2_codes = [c["doc_type"] for c in up_d2["checklist"]]
        self.assertEqual(d2_codes[4:7], ["BILL_OF_LADING", "PHYTOSANITARY", "VETERINARY_CERT"])

        # Tắt Nông sản, chỉ giữ Động vật -> Discharging=20 (chỉ còn VETERINARY_CERT)
        up_d_animal = client.put(
            f"/api/vessels/{v_d['id']}",
            json={"vessel_name": v_d["vessel_name"], "eta": eta_iso, "is_agricultural": False, "is_animal_product": True},
        ).json()["vessel"]
        self.assertEqual(up_d_animal["total_checklist_count"], 20)
        d_a_codes = [c["doc_type"] for c in up_d_animal["checklist"]]
        self.assertNotIn("PHYTOSANITARY", d_a_codes)
        self.assertIn("VETERINARY_CERT", d_a_codes)
        self.assertEqual(up_d_animal["completed_checklist_count"], 1)

        # 2) Test Parser phân biệt LOA vs LOA_BL_AUTH, PHYTOSANITARY vs VETERINARY_CERT, ANCHORAGE_REQ, BERTH_PILOT_TUG_REQ, CREW_DOCS
        def _make_pdf(title_txt: str, body_lines: list[str]) -> str:
            p_out = os.path.join(self.tmp_root, f"syn_{abs(hash(title_txt))}.pdf")
            create_pdf_file(p_out, title=title_txt, subtitle="MV BINH HOA", lines=["Vessel Name: MV BINH HOA", *body_lines])
            return p_out

        cases = [
            (
                "LETTER OF APPOINTMENT (LOA)",
                ["Chứng nhận chỉ định đại lý tại cảng xếp hàng."],
                "appointment_agent.pdf",
                "LOA",
            ),
            (
                "LOA - LETTER OF AUTHORIZATION",
                ["Ủy quyền đóng dấu vận đơn và ký Bill of Lading thay Thuyền trưởng."],
                "19_loa_bl_authorization.pdf",
                "LOA_BL_AUTH",
            ),
            (
                "PHYTOSANITARY CERTIFICATE",
                ["Giấy chứng nhận kiểm dịch thực vật đối với nông sản."],
                "phyto_generic.pdf",
                "PHYTOSANITARY",
            ),
            (
                "VETERINARY HEALTH CERTIFICATE",
                ["Giấy chứng nhận kiểm dịch động vật & sản phẩm động vật."],
                "animal_generic.pdf",
                "VETERINARY_CERT",
            ),
            (
                "CÔNG VĂN XIN NEO ĐẬU TÀU",
                ["Đề nghị chấp thuận vị trí neo đậu tàu (Permission to Anchor)."],
                "anchorage_letter.pdf",
                "ANCHORAGE_REQ",
            ),
            (
                "YÊU CẦU CẦU BẾN, HOA TIÊU VÀ TÀU LAI",
                ["Đăng ký bố trí cầu bến, Pilotage Order & Tugboat Order."],
                "berth_pilot_tug.pdf",
                "BERTH_PILOT_TUG_REQ",
            ),
            (
                "CREW DOCUMENTS - PASSPORT & CERTIFICATES",
                ["Danh sách hộ chiếu, chứng chỉ COC, GOC/GMDSS, SSO, Watchkeeping."],
                "crew_passports.pdf",
                "CREW_DOCS",
            ),
        ]
        for title_txt, body_lns, up_fname, exp_doc in cases:
            pth = _make_pdf(title_txt, body_lns)
            parsed = parse_and_validate_file(pth, up_fname, "MV BINH HOA")
            self.assertEqual(parsed["doc_type"], exp_doc, (title_txt, up_fname, parsed))
            self.assertEqual(parsed["is_wrong_vessel"], 0, parsed)

        # 3) Test Drive Owner Email capture + API exposure & strict ES5 check trên google_drive_bridge.gs
        admin_client = TestClient(main.app)
        self._login(admin_client, "admin", "Admin@123")

        class _FakeResp:
            status_code = 200
            def json(self):
                return {
                    "ok": True,
                    "rootFolderUrl": "https://drive.google.com/drive/folders/fake-root",
                    "drive_owner_email": "lanpc.work825@gmail.com",
                }

        orig_post = gdrive_bridge_client.requests.post
        orig_main_enabled = main.is_bridge_enabled
        orig_cli_enabled = gdrive_bridge_client.is_bridge_enabled
        orig_url = os.environ.get("GDRIVE_BRIDGE_URL", "")
        try:
            os.environ["GDRIVE_BRIDGE_URL"] = "https://script.google.com/macros/s/fake-id/exec"
            gdrive_bridge_client.requests.post = lambda *a, **kw: _FakeResp()
            gdrive_bridge_client.is_bridge_enabled = lambda: True
            main.is_bridge_enabled = lambda: True

            st_resp = admin_client.get("/api/gdrive/status?refresh=true")
            self.assertEqual(st_resp.status_code, 200)
            self.assertEqual(st_resp.json()["drive_owner_email"], "lanpc.work825@gmail.com")
        finally:
            gdrive_bridge_client.requests.post = orig_post
            main.is_bridge_enabled = orig_main_enabled
            gdrive_bridge_client.is_bridge_enabled = orig_cli_enabled
            os.environ["GDRIVE_BRIDGE_URL"] = orig_url
            gdrive_bridge_client._last_sync_info["drive_owner_email"] = ""

        gs_path = os.path.join(os.path.dirname(main.__file__), "google_drive_bridge.gs")
        with open(gs_path, "r", encoding="utf-8") as gsf:
            gs_code = gsf.read()
        self.assertIn("drive_owner_email", gs_code)
        self.assertIn("Session.getEffectiveUser()", gs_code)
        self.assertIn("getOwner()", gs_code)
        # Kiểm tra cú pháp ES5 nghiêm ngặt (không import/export/const/let/arrow/template literal)
        # Strip comment và chuỗi nguyên khối cùng 1 pass để không làm vỡ "https://..." thành comment //
        stripped_gs = re.sub(
            r'/\*[\s\S]*?\*/|//[^\n]*|"(?:\\.|[^"\\])*"|\'(?:\\.|[^\'\\])*\'',
            lambda m: '""' if m.group(0)[0] in ('"', "'") else "",
            gs_code,
        )
        self.assertNotRegex(stripped_gs, r"(?<!\.)\b(?:import|export|const|let|class)\b")
        self.assertNotIn("=>", stripped_gs)
        self.assertNotIn("`", stripped_gs)

    # -------------------- TEST MỤC 10: GDRIVE_BRIDGE_URL PRIORITY & CONFIG VALIDATION --------------------
    def test_10_gdrive_bridge_env_priority_and_config_validation(self) -> None:
        orig_env_path = gdrive_bridge_client.ENV_FILE_PATH
        orig_url = os.environ.get("GDRIVE_BRIDGE_URL", "")
        orig_post = gdrive_bridge_client.requests.post
        orig_main_enabled = main.is_bridge_enabled
        orig_cli_enabled = gdrive_bridge_client.is_bridge_enabled

        tmp_env = os.path.join(self.tmp_root, "test_priority.env")
        with open(tmp_env, "w", encoding="utf-8") as ef:
            ef.write('GDRIVE_BRIDGE_URL="https://script.google.com/macros/s/OLD_STALE_ID/exec"\n')
            ef.write('BRIDGE_SECRET_KEY="PORTCALL_SECRET_2026"\n')

        try:
            gdrive_bridge_client.ENV_FILE_PATH = tmp_env
            os.environ["GDRIVE_BRIDGE_URL"] = "https://script.google.com/macros/s/OLD_STALE_ID/exec"

            # 1) Biến môi trường Render (override_env_url) BẮT BUỘC ưu tiên số 1, ghi đè .env cũ
            new_render_url = "https://script.google.com/macros/s/NEW_RENDER_PRIORITY_ID/exec"
            applied = gdrive_bridge_client.enforce_env_bridge_priority(override_env_url=new_render_url)
            self.assertEqual(applied, new_render_url)
            self.assertEqual(gdrive_bridge_client.get_bridge_url(), new_render_url)
            with open(tmp_env, "r", encoding="utf-8") as ef:
                self.assertIn(new_render_url, ef.read())

            # 2) Test endpoint POST /api/admin/gdrive-config: validate URL format + live PING + giữ nguyên config cũ nếu PING lỗi
            admin_client = TestClient(main.app)
            self._login(admin_client, "admin", "Admin@123")

            bad_fmt = admin_client.post(
                "/api/admin/gdrive-config",
                json={"bridge_url": "https://example.com/not-apps-script"},
            )
            self.assertEqual(bad_fmt.status_code, 400)
            self.assertEqual(gdrive_bridge_client.get_bridge_url(), new_render_url)

            class _FailResp:
                status_code = 200
                text = '{"ok":false,"error":"Unauthorized"}'
                def json(self):
                    return {"ok": False, "error": "Unauthorized: Invalid BRIDGE_SECRET_KEY"}

            gdrive_bridge_client.requests.post = lambda *a, **kw: _FailResp()
            bad_ping = admin_client.post(
                "/api/admin/gdrive-config",
                json={"bridge_url": "  https://script.google.com/macros/s/BAD_PING_ID/exec  \n"},
            )
            self.assertEqual(bad_ping.status_code, 400)
            self.assertIn("Unauthorized", bad_ping.json()["detail"])
            # Config cũ vẫn nguyên vẹn vì PING thất bại
            self.assertEqual(gdrive_bridge_client.get_bridge_url(), new_render_url)

            class _OkResp:
                status_code = 200
                text = '{"ok":true}'
                def json(self):
                    return {
                        "ok": True,
                        "rootFolderUrl": "https://drive.google.com/drive/folders/new-root",
                        "drive_owner_email": "owner.test@gmail.com",
                        "ocrSupported": True,
                    }

            gdrive_bridge_client.requests.post = lambda *a, **kw: _OkResp()
            gdrive_bridge_client.is_bridge_enabled = lambda: bool(gdrive_bridge_client.get_bridge_url())
            main.is_bridge_enabled = lambda: bool(gdrive_bridge_client.get_bridge_url())

            ok_url = "https://script.google.com/macros/s/VERIFIED_OK_ID/exec"
            ok_res = admin_client.post(
                "/api/admin/gdrive-config",
                json={"bridge_url": f"  {ok_url}  "},
            )
            self.assertEqual(ok_res.status_code, 200, ok_res.text)
            self.assertEqual(gdrive_bridge_client.get_bridge_url(), ok_url)
            self.assertEqual(ok_res.json()["gdrive"]["drive_owner_email"], "owner.test@gmail.com")
            self.assertTrue(ok_res.json()["gdrive"]["ocr_supported"])
        finally:
            gdrive_bridge_client.ENV_FILE_PATH = orig_env_path
            gdrive_bridge_client.requests.post = orig_post
            main.is_bridge_enabled = orig_main_enabled
            gdrive_bridge_client.is_bridge_enabled = orig_cli_enabled
            os.environ["GDRIVE_BRIDGE_URL"] = orig_url
            gdrive_bridge_client._last_sync_info["drive_owner_email"] = ""

    # -------------------- TEST MỤC 11: IMAGE UPLOAD MAGIC BYTES & HYBRID OCR 1C --------------------
    def test_11_image_upload_magic_bytes_and_hybrid_ocr_pipeline(self) -> None:
        from PIL import Image

        # 1) Kiểm tra Magic Bytes JPEG & PNG (chấp nhận file thật, từ chối file giả mạo)
        png_buf = io.BytesIO()
        Image.new("RGB", (200, 100), color=(255, 255, 255)).save(png_buf, format="PNG")
        valid_png = png_buf.getvalue()

        jpg_buf = io.BytesIO()
        Image.new("RGB", (200, 100), color=(255, 255, 255)).save(jpg_buf, format="JPEG")
        valid_jpg = jpg_buf.getvalue()

        self.assertEqual(auth.validate_file_security("scan_noa.png", valid_png), "scan_noa.png")
        self.assertEqual(auth.validate_file_security("scan_noa.jpg", valid_jpg), "scan_noa.jpg")
        with self.assertRaises(Exception):
            auth.validate_file_security("fake.jpg", b"NOT_A_JPEG_BYTES")
        with self.assertRaises(Exception):
            auth.validate_file_security("fake.png", b"NOT_A_PNG_BYTES")

        # 2) Tạo PDF scan 4 trang (0 text) -> kiểm chứng Hybrid OCR Tầng 1 cắt tối đa 2 trang & phân loại NOA đúng tàu
        four_page_scan = os.path.join(self.tmp_root, "scan_4pages.pdf")
        doc4 = fitz.open()
        for _ in range(4):
            p = doc4.new_page(width=400, height=400)
            p.draw_rect(fitz.Rect(20, 20, 380, 380), color=(0.4, 0.4, 0.4))
        doc4.save(four_page_scan)
        doc4.close()

        captured_jpegs = []

        def _fake_drive_ocr(file_bytes: bytes, filename: str, mime_type: str = "image/jpeg", timeout: int = 25):
            captured_jpegs.append((mime_type, timeout, file_bytes[:2], len(file_bytes)))
            return {
                "ok": True,
                "engine": "google_drive_ocr",
                "apiVersion": "v3",
                "readMethod": "drive_files_export",
                "text": "GIẤY BÁO TÀU ĐẾN\nARRIVAL NOTICE\nTàu / Vessel: M/V SPRING HONOR\nIMO: 9649524",
            }

        orig_cli_enabled = gdrive_bridge_client.is_bridge_enabled
        orig_ocr_fn = gdrive_bridge_client.ocr_extract_via_gdrive
        try:
            gdrive_bridge_client.is_bridge_enabled = lambda: True
            gdrive_bridge_client.ocr_extract_via_gdrive = _fake_drive_ocr

            res_t1 = parse_and_validate_file(four_page_scan, "scan_4pages.pdf", "MV SPRING HONOR", enable_ocr=True)
            self.assertEqual(len(captured_jpegs), 2, "PDF scan 4 trang phải chỉ render & gửi tối đa 2 trang JPEG sang Google Drive OCR")
            for mime, to_s, magic, sz in captured_jpegs:
                self.assertEqual(mime, "image/jpeg")
                self.assertEqual(to_s, 25)
                self.assertEqual(magic, b"\xff\xd8")
                self.assertGreater(sz, 100)
            self.assertEqual(res_t1["ocr_engine"], "Google Drive OCR")
            self.assertEqual(res_t1["doc_type"], "NOA")
            self.assertEqual(res_t1["is_wrong_vessel"], 0)
            self.assertEqual(res_t1["vessel_status"], "MATCHED")

            # 3) Phương án 1B: Nếu Google Drive OCR lỗi tạm thời -> KHÔNG treo web, báo lỗi OCR cụ thể
            gdrive_bridge_client.ocr_extract_via_gdrive = lambda *a, **kw: {"ok": False, "error": "Temporary timeout"}
            res_fail = parse_and_validate_file(four_page_scan, "scan_clearance.pdf", "MV AN TRUNG 168", enable_ocr=True)
            self.assertEqual(res_fail["is_wrong_vessel"], 1)
            self.assertEqual(res_fail["error_code"], "OCR_ERROR")
            self.assertIn("Lỗi OCR:", res_fail["error_message"])

            # 4) Upload ảnh PNG thực tế vào 1 tàu qua API & kiểm tra download ?inline=true trả về image/png
            client = TestClient(main.app)
            self._login(client, "sgcl_member", "Sgcl@123")
            v_id = client.get("/api/vessels").json()["vessels"][0]["id"]
            v_name = client.get(f"/api/vessels/{v_id}").json()["vessel_name"]
            gdrive_bridge_client.ocr_extract_via_gdrive = lambda *a, **kw: {
                "ok": True,
                "engine": "Google Drive OCR",
                "apiVersion": "v3",
                "text": f"CARGO PLAN\nVessel Name: {v_name}\nHOLD NO : 01",
            }
            up_img = client.post(
                f"/api/vessels/{v_id}/upload",
                files={"files": ("cargo_photo.png", valid_png, "image/png")},
                data={"replace_existing": "false"},
            )
            self.assertEqual(up_img.status_code, 200, up_img.text)
            pf = up_img.json()["processed_files"][0]
            self.assertEqual(pf["doc_type"], "STOWAGE_PLAN")
            self.assertEqual(pf["ext"], ".png")
            dl = client.get(f"/api/files/{pf['id']}/download?inline=true")
            self.assertEqual(dl.status_code, 200)
            self.assertEqual(dl.headers.get("content-type"), "image/png")
            self.assertIn("inline", dl.headers.get("content-disposition", "").lower())
        finally:
            gdrive_bridge_client.is_bridge_enabled = orig_cli_enabled
            gdrive_bridge_client.ocr_extract_via_gdrive = orig_ocr_fn

    # -------------------- TEST MỤC 12: DYNAMIC KEYWORD RULES & PARSER INSPECTOR (ADMIN ONLY) --------------------
    def test_12_dynamic_keyword_rules_and_admin_parser_inspector(self) -> None:
        sgcl_client = TestClient(main.app)
        self._login(sgcl_client, "sgcl_member", "Sgcl@123")
        # SGCL không được phép truy cập API quản trị từ khóa hoặc Test Parser
        self.assertEqual(sgcl_client.get("/api/admin/keywords").status_code, 403)
        self.assertEqual(
            sgcl_client.post(
                "/api/admin/parser-test",
                files={"file": ("x.pdf", _create_blank_scan_pdf_bytes(), "application/pdf")},
            ).status_code,
            403,
        )

        admin_client = TestClient(main.app)
        self._login(admin_client, "admin", "Admin@123")

        # 1) Lấy 21 bộ từ khóa mặc định — đảm bảo VN_DECLARATION vẫn được giữ nguyên trong cả 2 checklist!
        self.assertIn("VN_DECLARATION", database.LOADING_PORT_CODES)
        self.assertIn("VN_DECLARATION", database.DISCHARGING_PORT_CODES)
        kw_res = admin_client.get("/api/admin/keywords")
        self.assertEqual(kw_res.status_code, 200)
        rules = kw_res.json()["rules"]
        self.assertEqual(len(rules), 21)
        vn_rule = next(r for r in rules if r["doc_type"] == "VN_DECLARATION")

        # 2) Tạo PDF có từ khóa đặc thù chưa tồn tại trong mặc định
        custom_pdf_path = os.path.join(self.tmp_root, "custom_vn_decl.pdf")
        create_pdf_file(
            custom_pdf_path,
            title="SGCL SPECIAL FORM Z999",
            subtitle="Vessel Name: MV SPRING HONOR",
            lines=["Vessel Name: MV SPRING HONOR", "Custom maritime payload Z999"],
        )
        with open(custom_pdf_path, "rb") as fh:
            custom_pdf_bytes = fh.read()

        # Trước khi thêm từ khóa -> UNCLASSIFIED
        t_before = admin_client.post(
            "/api/admin/parser-test",
            files={"file": ("custom_form.pdf", custom_pdf_bytes, "application/pdf")},
            data={"vessel_name": "MV SPRING HONOR"},
        )
        self.assertEqual(t_before.status_code, 200, t_before.text)
        self.assertEqual(t_before.json()["doc_type"], "UNCLASSIFIED")
        self.assertEqual(t_before.json()["vessel_status"], "MATCHED")

        # 3) Admin thêm từ khóa động 'SGCL SPECIAL FORM Z999' vào VN_DECLARATION -> hiệu lực NGAY không cần restart
        upd = admin_client.put(
            "/api/admin/keywords/VN_DECLARATION",
            json={
                "primary_keywords": vn_rule["primary_keywords"] + ["SGCL SPECIAL FORM Z999"],
                "secondary_keywords": vn_rule["secondary_keywords"],
                "exclude_keywords": vn_rule["exclude_keywords"],
            },
        )
        self.assertEqual(upd.status_code, 200, upd.text)
        self.assertTrue(upd.json()["rule"]["is_customized"])

        t_after = admin_client.post(
            "/api/admin/parser-test",
            files={"file": ("custom_form.pdf", custom_pdf_bytes, "application/pdf")},
            data={"vessel_name": "MV SPRING HONOR"},
        )
        self.assertEqual(t_after.status_code, 200)
        body_after = t_after.json()
        self.assertEqual(body_after["doc_type"], "VN_DECLARATION")
        self.assertGreaterEqual(body_after["top_candidates"][0]["score"], 100)
        self.assertIn("SGCL SPECIAL FORM Z999", body_after["top_candidates"][0]["matched_keywords"])
        self.assertIn("SGCL SPECIAL FORM Z999", body_after["extracted_text_preview"])

        # 4) Thêm 'CUSTOM MARITIME PAYLOAD Z999' vào exclude_keywords -> loại trừ ngay
        admin_client.put(
            "/api/admin/keywords/VN_DECLARATION",
            json={
                "primary_keywords": vn_rule["primary_keywords"] + ["SGCL SPECIAL FORM Z999"],
                "secondary_keywords": vn_rule["secondary_keywords"],
                "exclude_keywords": vn_rule["exclude_keywords"] + ["CUSTOM MARITIME PAYLOAD Z999"],
            },
        )
        t_excl = admin_client.post(
            "/api/admin/parser-test",
            files={"file": ("custom_form.pdf", custom_pdf_bytes, "application/pdf")},
            data={"vessel_name": "MV SPRING HONOR"},
        )
        self.assertEqual(t_excl.json()["doc_type"], "UNCLASSIFIED")

        # 5) Khôi phục mặc định
        rst = admin_client.post("/api/admin/keywords/VN_DECLARATION/reset")
        self.assertEqual(rst.status_code, 200)
        self.assertFalse(rst.json()["rule"]["is_customized"])

    # -------------------- TEST MỤC 13: RECYCLE BIN / THÙNG RÁC + RBAC + 30-DAY AUTO PURGE --------------------
    def test_13_recycle_bin_soft_delete_restore_permanent_delete_and_rbac(self) -> None:
        sgcl_client = TestClient(main.app)
        self._login(sgcl_client, "sgcl_member", "Sgcl@123")
        admin_client = TestClient(main.app)
        self._login(admin_client, "admin", "Admin@123")

        eta_iso = (datetime.now(timezone.utc) + timedelta(hours=40)).strftime("%Y-%m-%dT%H:%M:%SZ")
        created = sgcl_client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV TRASH TEST 01",
                        "eta": eta_iso,
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "LOADING_PORT",
                        "port_name": "Cảng Phú Mỹ",
                    }
                ]
            },
        ).json()["created_vessels"][0]
        vid = created["id"]

        # Upload 1 chứng từ hợp lệ vào tàu
        sim = sgcl_client.post(f"/api/vessels/{vid}/simulate-sample", json={"filenames": ["01_loa_appointment.pdf"]})
        self.assertEqual(sim.status_code, 200)
        fid = sim.json()["processed_files"][0]["id"]

        # 1) Soft Delete file -> biến mất khỏi checklist tàu, xuất hiện trong /api/trash với còn 30 ngày
        del_f = sgcl_client.delete(f"/api/files/{fid}")
        self.assertEqual(del_f.status_code, 200)
        self.assertEqual(del_f.json()["vessel"]["completed_checklist_count"], 0)

        tr1 = sgcl_client.get("/api/trash").json()
        self.assertTrue(any(f["id"] == fid and f["days_remaining"] == 30 for f in tr1["files"]))

        # SGCL bị chặn 403 khi cố xóa vĩnh viễn file hoặc dọn sạch thùng rác
        self.assertEqual(sgcl_client.delete(f"/api/trash/files/{fid}").status_code, 403)
        self.assertEqual(sgcl_client.delete("/api/trash/empty").status_code, 403)

        # SGCL ĐƯỢC PHÉP khôi phục file từ Thùng rác
        rst_f = sgcl_client.post(f"/api/trash/files/{fid}/restore")
        self.assertEqual(rst_f.status_code, 200, rst_f.text)
        self.assertEqual(rst_f.json()["vessel"]["completed_checklist_count"], 1)

        # 2) Soft Delete toàn bộ tàu -> ẩn khỏi /api/vessels, vào /api/trash -> SGCL khôi phục lại nguyên vẹn
        del_v = sgcl_client.delete(f"/api/vessels/{vid}")
        self.assertEqual(del_v.status_code, 200)
        active_ids = [v["id"] for v in sgcl_client.get("/api/vessels").json()["vessels"]]
        self.assertNotIn(vid, active_ids)
        self.assertTrue(any(v["id"] == vid for v in sgcl_client.get("/api/trash").json()["vessels"]))
        self.assertEqual(sgcl_client.delete(f"/api/trash/vessels/{vid}").status_code, 403)

        rst_v = sgcl_client.post(f"/api/trash/vessels/{vid}/restore")
        self.assertEqual(rst_v.status_code, 200, rst_v.text)
        self.assertEqual(rst_v.json()["vessel"]["completed_checklist_count"], 1)
        self.assertIn(vid, [v["id"] for v in sgcl_client.get("/api/vessels").json()["vessels"]])

        # 3) Soft Delete lại rồi ADMIN xóa vĩnh viễn -> xóa hẳn khỏi SQLite & Thùng rác
        sgcl_client.delete(f"/api/vessels/{vid}")
        perm_v = admin_client.delete(f"/api/trash/vessels/{vid}")
        self.assertEqual(perm_v.status_code, 200)
        self.assertFalse(any(v["id"] == vid for v in admin_client.get("/api/trash").json()["vessels"]))

        # 4) Kiểm tra Audit Logs ghi đầy đủ SOFT_DELETE, RESTORE_TRASH, PERMANENT_DELETE
        actions = {log["action"] for log in admin_client.get("/api/audit-logs").json()["logs"]}
        self.assertIn("SOFT_DELETE", actions)
        self.assertIn("RESTORE_TRASH", actions)
        self.assertIn("PERMANENT_DELETE", actions)

        # 5) Kiểm tra tự động dọn mục quá hạn 30 ngày (deleted_at = 31 ngày trước)
        v_exp = sgcl_client.post(
            "/api/vessels/batch",
            json={"vessels": [{"vessel_name": "MV EXPIRED TRASH", "eta": eta_iso, "vessel_type": "BULK_CARRIER"}]},
        ).json()["created_vessels"][0]
        sgcl_client.delete(f"/api/vessels/{v_exp['id']}")
        old_ts = (datetime.now(timezone.utc) - timedelta(days=31)).strftime("%Y-%m-%dT%H:%M:%SZ")
        conn = database.get_connection()
        conn.execute("UPDATE vessels SET deleted_at = ? WHERE id = ?", (old_ts, v_exp["id"]))
        conn.commit()
        conn.close()

        tr_after_purge = admin_client.get("/api/trash").json()
        self.assertFalse(any(v["id"] == v_exp["id"] for v in tr_after_purge["vessels"]))

        # 6) Kiểm tra google_drive_bridge.gs có đủ action mới (OCR_EXTRACT, RESTORE_FROM_TRASH, PERMANENT_DELETE)
        gs_path = os.path.join(os.path.dirname(main.__file__), "google_drive_bridge.gs")
        with open(gs_path, "r", encoding="utf-8") as gsf:
            gs_code = gsf.read()
        for act in ("OCR_EXTRACT", "RESTORE_FROM_TRASH", "PERMANENT_DELETE", "Drive.Files.create", "Drive.Files.insert"):
            self.assertIn(act, gs_code)

    # -------------------- TEST MỤC 14: RENDER FREE (/health, GZip, Debounce, Slim Docker, No Tesseract) --------------------
    def test_14_render_free_optimizations_health_gzip_debounce_and_slim_docker(self) -> None:
        import time

        client = TestClient(main.app)

        # 1) GET /health siêu nhẹ (không cần đăng nhập, trả ngay 200 {"status": "ok"})
        t0 = time.perf_counter()
        h_resp = client.get("/health")
        elapsed_ms = (time.perf_counter() - t0) * 1000.0
        self.assertEqual(h_resp.status_code, 200)
        self.assertEqual(h_resp.json(), {"status": "ok"})
        self.assertLess(elapsed_ms, 500.0)

        # 2) GZipMiddleware nén index.html khi client gửi Accept-Encoding: gzip
        gz_resp = client.get("/", headers={"Accept-Encoding": "gzip"})
        self.assertEqual(gz_resp.status_code, 200)
        self.assertEqual(gz_resp.headers.get("content-encoding"), "gzip")

        # 3) Kiểm tra Dockerfile không còn tesseract & requirements.txt không còn pytesseract
        repo_dir = os.path.dirname(main.__file__)
        with open(os.path.join(repo_dir, "Dockerfile"), "r", encoding="utf-8") as df:
            docker_txt = df.read()
        self.assertNotIn("tesseract-ocr", docker_txt.lower())
        self.assertIn("fonts-dejavu-core", docker_txt)

        with open(os.path.join(repo_dir, "requirements.txt"), "r", encoding="utf-8") as rf:
            req_txt = rf.read().lower()
        self.assertNotIn("pytesseract", req_txt)

        with open(os.path.join(repo_dir, "render.yaml"), "r", encoding="utf-8") as ry:
            ry_txt = ry.read()
        self.assertIn("region: singapore", ry_txt)
        self.assertIn("healthCheckPath: /health", ry_txt)

        # 4) Kiểm tra Debounced SYNC_DB gom 5 lời gọi liên tiếp thành đúng 1 lần đẩy DB
        sync_calls = []
        orig_enabled = gdrive_bridge_client.is_bridge_enabled
        orig_sync = gdrive_bridge_client.sync_db_to_gdrive
        try:
            gdrive_bridge_client.is_bridge_enabled = lambda: True
            gdrive_bridge_client.sync_db_to_gdrive = lambda *a, **kw: sync_calls.append(1) or {"ok": True}
            for _ in range(5):
                gdrive_bridge_client.schedule_debounced_db_sync(delay_seconds=0.15)
                time.sleep(0.02)
            time.sleep(0.32)
            self.assertEqual(len(sync_calls), 1, f"Debounced sync phải gom 5 lần gọi thành 1, thực tế={len(sync_calls)}")
        finally:
            gdrive_bridge_client.cancel_pending_db_sync()
            gdrive_bridge_client.is_bridge_enabled = orig_enabled
            gdrive_bridge_client.sync_db_to_gdrive = orig_sync

    # -------------------- TEST MỤC 15: GOOGLE DRIVE OCR JPEG PIPELINE & MV AN TRUNG 168 SCANS --------------------
    def test_15_drive_ocr_jpeg_pipeline_and_an_trung_168_scans(self) -> None:
        import fitz

        # 1) Kiểm tra ES5 & các tính năng OCR_EXTRACT mới trong google_drive_bridge.gs
        gs_path = os.path.join(os.path.dirname(main.__file__), "google_drive_bridge.gs")
        with open(gs_path, "r", encoding="utf-8") as gsf:
            gs_code = gsf.read()
        for token in (
            "Drive.Files.create",
            "Drive.Files.insert",
            "Drive.Files.export",
            "UrlFetchApp.fetch",
            "DocumentApp.openById",
            "setTrashed(true)",
            "google_drive_ocr",
            "char_count",
            "capabilities",
            "drive_owner_email",
        ):
            self.assertIn(token, gs_code)
        # Chặn cú pháp ES6 (const/let/arrow/template string) ngoài comment
        gs_no_comments = re.sub(r"/\*[\s\S]*?\*/|//[^\n]*", "", gs_code)
        self.assertIsNone(re.search(r"\b(?:const|let)\s+", gs_no_comments), "google_drive_bridge.gs phải chuẩn ES5 (không dùng const/let)")
        self.assertNotIn("=>", gs_no_comments, "google_drive_bridge.gs phải chuẩn ES5 (không dùng arrow function)")
        self.assertNotIn("`", gs_no_comments, "google_drive_bridge.gs phải chuẩn ES5 (không dùng template literal)")

        # 2) Kiểm tra chuẩn hóa tên tàu với đầy đủ tiền tố chấm/gạch chéo/hai chấm
        self.assertEqual(parser_engine.normalize_vessel_name("MV. AN TRUNG 168"), "AN TRUNG 168")
        self.assertEqual(parser_engine.normalize_vessel_name("M/V. AN TRUNG 168"), "AN TRUNG 168")
        self.assertEqual(parser_engine.normalize_vessel_name("M.V. AN TRUNG 168"), "AN TRUNG 168")
        self.assertEqual(parser_engine.normalize_vessel_name("Tàu: MV AN TRUNG 168"), "AN TRUNG 168")
        self.assertEqual(parser_engine.normalize_vessel_name("-M/V ANTRUNG 168"), "ANTRUNG 168")
        self.assertEqual(parser_engine.compact_vessel_norm("MV. AN TRUNG 168"), "ANTRUNG168")

        # 3) Kiểm tra hợp nhất an toàn từ khóa STOWAGE_PLAN vào DB cũ mà KHÔNG ghi đè mất từ khóa Admin đã thêm
        database.update_keyword_rule(
            "STOWAGE_PLAN",
            primary_keywords=["STOWAGE PLAN", "CUSTOM_STOW_BY_ADMIN"],
            secondary_keywords=["CUSTOM_SEC_KW"],
            exclude_keywords=[],
            updated_by="admin",
        )
        database.init_db()
        stow_rule = next(r for r in database.get_all_keyword_rules() if r["doc_type"] == "STOWAGE_PLAN")
        self.assertIn("CUSTOM_STOW_BY_ADMIN", stow_rule["primary_keywords"])
        self.assertIn("CUSTOM_SEC_KW", stow_rule["secondary_keywords"])
        for req_p in ("CARGO PLAN", "BAY PLAN", "HATCH PLAN"):
            self.assertIn(req_p, stow_rule["primary_keywords"])
        for req_s in ("HOLD NO", "W.B.T.F"):
            self.assertIn(req_s, stow_rule["secondary_keywords"])
        # Khôi phục bộ từ khóa mặc định STOWAGE_PLAN cho các kiểm thử bản scan phía sau
        database.reset_keyword_rule("STOWAGE_PLAN")

        # Tạo 1 PDF scan rỗng chữ điện tử (chỉ chứa hình vẽ) để test pipeline render JPEG 160 DPI -> OCR_EXTRACT
        def _make_blank_scan_pdf_bytes(num_pages: int = 1) -> bytes:
            d = fitz.open()
            for _ in range(num_pages):
                p = d.new_page(width=595, height=842)
                p.draw_rect(fitz.Rect(60, 60, 500, 760), color=(0.2, 0.2, 0.2), width=2)
            raw = d.tobytes()
            d.close()
            return raw

        scan_pdf_1p = _make_blank_scan_pdf_bytes(1)
        scan_pdf_3p = _make_blank_scan_pdf_bytes(3)

        admin_client = TestClient(main.app)
        self._login(admin_client, "admin", "Admin@123")
        cr = admin_client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV AN TRUNG 168",
                        "eta": "2026-12-20T08:00:00Z",
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "DISCHARGING_PORT",
                        "port_name": "Cảng Long An",
                    },
                    {
                        "vessel_name": "MV SPRING HONOR",
                        "eta": "2026-12-21T08:00:00Z",
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "DISCHARGING_PORT",
                        "port_name": "Cảng Hải Phòng",
                    },
                ]
            },
        )
        self.assertEqual(cr.status_code, 200)
        v_at168 = next(v for v in cr.json()["created_vessels"] if v["vessel_name"] == "MV AN TRUNG 168")
        v_sh = next(v for v in cr.json()["created_vessels"] if v["vessel_name"] == "MV SPRING HONOR")

        # 4) Kiểm tra truyền JPEG nén nhẹ (<= 2 trang, timeout 25s) và mô phỏng OCR 1.pdf, 8.pdf, 10.pdf của MV AN TRUNG 168
        ocr_map = {
            "1_p1.jpg": (
                "CREW LIST\n(IMO FAL Form 5)\n"
                "1.1 Name of ship: AN TRUNG 168\n"
                "1.2 IMO number: 9545730\n1.3 Call sign: XVPZ\n"
                "01 DOAN VAN CHUNG CAPT VIETNAM PASSPORT P00422947"
            ),
            "8_p1.jpg": (
                "REPUBLIK INDONESIA\nTHE REPUBLIC OF INDONESIA\n"
                "SURAT PERSETUJUAN BERLAYAR\nPORT CLEARANCE\nNo. : SPB.IDSMQ.0325.0000028\n"
                "Nama Kapal\nMV. AN TRUNG 168\nShip Name\nTonnase Kotor 1599\n"
                "Dengan Muatan : SESUAI MANIFEST\nSYAHBANDAR\nHARBOUR MASTER"
            ),
            "10_p1.jpg": (
                "-M/V ANTRUNG 168\n- LOADING PORT : SAMPIT-INDONESIA\n"
                "- DISCHARGING : LONG AN - VIET NAM\n"
                "CARGO PLAN\nVOY NO : 04/2025\nHOLD NO : 02   HOLD NO : 01\n"
                "ANTRUNG168\nW.B.T.F\nTOTAL : 2.200 MT"
            ),
            "sh3_p1.jpg": (
                "SHIPPING INSTRUCTION\n"
                "Bill of lading type: ORIGINAL SWB X SURRENDER\n"
                "Vessel\nVoyage No\nPort of Loading HAIPHONG, VIETNAM\n"
                "Shipping Mark N/M Description of goods FROZEN SWEET CORN KERNEL"
            ),
            "sh10_p1.jpg": (
                "locations on the deck above hatch h\n40' Bays\n20' Bays\n"
                "BAY 22\nlocations in the hold below hatch h"
            ),
        }
        seen_calls = []

        def _fake_ocr(file_bytes: bytes, filename: str, mime_type: str = "image/jpeg", timeout: int = 25):
            seen_calls.append((filename, mime_type, timeout, len(file_bytes), file_bytes[:2]))
            if filename.startswith("broken_"):
                return {"ok": False, "error": "Unsupported action: OCR_EXTRACT"}
            txt = ocr_map.get(filename, "")
            return {
                "ok": True,
                "engine": "google_drive_ocr",
                "apiVersion": "v3",
                "readMethod": "drive_files_export",
                "text": txt,
                "char_count": len(txt),
            }

        orig_en = gdrive_bridge_client.is_bridge_enabled
        orig_ocr = gdrive_bridge_client.ocr_extract_via_gdrive
        try:
            gdrive_bridge_client.is_bridge_enabled = lambda: True
            gdrive_bridge_client.ocr_extract_via_gdrive = _fake_ocr

            # Upload 1.pdf, 8.pdf, 10.pdf lên MV AN TRUNG 168
            for fname, expected_code in (
                ("1.pdf", "CREW_DOCS"),
                ("8.pdf", "LAST_PORT_CLEARANCE"),
                ("10.pdf", "STOWAGE_PLAN"),
            ):
                up = admin_client.post(
                    f"/api/vessels/{v_at168['id']}/upload",
                    files={"files": (fname, scan_pdf_1p, "application/pdf")},
                )
                self.assertEqual(up.status_code, 200)
                pf0 = up.json()["processed_files"][0]
                self.assertEqual(pf0["doc_type"], expected_code, f"{fname} phải nhận diện {expected_code}")
                self.assertEqual(pf0["is_wrong_vessel"], 0, f"{fname} phải khớp tên tàu MV AN TRUNG 168")
                row = next(it for it in up.json()["vessel"]["checklist"] if it["doc_type"] == expected_code)
                self.assertEqual(row["match_state"], "GREEN", f"{fname} phải đạt ✓ Đạt")

            # Kiểm tra mỗi trang PDF scan đều được nén thành JPEG (FF D8) với timeout 25s
            self.assertGreaterEqual(len(seen_calls), 3)
            for fn, mime, to_s, size_b, magic in seen_calls[:3]:
                self.assertEqual(mime, "image/jpeg")
                self.assertEqual(to_s, 25)
                self.assertEqual(magic, b"\xff\xd8")
                self.assertLess(size_b, 500_000)

            # Kiểm tra PDF 3 trang chỉ gửi tối đa 2 trang sang OCR_EXTRACT
            seen_calls.clear()
            admin_client.post(
                f"/api/vessels/{v_sh['id']}/upload",
                files={"files": ("sh3.pdf", scan_pdf_3p, "application/pdf")},
            )
            self.assertEqual(len(seen_calls), 2, "PDF scan 3 trang chỉ được phép gửi tối đa 2 trang đầu sang OCR")

            # Kiểm tra Fail-Closed giữ nguyên cho MV SPRING HONOR (sh3.pdf & sh10.pdf không có tên tàu)
            up_sh10 = admin_client.post(
                f"/api/vessels/{v_sh['id']}/upload",
                files={"files": ("sh10.pdf", scan_pdf_1p, "application/pdf")},
            )
            self.assertEqual(up_sh10.status_code, 200)
            v_sh_now = up_sh10.json()["vessel"]
            for code in ("SI", "STOWAGE_PLAN"):
                r_sh = next(it for it in v_sh_now["checklist"] if it["doc_type"] == code)
                self.assertEqual(r_sh["match_state"], "ORANGE", f"MV SPRING HONOR {code} thiếu tên tàu phải báo vàng — Chờ xác nhận")

            # 5) Kiểm tra lỗi cầu nối OCR hiển thị thông báo cụ thể (không im lặng nuốt lỗi) trên Upload & Parser Test
            pt = admin_client.post(
                "/api/admin/parser-test",
                files={"file": ("broken_scan.pdf", scan_pdf_1p, "application/pdf")},
                data={"vessel_name": "MV AN TRUNG 168"},
            )
            self.assertEqual(pt.status_code, 200)
            pt_data = pt.json()
            self.assertTrue(pt_data["ocr_failed"])
            self.assertIn("OCR_EXTRACT", pt_data["ocr_error"])
            self.assertIn("Lỗi OCR:", pt_data["error_message"])

            up_err = admin_client.post(
                f"/api/vessels/{v_at168['id']}/upload",
                files={"files": ("broken_upload.pdf", scan_pdf_1p, "application/pdf")},
            )
            self.assertEqual(up_err.status_code, 200)
            pf_err = up_err.json()["processed_files"][0]
            self.assertEqual(pf_err["error_code"], "OCR_ERROR")
            self.assertIn("Lỗi OCR:", pf_err["error_message"])
        finally:
            gdrive_bridge_client.is_bridge_enabled = orig_en
            gdrive_bridge_client.ocr_extract_via_gdrive = orig_ocr

    # -------------------- TEST MỤC 16: CRUD MÃ CHUẨN CHỨNG TỪ ĐỘNG (CẢNG XẾP / CẢNG DỠ) --------------------
    def test_16_dynamic_document_types_crud_rbac_and_reports(self) -> None:
        admin_client = TestClient(main.app)
        self._login(admin_client, "admin", "Admin@123")
        sgcl_client = TestClient(main.app)
        self._login(sgcl_client, "sgcl_member", "Sgcl@123")

        # 1) Cả ADMIN và SGCL đều đọc được GET /api/doc-types (đủ 21 mã hệ thống mặc định)
        r_admin = admin_client.get("/api/doc-types")
        r_sgcl = sgcl_client.get("/api/doc-types")
        self.assertEqual(r_admin.status_code, 200)
        self.assertEqual(r_sgcl.status_code, 200)
        self.assertEqual(len(r_admin.json()["doc_types"]), 21)
        self.assertTrue(all(d["is_system"] for d in r_admin.json()["doc_types"]))

        # 2) Chặn role SGCL không được tạo/sửa/xóa mã chuẩn (HTTP 403)
        forbad_create = sgcl_client.post(
            "/api/doc-types",
            json={
                "code": "FUMIGATION_CERT",
                "name": "Fumigation Certificate",
                "apply_loading": True,
                "apply_discharging": False,
            },
        )
        self.assertEqual(forbad_create.status_code, 403)
        self.assertEqual(sgcl_client.delete("/api/doc-types/LOA").status_code, 403)

        # 3) Tạo 1 tàu Cảng xếp (15 mục) và 1 tàu Cảng dỡ (19 mục)
        cv = admin_client.post(
            "/api/vessels/batch",
            json={
                "vessels": [
                    {
                        "vessel_name": "MV LOADING DYN",
                        "eta": "2026-12-22T09:00:00Z",
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "LOADING_PORT",
                        "port_name": "Cảng Phú Mỹ",
                    },
                    {
                        "vessel_name": "MV DISCH DYN",
                        "eta": "2026-12-23T09:00:00Z",
                        "vessel_type": "BULK_CARRIER",
                        "port_operation": "DISCHARGING_PORT",
                        "port_name": "Cảng Cát Lái",
                    },
                ]
            },
        )
        self.assertEqual(cv.status_code, 200)
        v_load = next(v for v in cv.json()["created_vessels"] if v["vessel_name"] == "MV LOADING DYN")
        v_disch = next(v for v in cv.json()["created_vessels"] if v["vessel_name"] == "MV DISCH DYN")
        self.assertEqual(v_load["total_checklist_count"], 15)
        self.assertEqual(v_disch["total_checklist_count"], 19)

        # 4) Validate chặn mã đặc biệt, chặn thiếu cả 2 phạm vi Xếp/Dỡ
        self.assertEqual(
            admin_client.post(
                "/api/doc-types",
                json={"code": "ADDITIONAL_DOC", "name": "Bad", "apply_loading": True, "apply_discharging": False},
            ).status_code,
            400,
        )
        self.assertEqual(
            admin_client.post(
                "/api/doc-types",
                json={"code": "EMPTY_SCOPE", "name": "Bad", "apply_loading": False, "apply_discharging": False},
            ).status_code,
            400,
        )

        # 5) Admin tạo mã chuẩn mới FUMIGATION_CERT (chỉ Cảng xếp, tự bổ sung vào tàu hiện có)
        c_res = admin_client.post(
            "/api/doc-types",
            json={
                "code": "fumigation cert",
                "name": "Fumigation Certificate – Chứng thư hun trùng",
                "description": "Chứng nhận khử trùng hầm hàng xuất khẩu",
                "apply_loading": True,
                "apply_discharging": False,
                "condition_type": "NONE",
                "primary_keywords": ["FUMIGATION CERTIFICATE", "CHỨNG THƯ HUN TRÙNG"],
                "secondary_keywords": ["PHOSPHINE", "METHYL BROMIDE"],
                "exclude_keywords": [],
                "apply_to_existing_vessels": True,
            },
        )
        self.assertEqual(c_res.status_code, 201)
        c_data = c_res.json()
        self.assertEqual(c_data["doc_type"]["code"], "FUMIGATION_CERT")
        self.assertFalse(c_data["doc_type"]["is_system"])
        self.assertGreaterEqual(c_data["affected_vessels_count"], 1)

        # Kiểm tra trùng mã bị chặn HTTP 400
        dup_res = admin_client.post(
            "/api/doc-types",
            json={"code": "FUMIGATION_CERT", "name": "Duplicate", "apply_loading": True, "apply_discharging": False},
        )
        self.assertEqual(dup_res.status_code, 400)

        # Tàu Cảng xếp tự tăng 15 -> 16 mục; tàu Cảng dỡ vẫn giữ nguyên 19 mục
        v_load_after = admin_client.get(f"/api/vessels/{v_load['id']}").json()
        v_disch_after = admin_client.get(f"/api/vessels/{v_disch['id']}").json()
        self.assertEqual(v_load_after["total_checklist_count"], 16)
        self.assertIn("FUMIGATION_CERT", [c["doc_type"] for c in v_load_after["checklist"]])
        self.assertEqual(v_disch_after["total_checklist_count"], 19)
        self.assertNotIn("FUMIGATION_CERT", [c["doc_type"] for c in v_disch_after["checklist"]])

        # 6) Upload file chứa từ khóa FUMIGATION CERTIFICATE lên tàu Cảng xếp -> Parser nhận diện ngay lập tức không cần restart!
        import generate_samples

        fumi_pdf_path = os.path.join(self.tmp_root, "fumi_test.pdf")
        generate_samples.create_pdf_file(
            fumi_pdf_path,
            "FUMIGATION CERTIFICATE",
            "PLANT QUARANTINE & FUMIGATION SERVICE",
            [
                "Vessel Name: MV LOADING DYN",
                "Commodity: Bulk Rice 10,000 MT",
                "Fumigant: Phosphine (2g/m3)",
            ],
        )
        with open(fumi_pdf_path, "rb") as fh:
            up_fumi = admin_client.post(
                f"/api/vessels/{v_load['id']}/upload",
                files={"files": ("fumi_test.pdf", fh.read(), "application/pdf")},
            )
        self.assertEqual(up_fumi.status_code, 200)
        pf_fumi = up_fumi.json()["processed_files"][0]
        self.assertEqual(pf_fumi["doc_type"], "FUMIGATION_CERT")
        self.assertEqual(pf_fumi["is_wrong_vessel"], 0)
        fumi_row = next(it for it in up_fumi.json()["vessel"]["checklist"] if it["doc_type"] == "FUMIGATION_CERT")
        self.assertEqual(fumi_row["match_state"], "GREEN")

        # Xuất PDF / DOCX / XLSX chứa mã chuẩn mới FUMIGATION_CERT
        for fmt in ("pdf", "docx", "xlsx"):
            ex = admin_client.get(f"/api/vessels/{v_load['id']}/export/{fmt}")
            self.assertEqual(ex.status_code, 200)
            self.assertGreater(len(ex.content), 1000)

        # 7) Chặn xóa 21 mã hệ thống (HTTP 400) & chặn xóa mã tự tạo đang có file gắn vào (HTTP 400 báo số file)
        del_sys = admin_client.delete("/api/doc-types/LOA")
        self.assertEqual(del_sys.status_code, 400)
        del_in_use = admin_client.delete("/api/doc-types/FUMIGATION_CERT")
        self.assertEqual(del_in_use.status_code, 400)
        self.assertIn("1", del_in_use.json()["detail"])

        # 8) Sửa phạm vi FUMIGATION_CERT: bỏ Cảng xếp, bật Cảng dỡ -> Tàu dỡ được thêm (19 -> 20), Tàu xếp ĐÃ CÓ FILE vẫn giữ nguyên (16)
        upd_res = admin_client.put(
            "/api/doc-types/FUMIGATION_CERT",
            json={
                "name": "Fumigation Certificate (Updated)",
                "description": "Áp dụng cho cảng dỡ",
                "apply_loading": False,
                "apply_discharging": True,
                "condition_type": "NONE",
                "apply_to_existing_vessels": True,
            },
        )
        self.assertEqual(upd_res.status_code, 200)
        self.assertEqual(upd_res.json()["preserved_with_files_count"], 1)
        self.assertEqual(admin_client.get(f"/api/vessels/{v_disch['id']}").json()["total_checklist_count"], 20)
        self.assertEqual(admin_client.get(f"/api/vessels/{v_load['id']}").json()["total_checklist_count"], 16)

        # 9) Gỡ file FUMIGATION_CERT rồi xóa sạch mã tự tạo FUMIGATION_CERT -> quay về 21 mã, dọn dòng checklist rỗng ở cả 2 tàu
        admin_client.delete(f"/api/files/{pf_fumi['id']}")
        del_ok = admin_client.delete("/api/doc-types/FUMIGATION_CERT")
        self.assertEqual(del_ok.status_code, 200)
        self.assertEqual(len(admin_client.get("/api/doc-types").json()["doc_types"]), 21)
        self.assertEqual(admin_client.get(f"/api/vessels/{v_load['id']}").json()["total_checklist_count"], 15)
        self.assertEqual(admin_client.get(f"/api/vessels/{v_disch['id']}").json()["total_checklist_count"], 19)

        # 10) Kiểm tra Audit Logs ghi đầy đủ CREATE_DOC_TYPE, UPDATE_DOC_TYPE, DELETE_DOC_TYPE
        logs = admin_client.get("/api/audit-logs").json()["logs"]
        actions = {lg["action"] for lg in logs}
        for act in ("CREATE_DOC_TYPE", "UPDATE_DOC_TYPE", "DELETE_DOC_TYPE"):
            self.assertIn(act, actions)


if __name__ == "__main__":
    unittest.main(verbosity=2)
