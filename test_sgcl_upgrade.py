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
from generate_samples import SAMPLE_DIR, generate_all_sample_files
from parser_engine import normalize_vessel_name, parse_and_validate_file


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


class TestSGCLUpgrade(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        cls.tmp_root = tempfile.mkdtemp(prefix="sgcl_test_")
        cls.orig_db_path = database.DB_PATH
        cls.orig_storage_root = database.STORAGE_ROOT
        cls.orig_main_db_path = main.DB_PATH
        cls.orig_main_storage_root = main.STORAGE_ROOT
        cls.orig_gdrive_db = gdrive_bridge_client.DB_PATH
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

        # Kiểm tra đúng số lượng & thứ tự Checklist Loading (13) và Discharging+Phito (17, Phito #5)
        load_codes = [c["doc_type"] for c in v_load["checklist"]]
        disch_codes = [c["doc_type"] for c in v_disch["checklist"]]
        self.assertEqual(len(load_codes), 13)
        self.assertEqual(load_codes, database.LOADING_PORT_CODES)
        self.assertNotIn("PHYTOSANITARY", load_codes)

        self.assertEqual(len(disch_codes), 17)
        self.assertEqual(disch_codes[4], "PHYTOSANITARY")
        self.assertEqual(disch_codes[3], "BILL_OF_LADING")
        self.assertEqual(disch_codes[5], "STOWAGE_PLAN")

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

        # Test nạp đủ 13/13 file cho tàu LOADING_PORT -> GREEN 100%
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
            "13_pilotage_order_inward.pdf",
        ]
        sim_load = client.post(
            f"/api/vessels/{v_load['id']}/simulate-sample",
            json={"filenames": loading_samples},
        )
        self.assertEqual(sim_load.status_code, 200)
        v_load_after = sim_load.json()["vessel"]
        self.assertEqual(v_load_after["completed_checklist_count"], 13)
        self.assertEqual(v_load_after["total_checklist_count"], 13)
        self.assertEqual(v_load_after["status_color"], "GREEN")

        # Chuyển tàu LOADING sang DISCHARGING + is_agricultural=True -> SI giữ nguyên trong Hồ sơ bổ sung,
        # LOA/NOA/GENERAL_DECL... được giữ nguyên đã nộp, thêm PHYTOSANITARY, CARGO_MANIFEST...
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
                "alert_before_hours": 36.0,
                "alert_enabled": True,
            },
        )
        self.assertEqual(edit_res.status_code, 200)
        v_switched = edit_res.json()["vessel"]
        self.assertEqual(v_switched["total_checklist_count"], 17)
        self.assertEqual(v_switched["completed_checklist_count"], 12)  # 13 cũ trừ SI chuyển sang Supplementary
        self.assertEqual(len(v_switched["supplementary_files"]), 1)
        self.assertEqual(v_switched["supplementary_files"][0]["doc_type"], "SI")

        # Nạp đủ 17/17 chứng từ cho tàu MV SGCL DISCHARGING -> GREEN
        disch_samples = [
            "01_loa_appointment.pdf",
            "02_noa_notice_of_arrival.pdf",
            "14_cargo_manifest.pdf",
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
            "13_pilotage_order_inward.pdf",
            "18_mates_receipt.pdf",
        ]
        sim_disch = client.post(
            f"/api/vessels/{v_disch['id']}/simulate-sample",
            json={"filenames": disch_samples},
        )
        self.assertEqual(sim_disch.status_code, 200)
        v_disch_after = sim_disch.json()["vessel"]
        self.assertEqual(v_disch_after["completed_checklist_count"], 17)
        self.assertEqual(v_disch_after["total_checklist_count"], 17)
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
        docx_text = "\n".join(p.text for p in d_obj.paragraphs)
        self.assertIn("Cảng Cát Lái", docx_text)
        self.assertIn("Hàng đóng bao - Gạo - 100.000 MTS", docx_text)
        self.assertIn("Đại lý Phương Nam", docx_text)
        self.assertIn("Trần Minh Tuấn", docx_text)
        self.assertIn("Kiểm dịch thực vật", docx_text)

        xlsx_bytes = client.get(f"/api/vessels/{v_load['id']}/export/xlsx?lang=vi&tz_offset=7").content
        wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
        ws = wb.active
        xlsx_dump = " ".join(str(v) for row in ws.iter_rows(values_only=True) for v in row if v is not None)
        self.assertIn("SGCL trực tiếp", xlsx_dump)
        self.assertIn("Cảng Phú Mỹ", xlsx_dump)
        self.assertIn("Nguyễn Văn Hùng", xlsx_dump)

        pdf_bytes = client.get(f"/api/vessels/{v_disch['id']}/export/pdf?lang=vi&tz_offset=7").content
        p_doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        pdf_text = "\n".join(page.get_text("text") for page in p_doc)
        p_doc.close()
        self.assertIn("Cảng Cát Lái", pdf_text)
        self.assertIn("Trần Minh Tuấn", pdf_text)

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
            self.assertEqual(v_mig["port_operation"], "LOADING_PORT")
            self.assertEqual(v_mig["alert_before_hours"], 24.0)
            self.assertTrue(v_mig["alert_enabled"])
            self.assertEqual(len(v_mig["checklist"]), 13)
        finally:
            database.DB_PATH = saved_db

    # -------------------- TEST MỤC 1, 2, 4: FRONTEND HTML CHECKS --------------------
    def test_05_frontend_ui_features_present(self) -> None:
        html_path = os.path.join(main.STATIC_DIR, "index.html")
        with open(html_path, "r", encoding="utf-8") as f:
            html = f.read()

        # Mục 1: Alarm UI
        self.assertIn("navbarAlarmBtn", html)
        self.assertIn("getVesselAlarmState", html)
        self.assertIn("playAlarmChime", html)
        self.assertIn("Notification.requestPermission", html)
        self.assertIn("30000", html)
        self.assertIn("openQuickAlarmModal", html)

        # Mục 2: Search input & bỏ dấu tiếng Việt
        self.assertIn("vesselSearchInput", html)
        self.assertIn("normalizeSearchText", html)
        self.assertIn("searchQuery", html)

        # Mục 3: Extended metadata inputs & header display
        for field in ["port_operation", "port_name", "cargo_info", "sub_agent", "boarding_agent", "is_agricultural", "alert_before_hours", "alert_enabled"]:
            self.assertIn(field, html)

        # Mục 4: Strictly 2 roles ADMIN & SGCL on login / modals (no ops_kien / viewer demo buttons)
        self.assertIn("sgcl_member", html)
        self.assertNotIn("ops_kien", html)
        self.assertNotIn("View@123", html)


if __name__ == "__main__":
    unittest.main(verbosity=2)
