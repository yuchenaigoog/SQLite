import http.client
import http.cookiejar
import io
import json
import os
import sys
import tempfile
import threading
import unittest
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from unittest import mock
from xml.sax.saxutils import escape

PROJECT_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if PROJECT_DIR not in sys.path:
    sys.path.insert(0, PROJECT_DIR)

import ai_analyst
from init_db import init_db, upsert_user
from server import create_server


def _col_letter(idx: int) -> str:
    res = ""
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        res = chr(65 + rem) + res
    return res


def build_test_xlsx(sheets: list) -> bytes:
    """Build a minimal valid OOXML .xlsx workbook in memory.
    Each item in sheets is (sheet_name, rows), where each cell is either
    a string, int, float, or ('date', serial_number).
    """
    shared_strings = []
    ss_index = {}

    def add_ss(text: str) -> int:
        if text not in ss_index:
            ss_index[text] = len(shared_strings)
            shared_strings.append(text)
        return ss_index[text]

    sheet_xml_list = []
    for sheet_idx, (sheet_name, rows) in enumerate(sheets, start=1):
        row_xml = []
        for r_idx, row in enumerate(rows, start=1):
            cell_xml = []
            for c_idx, val in enumerate(row):
                ref = f"{_col_letter(c_idx)}{r_idx}"
                if isinstance(val, tuple) and len(val) == 2 and val[0] == "date":
                    cell_xml.append(f'<c r="{ref}" s="1"><v>{val[1]}</v></c>')
                elif isinstance(val, (int, float)) and not isinstance(val, bool):
                    cell_xml.append(f'<c r="{ref}"><v>{val}</v></c>')
                else:
                    s_id = add_ss(str(val))
                    cell_xml.append(f'<c r="{ref}" t="s"><v>{s_id}</v></c>')
            row_xml.append(f'<row r="{r_idx}">{"".join(cell_xml)}</row>')
        sheet_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            f'<sheetData>{"".join(row_xml)}</sheetData>'
            "</worksheet>"
        )
        sheet_xml_list.append((sheet_idx, sheet_name, sheet_xml))

    ss_items = "".join(f"<si><t>{escape(s)}</t></si>" for s in shared_strings)
    shared_strings_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(shared_strings)}" uniqueCount="{len(shared_strings)}">'
        f"{ss_items}</sst>"
    )

    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="2">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        "</cellXfs>"
        "</styleSheet>"
    )

    wb_sheets = "".join(
        f'<sheet name="{escape(name)}" sheetId="{idx}" r:id="rId{idx}"/>'
        for idx, name, _ in sheet_xml_list
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f"<sheets>{wb_sheets}</sheets>"
        "</workbook>"
    )

    wb_rels = "".join(
        f'<Relationship Id="rId{idx}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        f'Target="worksheets/sheet{idx}.xml"/>'
        for idx, _, _ in sheet_xml_list
    )
    next_id = len(sheet_xml_list) + 1
    wb_rels += (
        f'<Relationship Id="rId{next_id}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" '
        'Target="sharedStrings.xml"/>'
        f'<Relationship Id="rId{next_id + 1}" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
    )
    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f"{wb_rels}</Relationships>"
    )

    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )

    override_sheets = "".join(
        f'<Override PartName="/xl/worksheets/sheet{idx}.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for idx, _, _ in sheet_xml_list
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        f"{override_sheets}</Types>"
    )

    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        zf.writestr("xl/sharedStrings.xml", shared_strings_xml)
        zf.writestr("xl/styles.xml", styles_xml)
        for idx, _, s_xml in sheet_xml_list:
            zf.writestr(f"xl/worksheets/sheet{idx}.xml", s_xml)
    return buf.getvalue()


class PortalTestCase(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.db_path = os.path.join(self.tmpdir.name, "test.db")
        init_db(self.db_path, reset=True)
        self.server = create_server("127.0.0.1", 0, self.db_path)
        self.port = self.server.server_address[1]
        self.base_url = f"http://127.0.0.1:{self.port}"
        self.thread = threading.Thread(target=self.server.serve_forever, daemon=True)
        self.thread.start()

        self.cookie_jar = http.cookiejar.CookieJar()
        self.opener = urllib.request.build_opener(
            urllib.request.ProxyHandler({}),
            urllib.request.HTTPCookieProcessor(self.cookie_jar),
        )

    def tearDown(self) -> None:
        self.server.shutdown()
        self.server.server_close()
        self.thread.join(timeout=2)
        self.tmpdir.cleanup()

    def _request(self, method: str, path: str, body: dict = None):
        data = None
        headers = {}
        if body is not None:
            data = json.dumps(body).encode("utf-8")
            headers["Content-Type"] = "application/json"
        req = urllib.request.Request(
            self.base_url + path,
            data=data,
            headers=headers,
            method=method,
        )
        try:
            with self.opener.open(req) as resp:
                raw = resp.read().decode("utf-8")
                return resp.status, dict(resp.headers), raw
        except urllib.error.HTTPError as err:
            raw = err.read().decode("utf-8")
            return err.code, dict(err.headers), raw

    def _upload_analyze(self, filename: str, raw_bytes: bytes):
        req = urllib.request.Request(
            self.base_url + "/api/import/analyze",
            data=raw_bytes,
            headers={
                "Content-Type": "application/octet-stream",
                "X-Filename": urllib.parse.quote(filename),
            },
            method="POST",
        )
        try:
            with self.opener.open(req) as resp:
                return resp.status, json.loads(resp.read().decode("utf-8"))
        except urllib.error.HTTPError as err:
            return err.code, json.loads(err.read().decode("utf-8"))

    def _login(self, username: str, password: str):
        status, headers, raw = self._request(
            "POST",
            "/api/login",
            {"username": username, "password": password},
        )
        return status, headers, json.loads(raw)

    def test_01_unauthenticated_api_returns_401(self) -> None:
        for endpoint in ("/api/me", "/api/products", "/api/customers", "/api/datasets"):
            status, _, raw = self._request("GET", endpoint)
            self.assertEqual(status, 401, f"{endpoint} should require auth")
            self.assertIn("error", json.loads(raw))

    def test_02_invalid_login_returns_401(self) -> None:
        status, _, data = self._login("admin", "wrong-password")
        self.assertEqual(status, 401)
        self.assertIn("error", data)

    def test_03_valid_login_sets_httponly_cookie_and_authenticates_me(self) -> None:
        status, headers, data = self._login("viewer", "viewer123")
        self.assertEqual(status, 200)
        self.assertTrue(data["authenticated"])
        self.assertEqual(data["user"]["username"], "viewer")
        self.assertFalse(data["user"]["can_import"])
        set_cookie = headers.get("Set-Cookie", "")
        self.assertIn("HttpOnly", set_cookie)
        self.assertIn("session_id=", set_cookie)

        me_status, _, me_raw = self._request("GET", "/api/me")
        self.assertEqual(me_status, 200)
        me_data = json.loads(me_raw)
        self.assertEqual(me_data["user"]["username"], "viewer")

    def test_04_products_query_filter_sort_and_pagination(self) -> None:
        status, _, _ = self._login("viewer", "viewer123")
        self.assertEqual(status, 200)

        st, _, raw = self._request("GET", "/api/products?page=1&page_size=5")
        self.assertEqual(st, 200)
        payload = json.loads(raw)
        self.assertEqual(payload["total"], 18)
        self.assertEqual(len(payload["items"]), 5)
        self.assertEqual(payload["total_pages"], 4)

        q = urllib.parse.urlencode({"q": "筆電", "status": "上架中", "sort": "price", "order": "desc"})
        st2, _, raw2 = self._request("GET", f"/api/products?{q}")
        self.assertEqual(st2, 200)
        p2 = json.loads(raw2)
        self.assertGreater(p2["total"], 0)
        prices = [item["price"] for item in p2["items"]]
        self.assertEqual(prices, sorted(prices, reverse=True))
        for item in p2["items"]:
            self.assertEqual(item["status"], "上架中")

    def test_05_customers_query_filter_sort_and_pagination(self) -> None:
        self._login("admin", "admin123")
        q = urllib.parse.urlencode({"tier": "VIP", "city": "台北市", "sort": "code", "order": "asc"})
        st, _, raw = self._request("GET", f"/api/customers?{q}")
        self.assertEqual(st, 200)
        payload = json.loads(raw)
        self.assertGreaterEqual(payload["total"], 1)
        for item in payload["items"]:
            self.assertEqual(item["tier"], "VIP")
            self.assertEqual(item["city"], "台北市")

    def test_06_sql_injection_payload_and_invalid_sort_are_safe(self) -> None:
        self._login("viewer", "viewer123")
        q = urllib.parse.urlencode({
            "q": "' OR '1'='1' --",
            "sort": "price; DROP TABLE products;--",
            "order": "DESC; SELECT 1",
        })
        st, _, raw = self._request("GET", f"/api/products?{q}")
        self.assertEqual(st, 200)
        payload = json.loads(raw)
        self.assertEqual(payload["total"], 0)
        self.assertEqual(payload["items"], [])

        st_all, _, raw_all = self._request("GET", "/api/products")
        self.assertEqual(st_all, 200)
        self.assertEqual(json.loads(raw_all)["total"], 18)

    def test_07_write_methods_are_rejected_with_405(self) -> None:
        self._login("admin", "admin123")
        for method in ("POST", "DELETE", "PUT"):
            st, _, _ = self._request(method, "/api/products", {"name": "hack"})
            self.assertEqual(st, 405)

    def test_08_logout_invalidates_session(self) -> None:
        self._login("viewer", "viewer123")
        st_out, _, _ = self._request("POST", "/api/logout", {})
        self.assertEqual(st_out, 200)

        st_after, _, _ = self._request("GET", "/api/products")
        self.assertEqual(st_after, 401)

    def test_09_upsert_user_allows_login(self) -> None:
        upsert_user(self.db_path, "alice", "SecretPass!99", "愛麗絲", role="viewer")
        status, _, data = self._login("alice", "SecretPass!99")
        self.assertEqual(status, 200)
        self.assertEqual(data["user"]["display_name"], "愛麗絲")

    def test_10_static_assets_and_path_traversal_protection(self) -> None:
        for path in ("/", "/static/style.css", "/static/app.js"):
            st, _, _ = self._request("GET", path)
            self.assertEqual(st, 200, f"{path} should return 200")

        conn = http.client.HTTPConnection("127.0.0.1", self.port, timeout=3)
        try:
            conn.request("GET", "/static/../server.py")
            resp = conn.getresponse()
            resp.read()
            self.assertIn(resp.status, (403, 404))
        finally:
            conn.close()

    def test_11_importer_role_permissions_and_viewer_blocked(self) -> None:
        st, _, data = self._login("importer", "import123")
        self.assertEqual(st, 200)
        self.assertEqual(data["user"]["role"], "importer")
        self.assertTrue(data["user"]["can_import"])

        self._login("viewer", "viewer123")
        xlsx_bytes = build_test_xlsx([
            ("測試表", [["名稱", "數量"], ["項目A", 10], ["項目B", 20]])
        ])
        st_analyze, res_analyze = self._upload_analyze("test.xlsx", xlsx_bytes)
        self.assertEqual(st_analyze, 403)
        self.assertIn("error", res_analyze)

        st_commit, _, raw_commit = self._request(
            "POST",
            "/api/import/commit",
            {"upload_id": "fake", "target_mode": "new_table"},
        )
        self.assertEqual(st_commit, 403)
        self.assertIn("error", json.loads(raw_commit))

        st_del, _, _ = self._request("DELETE", "/api/datasets/1", {})
        self.assertEqual(st_del, 403)

    def test_12_excel_analyze_and_commit_with_types_and_dates(self) -> None:
        self._login("importer", "import123")
        xlsx_bytes = build_test_xlsx([
            (
                "銷售明細",
                [
                    ["訂單編號", "客戶電話", "地區", "數量", "折扣率", "訂單日期"],
                    ["ORD-01", "0912345678", "台北", 3, 0.95, ("date", 46346)],
                    ["ORD-02", "0987654321", "台中", 5, 0.88, ("date", 46347)],
                    ["ORD-03", "0911222333", "台北", 2, 1.0, ("date", 46348)],
                ],
            ),
            (
                "摘要說明",
                [
                    ["項目", "備註"],
                    ["測試", "第二個工作表"],
                ],
            ),
        ])

        st_a, analysis = self._upload_analyze("sales_2026.xlsx", xlsx_bytes)
        self.assertEqual(st_a, 200)
        self.assertEqual(len(analysis["sheets"]), 2)

        sheet1 = analysis["sheets"][0]
        self.assertEqual(sheet1["sheet_name"], "銷售明細")
        self.assertEqual(sheet1["row_count"], 3)
        cols = {c["label"]: c for c in sheet1["columns"]}
        self.assertEqual(cols["客戶電話"]["sql_type"], "TEXT")
        self.assertEqual(cols["數量"]["sql_type"], "INTEGER")
        self.assertEqual(cols["折扣率"]["sql_type"], "REAL")
        self.assertEqual(cols["訂單日期"]["sql_type"], "TEXT")
        self.assertEqual(sheet1["preview_rows"][0][cols["客戶電話"]["key"]], "0912345678")
        self.assertEqual(sheet1["preview_rows"][0][cols["訂單日期"]["key"]], "2026-11-20")

        st_c, _, raw_c = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": analysis["upload_id"],
                "sheet_name": "銷售明細",
                "target_mode": "new_table",
                "display_name": "2026 銷售測試",
                "column_types": {},
            },
        )
        self.assertEqual(st_c, 200)
        commit_data = json.loads(raw_c)
        self.assertEqual(commit_data["row_count"], 3)
        dataset_id = commit_data["dataset_id"]

        # Viewer can query the newly imported table
        self._login("viewer", "viewer123")
        st_list, _, raw_list = self._request("GET", "/api/datasets")
        self.assertEqual(st_list, 200)
        datasets = json.loads(raw_list)["datasets"]
        self.assertEqual(len(datasets), 1)
        self.assertEqual(datasets[0]["display_name"], "2026 銷售測試")

        region_key = cols["地區"]["key"]
        q = urllib.parse.urlencode({"filter1_col": region_key, "filter1_val": "台北"})
        st_q, _, raw_q = self._request("GET", f"/api/datasets/{dataset_id}?{q}")
        self.assertEqual(st_q, 200)
        q_data = json.loads(raw_q)
        self.assertEqual(q_data["total"], 2)
        self.assertEqual(q_data["items"][0][cols["客戶電話"]["key"]], "0912345678")

    def test_13_csv_append_products_and_query(self) -> None:
        self._login("importer", "import123")
        csv_text = (
            "商品編號,商品名稱,分類,單價,庫存,狀態,商品說明\n"
            "EX-9001,Excel 測試鍵盤,周邊配件,2500,14,上架中,由 CSV 匯入的新商品\n"
        ).encode("utf-8-sig")

        st_a, analysis = self._upload_analyze("new_products.csv", csv_text)
        self.assertEqual(st_a, 200)
        self.assertEqual(analysis["sheets"][0]["matched_builtin"], "products")

        st_c, _, raw_c = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": analysis["upload_id"],
                "sheet_name": "CSV資料",
                "target_mode": "append_products",
                "display_name": "商品庫存",
                "column_types": {},
            },
        )
        self.assertEqual(st_c, 200)
        self.assertEqual(json.loads(raw_c)["row_count"], 1)

        st_p, _, raw_p = self._request("GET", "/api/products?q=EX-9001")
        self.assertEqual(st_p, 200)
        p_data = json.loads(raw_p)
        self.assertEqual(p_data["total"], 1)
        self.assertEqual(p_data["items"][0]["name"], "Excel 測試鍵盤")

    def test_14_legacy_xls_rejected_with_400(self) -> None:
        self._login("importer", "import123")
        st_a, res = self._upload_analyze("legacy.xls", b"dummy binary")
        self.assertEqual(st_a, 400)
        self.assertIn(".xlsx", res["error"])

    def test_15_importer_can_delete_custom_dataset(self) -> None:
        self._login("importer", "import123")
        xlsx_bytes = build_test_xlsx([("工作表1", [["名稱", "數值"], ["A", 1]])])
        st_a, analysis = self._upload_analyze("temp.xlsx", xlsx_bytes)
        self.assertEqual(st_a, 200)

        st_c, _, raw_c = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": analysis["upload_id"],
                "sheet_name": "工作表1",
                "target_mode": "new_table",
                "display_name": "待刪除表",
                "column_types": {},
            },
        )
        self.assertEqual(st_c, 200)
        ds_id = json.loads(raw_c)["dataset_id"]

        st_d, _, _ = self._request("DELETE", f"/api/datasets/{ds_id}", {})
        self.assertEqual(st_d, 200)

        st_get, _, _ = self._request("GET", f"/api/datasets/{ds_id}")
        self.assertEqual(st_get, 404)

    def test_16_ai_endpoints_require_auth(self) -> None:
        st_s, _, _ = self._request("GET", "/api/ai/status")
        self.assertEqual(st_s, 401)
        st_a, _, _ = self._request("POST", "/api/ai/ask", {"dataset": "products", "question": "摘要"})
        self.assertEqual(st_a, 401)

    def test_17_ai_status_and_ask_success(self) -> None:
        self._login("viewer", "viewer123")
        with mock.patch.object(ai_analyst, "find_agy_binary", return_value="/usr/local/bin/agy"), \
             mock.patch.object(ai_analyst, "get_agy_status", return_value={"available": True, "path": "/usr/local/bin/agy", "version": "1.5.18"}):
            st_s, _, raw_s = self._request("GET", "/api/ai/status")
            self.assertEqual(st_s, 200)
            s_data = json.loads(raw_s)
            self.assertTrue(s_data["available"])
            self.assertEqual(s_data["version"], "1.5.18")

        captured = {}

        def fake_run(prompt: str, timeout_sec: int = 90, model=None):
            captured["prompt"] = prompt
            chosen, label = ai_analyst.resolve_model(model)
            return {
                "answer": "目前共有 18 項商品，低庫存有 5 項。",
                "elapsed_ms": 420,
                "model": chosen,
                "model_label": label,
            }

        with mock.patch.object(ai_analyst, "run_agy_prompt", side_effect=fake_run):
            st_a, _, raw_a = self._request(
                "POST",
                "/api/ai/ask",
                {"dataset": "products", "question": "商品總數與低庫存有多少？"},
            )
            self.assertEqual(st_a, 200)
            a_data = json.loads(raw_a)
            self.assertEqual(a_data["engine"], "agy")
            self.assertEqual(a_data["dataset_label"], "商品庫存")
            self.assertEqual(a_data["row_count"], 18)
            self.assertIn("目前共有 18 項商品", a_data["answer"])
            self.assertIn("AeroBook Pro 14", captured["prompt"])
            self.assertEqual(ai_analyst.DEFAULT_AGY_MODEL, "gemini-4-hydrogen-medium")
            self.assertEqual(a_data["model"], "gemini-4-hydrogen-medium")
            self.assertEqual(a_data["model_label"], "Gemini 4 Hydrogen (Medium)")

    def test_18_ai_validation_and_unavailable_handling(self) -> None:
        self._login("viewer", "viewer123")
        st_empty, _, raw_empty = self._request(
            "POST",
            "/api/ai/ask",
            {"dataset": "products", "question": "   "},
        )
        self.assertEqual(st_empty, 400)
        self.assertIn("error", json.loads(raw_empty))

        with mock.patch.object(ai_analyst, "find_agy_binary", return_value=None):
            st_missing, _, raw_missing = self._request(
                "POST",
                "/api/ai/ask",
                {"dataset": "products", "question": "摘要"},
            )
            self.assertEqual(st_missing, 503)
            self.assertEqual(json.loads(raw_missing)["code"], "AGY_NOT_FOUND")

    def test_19_ai_import_analysis_endpoint(self) -> None:
        self._login("importer", "import123")
        xlsx_bytes = build_test_xlsx([
            (
                "業績紀錄",
                [
                    ["單號", "業務", "電話", "區域", "金額"],
                    ["S-1", "王小明", "0912345678", "台北", 12000],
                    ["S-2", "李小華", "0988777666", "台中", 8500],
                ],
            )
        ])
        st_a, analysis = self._upload_analyze("業績表.xlsx", xlsx_bytes)
        self.assertEqual(st_a, 200)

        fake_ai_reply = json.dumps(
            {
                "suggested_db_name": "sales_performance_2026",
                "suggested_display_name": "2026 業務業績紀錄",
                "domain_category": "銷售業績",
                "summary": "共 2 筆業務銷售資料，包含台北與台中區域。",
                "recommended_indexes": ["col_4"],
                "columns": [
                    {"key": "col_1", "recommended_type": "TEXT", "description": "訂單編號", "warning": ""},
                    {"key": "col_2", "recommended_type": "TEXT", "description": "業務員姓名", "warning": ""},
                    {"key": "col_3", "recommended_type": "INTEGER", "description": "聯絡電話", "warning": ""},
                    {"key": "col_4", "recommended_type": "TEXT", "description": "銷售區域", "warning": ""},
                    {"key": "col_5", "recommended_type": "INTEGER", "description": "成交金額", "warning": ""},
                ],
            },
            ensure_ascii=False,
        )
        with mock.patch.object(
            ai_analyst,
            "run_agy_prompt",
            return_value={"answer": f"```json\n{fake_ai_reply}\n```", "elapsed_ms": 510},
        ):
            st_ai, _, raw_ai = self._request(
                "POST",
                "/api/import/ai-analyze",
                {"upload_id": analysis["upload_id"], "sheet_name": "業績紀錄"},
            )
            self.assertEqual(st_ai, 200)
            ai_data = json.loads(raw_ai)["ai"]
            self.assertEqual(ai_data["suggested_db_name"], "sales_performance_2026")
            self.assertEqual(ai_data["domain_category"], "銷售業績")
            self.assertEqual(ai_data["recommended_indexes"], ["col_4"])
            cols_by_key = {c["key"]: c for c in ai_data["columns"]}
            # Leading-zero phone number must stay TEXT even if AI returned INTEGER
            self.assertEqual(cols_by_key["col_3"]["recommended_type"], "TEXT")

        # Viewer must be rejected with 403
        self._login("viewer", "viewer123")
        st_forbidden, _, _ = self._request(
            "POST",
            "/api/import/ai-analyze",
            {"upload_id": analysis["upload_id"], "sheet_name": "業績紀錄"},
        )
        self.assertEqual(st_forbidden, 403)

    def test_20_commit_creates_separate_sqlite_db_file_and_queries_and_deletes(self) -> None:
        self._login("importer", "import123")
        xlsx_bytes = build_test_xlsx([
            (
                "採購清單",
                [
                    ["單號", "部門", "金額"],
                    ["PO-01", "研發部", 35000],
                    ["PO-02", "行銷部", 18000],
                ],
            )
        ])
        st_a, analysis = self._upload_analyze("purchase_orders.xlsx", xlsx_bytes)
        self.assertEqual(st_a, 200)

        st_c, _, raw_c = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": analysis["upload_id"],
                "sheet_name": "採購清單",
                "target_mode": "new_table",
                "display_name": "採購清單 2026",
                "db_mode": "separate_db",
                "db_name": "purchase_2026",
                "ai_summary": "公司年度採購單明細",
                "recommended_indexes": ["col_2"],
                "column_descriptions": {"col_1": "採購單編號", "col_3": "總金額"},
                "column_types": {},
            },
        )
        self.assertEqual(st_c, 200)
        c_data = json.loads(raw_c)
        self.assertEqual(c_data["db_file"], "purchase_2026.db")
        self.assertEqual(c_data["db_rel_path"], "databases/purchase_2026.db")
        dataset_id = c_data["dataset_id"]

        separate_db_path = os.path.join(self.tmpdir.name, "databases", "purchase_2026.db")
        self.assertTrue(os.path.isfile(separate_db_path))

        # Query works against the standalone DB file
        q_str = urllib.parse.urlencode({"q": "研發部"})
        st_q, _, raw_q = self._request("GET", f"/api/datasets/{dataset_id}?{q_str}")
        self.assertEqual(st_q, 200)
        q_data = json.loads(raw_q)
        self.assertEqual(q_data["total"], 1)
        self.assertEqual(q_data["dataset"]["db_file"], "purchase_2026.db")
        self.assertEqual(q_data["dataset"]["ai_summary"], "公司年度採購單明細")

        # AI ask also reads from the standalone DB file
        with mock.patch.object(
            ai_analyst,
            "run_agy_prompt",
            return_value={"answer": "研發部採購金額為 35,000 元。", "elapsed_ms": 120},
        ) as mocked_run:
            st_ask, _, raw_ask = self._request(
                "POST",
                "/api/ai/ask",
                {"dataset": f"custom:{dataset_id}", "question": "研發部採購多少？"},
            )
            self.assertEqual(st_ask, 200)
            self.assertIn("PO-01", mocked_run.call_args.kwargs["prompt"])
            self.assertIn("研發部", json.loads(raw_ask)["answer"])

        # Deleting the dataset also removes the standalone .db file
        st_d, _, _ = self._request("DELETE", f"/api/datasets/{dataset_id}", {})
        self.assertEqual(st_d, 200)
        self.assertFalse(os.path.exists(separate_db_path))

    def test_21_model_list_and_user_selected_model_forwarded(self) -> None:
        self._login("importer", "import123")
        fake_models = [
            {"id": "gemini-4-hydrogen-medium", "label": "Gemini 4 Hydrogen (Medium)"},
            {"id": "gemini-3.8-flash-low", "label": "Gemini 3.8 Flash (Low)"},
        ]
        with mock.patch.object(ai_analyst, "find_agy_binary", return_value="/usr/local/bin/agy"), \
             mock.patch.object(ai_analyst, "list_agy_models", return_value=fake_models), \
             mock.patch.object(ai_analyst.subprocess, "run") as mocked_sub:
            mocked_sub.return_value = mock.Mock(returncode=0, stdout="1.5.18\n", stderr="")
            st_s, _, raw_s = self._request("GET", "/api/ai/status")
            self.assertEqual(st_s, 200)
            s_data = json.loads(raw_s)
            self.assertEqual(s_data["default_model"], "gemini-4-hydrogen-medium")
            self.assertEqual([m["id"] for m in s_data["models"]], [m["id"] for m in fake_models])

        calls = []

        def fake_run(prompt: str, timeout_sec: int = 90, model=None):
            calls.append(model)
            chosen, label = ai_analyst.resolve_model(model)
            return {"answer": "OK", "elapsed_ms": 5, "model": chosen, "model_label": label}

        with mock.patch.object(ai_analyst, "list_agy_models", return_value=fake_models), \
             mock.patch.object(ai_analyst, "run_agy_prompt", side_effect=fake_run):
            st_a, _, raw_a = self._request(
                "POST",
                "/api/ai/ask",
                {"dataset": "products", "question": "摘要", "model": "gemini-3.8-flash-low"},
            )
            self.assertEqual(st_a, 200)
            a_data = json.loads(raw_a)
            self.assertEqual(a_data["model"], "gemini-3.8-flash-low")
            self.assertEqual(calls[-1], "gemini-3.8-flash-low")

            st_bad, _, _ = self._request(
                "POST",
                "/api/ai/ask",
                {"dataset": "products", "question": "摘要", "model": "--bad"},
            )
            self.assertEqual(st_bad, 400)

            st_non_gemini, _, _ = self._request(
                "POST",
                "/api/ai/ask",
                {"dataset": "products", "question": "摘要", "model": "claude-sonnet-5-5-medium"},
            )
            self.assertEqual(st_non_gemini, 400)

            xlsx_bytes = build_test_xlsx([("測試表", [["欄位A", "數值"], ["甲", 1]])])
            st_up, up_data = self._upload_analyze("test_model.xlsx", xlsx_bytes)
            self.assertEqual(st_up, 200)

        def fake_import_run(prompt: str, timeout_sec: int = 90, model=None):
            calls.append(model)
            chosen, label = ai_analyst.resolve_model(model)
            return {
                "answer": json.dumps(
                    {
                        "suggested_db_name": "test_model_db",
                        "suggested_display_name": "測試表",
                        "domain_category": "一般資料",
                        "summary": "測試摘要",
                        "recommended_indexes": ["col_1"],
                        "columns": [],
                    },
                    ensure_ascii=False,
                ),
                "elapsed_ms": 12,
                "model": chosen,
                "model_label": label,
            }

        with mock.patch.object(ai_analyst, "list_agy_models", return_value=fake_models), \
             mock.patch.object(ai_analyst, "run_agy_prompt", side_effect=fake_import_run):
            st_imp, _, raw_imp = self._request(
                "POST",
                "/api/import/ai-analyze",
                {
                    "upload_id": up_data["upload_id"],
                    "sheet_name": "測試表",
                    "model": "gemini-4-neon-high",
                },
            )
            self.assertEqual(st_imp, 200)
            imp_ai = json.loads(raw_imp)["ai"]
            self.assertEqual(imp_ai["model"], "gemini-4-neon-high")
            self.assertEqual(calls[-1], "gemini-4-neon-high")

    def test_22_list_agy_models_parses_spinner_output(self) -> None:
        raw_out = (
            "\r⠋ Fetching available models...\r⠙ Fetching available models...\r"
            "gemini-4-neon-high             Gemini 4 Neon (High)\r\n"
            "gemini-4-hydrogen-medium       Gemini 4 Hydrogen (Medium)\r\n"
            "gemini-pro-orchestrator-neon   Orchestrator (Neon)\r\n"
            "claude-sonnet-5-5-high         Claude Sonnet 5.5 (High)\r\n"
            "gpt-oss-120b-medium            GPT-OSS 120B (Medium)\r\n"
        )
        with mock.patch.object(ai_analyst, "find_agy_binary", return_value="/usr/local/bin/agy"), \
             mock.patch.object(ai_analyst.subprocess, "run") as mocked_sub:
            mocked_sub.return_value = mock.Mock(returncode=0, stdout=raw_out, stderr="")
            models = ai_analyst.list_agy_models(force_refresh=True)
        self.assertEqual(
            [m["id"] for m in models],
            ["gemini-4-neon-high", "gemini-4-hydrogen-medium"],
        )
        self.assertEqual(models[0]["label"], "Gemini 4 Neon (High)")
        ai_analyst.list_agy_models(force_refresh=True)

    def test_23_single_import_creates_raw_and_db_backups_and_skips_in_file_duplicates(self) -> None:
        self._login("importer", "import123")
        xlsx_bytes = build_test_xlsx([
            (
                "出貨表",
                [
                    ["單號", "品項", "數量"],
                    ["D-001", "筆電", 2],
                    ["D-002", "螢幕", 3],
                    ["D-001", "筆電", 2],  # exact duplicate row
                ],
            )
        ])
        st_a, analysis = self._upload_analyze("shipments.xlsx", xlsx_bytes)
        self.assertEqual(st_a, 200)
        self.assertEqual(analysis["sheets"][0]["in_file_duplicates"], 1)

        st_c, _, raw_c = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": analysis["upload_id"],
                "sheet_name": "出貨表",
                "target_mode": "new_table",
                "display_name": "出貨明細",
                "db_mode": "separate_db",
                "db_name": "shipments_2026",
                "dedupe_mode": "skip",
                "column_types": {},
            },
        )
        self.assertEqual(st_c, 200)
        c_data = json.loads(raw_c)
        self.assertEqual(c_data["inserted_rows"], 2)
        self.assertEqual(c_data["skipped_duplicates"], 1)
        self.assertEqual(len(c_data["duplicates"]), 1)
        self.assertEqual(c_data["duplicates"][0]["row_number"], 4)
        self.assertTrue(os.path.isfile(os.path.join(self.tmpdir.name, c_data["raw_backup_path"])))
        self.assertTrue(os.path.isfile(os.path.join(self.tmpdir.name, c_data["db_backup_path"])))

    def test_24_append_custom_and_products_skip_existing_duplicates_and_warn_same_file_sha256(self) -> None:
        self._login("importer", "import123")
        file1 = build_test_xlsx([
            ("銷貨", [["單號", "城市", "金額"], ["A-1", "台北", 100], ["A-2", "新竹", 200]])
        ])
        st_a1, a1 = self._upload_analyze("jan.xlsx", file1)
        self.assertEqual(st_a1, 200)
        self.assertEqual(a1["previously_imported"], [])

        st_c1, _, raw_c1 = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": a1["upload_id"],
                "sheet_name": "銷貨",
                "target_mode": "new_table",
                "display_name": "月銷貨",
                "db_mode": "separate_db",
                "db_name": "monthly_sales",
                "dedupe_mode": "skip",
                "column_types": {},
            },
        )
        self.assertEqual(st_c1, 200)
        ds_id = json.loads(raw_c1)["dataset_id"]

        # Re-uploading identical file triggers previously_imported warning
        st_a_same, a_same = self._upload_analyze("jan_copy.xlsx", file1)
        self.assertEqual(st_a_same, 200)
        self.assertEqual(len(a_same["previously_imported"]), 1)
        self.assertEqual(a_same["sheets"][0]["matching_existing_datasets"][0]["id"], ds_id)

        # Appending file2 with 1 existing duplicate + 1 new row skips duplicate
        file2 = build_test_xlsx([
            ("銷貨", [["單號", "城市", "金額"], ["A-2", "新竹", 200], ["A-3", "高雄", 300]])
        ])
        st_a2, a2 = self._upload_analyze("feb.xlsx", file2)
        self.assertEqual(st_a2, 200)

        st_c2, _, raw_c2 = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": a2["upload_id"],
                "sheet_name": "銷貨",
                "target_mode": "append_custom",
                "target_dataset_id": ds_id,
                "dedupe_mode": "skip",
                "column_types": {},
            },
        )
        self.assertEqual(st_c2, 200)
        c2 = json.loads(raw_c2)
        self.assertEqual(c2["inserted_rows"], 1)
        self.assertEqual(c2["skipped_duplicates"], 1)
        self.assertEqual(c2["total_rows_after"], 3)
        self.assertEqual(c2["duplicates"][0]["reason"], "資料庫已存在")

        # Built-in products with dedupe_mode="skip" preserves existing SKU
        csv_bytes = (
            "商品編號,商品名稱,分類,單價,庫存,狀態\n"
            "NB-1001,不該覆蓋的名稱,筆記型電腦,99999,1,已停售\n"
            "EX-9002,全新配件,周邊配件,1500,8,上架中\n"
        ).encode("utf-8-sig")
        st_ap, ap = self._upload_analyze("prod_add.csv", csv_bytes)
        self.assertEqual(st_ap, 200)
        st_cp, _, raw_cp = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": ap["upload_id"],
                "sheet_name": "CSV資料",
                "target_mode": "append_products",
                "dedupe_mode": "skip",
                "column_types": {},
            },
        )
        self.assertEqual(st_cp, 200)
        cp = json.loads(raw_cp)
        self.assertEqual(cp["inserted_rows"], 1)
        self.assertEqual(cp["skipped_duplicates"], 1)
        st_check, _, raw_check = self._request("GET", "/api/products?q=NB-1001")
        self.assertEqual(st_check, 200)
        self.assertEqual(json.loads(raw_check)["items"][0]["price"], 42900)

    def test_25_batch_plan_groups_by_schema_merges_into_one_db_and_skips_cross_file_duplicates(self) -> None:
        self._login("importer", "import123")
        f1 = build_test_xlsx([
            ("明細", [["編號", "地區", "金額"], ["S1", "台北", 100], ["S2", "台中", 200]])
        ])
        f2 = build_test_xlsx([
            ("明細", [["編號", "地區", "金額"], ["S2", "台中", 200], ["S3", "高雄", 300]])
        ])
        f3 = build_test_xlsx([
            ("人員", [["姓名", "部門"], ["陳一", "業務"]])
        ])

        _, a1 = self._upload_analyze("batch_jan.xlsx", f1)
        _, a2 = self._upload_analyze("batch_feb.xlsx", f2)
        _, a3 = self._upload_analyze("staff.xlsx", f3)

        st_plan, _, raw_plan = self._request(
            "POST",
            "/api/import/batch-plan",
            {
                "items": [
                    {"upload_id": a1["upload_id"], "sheet_name": "明細"},
                    {"upload_id": a2["upload_id"], "sheet_name": "明細"},
                    {"upload_id": a3["upload_id"], "sheet_name": "人員"},
                ]
            },
        )
        self.assertEqual(st_plan, 200)
        groups = json.loads(raw_plan)["groups"]
        self.assertEqual(len(groups), 2)
        self.assertEqual(len(groups[0]["files"]), 2)
        self.assertEqual(groups[0]["total_rows"], 4)
        self.assertEqual(groups[0]["unique_rows"], 3)
        self.assertEqual(groups[0]["duplicate_rows"], 1)
        self.assertIn("跨檔重複", groups[0]["duplicate_samples"][0]["reason"])

        st_commit, _, raw_commit = self._request(
            "POST",
            "/api/import/batch-commit",
            {
                "groups": [
                    {
                        "items": [
                            {"upload_id": a1["upload_id"], "sheet_name": "明細"},
                            {"upload_id": a2["upload_id"], "sheet_name": "明細"},
                        ],
                        "target_mode": "new_table",
                        "display_name": "一二月合併銷售",
                        "db_mode": "separate_db",
                        "db_name": "sales_jan_feb",
                        "dedupe_mode": "skip",
                    },
                    {
                        "items": [{"upload_id": a3["upload_id"], "sheet_name": "人員"}],
                        "target_mode": "new_table",
                        "display_name": "人員名冊",
                        "db_mode": "separate_db",
                        "db_name": "staff_list",
                        "dedupe_mode": "skip",
                    },
                ]
            },
        )
        self.assertEqual(st_commit, 200)
        bc = json.loads(raw_commit)
        self.assertEqual(bc["total_files"], 3)
        self.assertEqual(bc["total_inserted"], 4)
        self.assertEqual(bc["total_skipped_duplicates"], 1)
        self.assertTrue(os.path.isfile(os.path.join(self.tmpdir.name, "databases", "sales_jan_feb.db")))
        self.assertTrue(os.path.isfile(os.path.join(self.tmpdir.name, "databases", "staff_list.db")))

        merged_ds_id = bc["groups"][0]["dataset_id"]
        st_q, _, raw_q = self._request("GET", f"/api/datasets/{merged_ds_id}")
        self.assertEqual(st_q, 200)
        self.assertEqual(json.loads(raw_q)["total"], 3)

    def test_26_backup_history_and_download_security_and_viewer_403(self) -> None:
        self._login("importer", "import123")
        xlsx_bytes = build_test_xlsx([("表1", [["名稱", "數值"], ["A", 10]])])
        _, a1 = self._upload_analyze("bk_test.xlsx", xlsx_bytes)
        st_c, _, raw_c = self._request(
            "POST",
            "/api/import/commit",
            {
                "upload_id": a1["upload_id"],
                "sheet_name": "表1",
                "target_mode": "new_table",
                "display_name": "備份測試",
                "db_mode": "separate_db",
                "db_name": "bk_test",
                "column_types": {},
            },
        )
        self.assertEqual(st_c, 200)
        raw_bk = json.loads(raw_c)["raw_backup_path"]

        st_list, _, raw_list = self._request("GET", "/api/backups")
        self.assertEqual(st_list, 200)
        backups = json.loads(raw_list)["backups"]
        self.assertEqual(len(backups), 1)
        self.assertTrue(backups[0]["raw_backup_exists"])
        self.assertTrue(backups[0]["db_backup_exists"])

        dl_q = urllib.parse.urlencode({"path": raw_bk})
        req = urllib.request.Request(self.base_url + f"/api/backups/download?{dl_q}", method="GET")
        with self.opener.open(req) as resp:
            self.assertEqual(resp.status, 200)
            self.assertEqual(resp.read(), xlsx_bytes)

        bad_q = urllib.parse.urlencode({"path": "backups/../../server.py"})
        st_bad, _, _ = self._request("GET", f"/api/backups/download?{bad_q}")
        self.assertEqual(st_bad, 403)

        self._login("viewer", "viewer123")
        st_v1, _, _ = self._request("GET", "/api/backups")
        self.assertEqual(st_v1, 403)
        st_v2, _, _ = self._request("POST", "/api/import/batch-plan", {"items": []})
        self.assertEqual(st_v2, 403)


if __name__ == "__main__":
    unittest.main()
