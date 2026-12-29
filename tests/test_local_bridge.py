"""測試本機橋接接收端點（LocalBridgeServer）與快速登打預填（apply_prefill）。"""
from __future__ import annotations

import json
import socket

from PySide6.QtWidgets import QApplication

from src.services.local_bridge import (
    LocalBridgeServer,
    parse_http_request,
    sanitize_prefill_payload,
)
from src.ui.app_context import AppContext
from src.ui.entry_page import EntryPage
from src.utils.settings_manager import SettingsManager


def _send_raw_http(port: int, request: bytes, server: LocalBridgeServer) -> bytes:
    with socket.create_connection(("127.0.0.1", port), timeout=2.0) as client:
        client.sendall(request)
        # 在單執行緒測試中直接驅動一次輪詢，不需等 QTimer
        server._poll()
        chunks: list[bytes] = []
        while True:
            data = client.recv(4096)
            if not data:
                break
            chunks.append(data)
        return b"".join(chunks)


def test_sanitize_prefill_payload():
    assert sanitize_prefill_payload({
        "doc_number": " SCO-220-27T1A0111 ",
        "customer": " 和碩(ASU) ",
        "quantity": "1770000",
        "boxes": 11,
    }) == {
        "doc_number": "SCO-220-27T1A0111",
        "customer": "和碩(ASU)",
        "quantity": 1770000,
        "boxes": 11,
        "error": "",
    }
    assert sanitize_prefill_payload({"doc_number": "LIP-1", "error": "查無資料"}) == {
        "doc_number": "LIP-1",
        "customer": "",
        "quantity": 0,
        "boxes": 0,
        "error": "查無資料",
    }
    assert sanitize_prefill_payload({}) is None
    assert sanitize_prefill_payload("invalid") is None
    assert sanitize_prefill_payload({"quantity": -5, "boxes": "abc"}) is None


def test_local_bridge_http_flow():
    app = QApplication.instance() or QApplication([])
    assert app is not None

    received: list[dict] = []
    server = LocalBridgeServer(on_prefill=received.append, port=0)
    assert server.start()
    try:
        # 1. CORS + Private Network preflight
        preflight = (
            b"OPTIONS /prefill HTTP/1.1\r\n"
            b"Host: 127.0.0.1\r\n"
            b"Origin: http://192.168.25.245\r\n"
            b"Access-Control-Request-Private-Network: true\r\n\r\n"
        )
        res = _send_raw_http(server.port, preflight, server).decode("utf-8")
        assert res.startswith("HTTP/1.1 204 No Content")
        assert "Access-Control-Allow-Private-Network: true" in res
        assert "Access-Control-Allow-Origin: http://192.168.25.245" in res

        # 2. Valid POST /prefill
        body = json.dumps({
            "doc_number": "SCO-220-27T1A0111",
            "customer": "和碩(ASU)",
            "quantity": 1770000,
            "boxes": 11,
        }, ensure_ascii=False).encode("utf-8")
        post_req = (
            f"POST /prefill HTTP/1.1\r\n"
            f"Host: 127.0.0.1\r\n"
            f"Origin: http://192.168.25.245\r\n"
            f"Content-Type: application/json\r\n"
            f"Content-Length: {len(body)}\r\n\r\n"
        ).encode("ascii") + body
        res = _send_raw_http(server.port, post_req, server).decode("utf-8")
        assert res.startswith("HTTP/1.1 200 OK")
        assert received == [{
            "doc_number": "SCO-220-27T1A0111",
            "customer": "和碩(ASU)",
            "quantity": 1770000,
            "boxes": 11,
            "error": "",
        }]

        # 2b. Queue scan & poll via GET /next-scan (consumed once)
        picked: list[str] = []
        server._on_scan_picked = picked.append
        assert server.queue_scan("  sco-220-27t1a0111 ") > 0
        next_req = (
            b"GET /next-scan HTTP/1.1\r\n"
            b"Host: 127.0.0.1\r\n"
            b"Origin: http://192.168.25.245\r\n\r\n"
        )
        res1 = _send_raw_http(server.port, next_req, server).decode("utf-8")
        assert res1.startswith("HTTP/1.1 200 OK")
        assert '"barcode": "SCO-220-27T1A0111"' in res1
        assert picked == ["SCO-220-27T1A0111"]

        res2 = _send_raw_http(server.port, next_req, server).decode("utf-8")
        assert '"scan": null' in res2

        # 3. Forbidden origin rejected
        bad_origin = (
            b"POST /prefill HTTP/1.1\r\n"
            b"Host: 127.0.0.1\r\n"
            b"Origin: https://evil.example.com\r\n"
            b"Content-Length: 2\r\n\r\n{}"
        )
        res = _send_raw_http(server.port, bad_origin, server).decode("utf-8")
        assert res.startswith("HTTP/1.1 403 Forbidden")
    finally:
        server.stop()


def test_entry_page_apply_prefill(tmp_path):
    app = QApplication.instance() or QApplication([])
    assert app is not None

    settings = SettingsManager(str(tmp_path / "settings.json"))
    ctx = AppContext(settings)
    page = EntryPage(ctx)
    try:
        page.apply_prefill(
            doc_number="SCO-220-27T1A0111",
            customer="和碩(ASU)",
            quantity=1770000,
            boxes=11,
        )
        assert page.doc_edit.text() == "SCO-220-27T1A0111"
        assert page.company_display.text() == "力禾"
        assert page.customer_combo.currentText() == "和碩(ASU)"
        assert page.quantity_edit.value() == 1770000
        assert page.box_edit.value() == 11

        emitted: list[str] = []
        page.wms_scan_requested.connect(emitted.append)
        page.wms_scan_edit.setText("sco-220-27t1a0111")
        page._on_wms_scan_submit()
        assert emitted == ["SCO-220-27T1A0111"]
        assert page.wms_scan_edit.text() == ""

        page.apply_prefill(error="查無資料：LIP-1")
        assert "查無資料" in page.wms_scan_status.text()
    finally:
        page.close()
        page.deleteLater()


def test_parse_http_request_handles_empty():
    assert parse_http_request(b"") == ("", "", {}, b"")


def test_prefill_without_customer_clears_previous_customer(tmp_path):
    app = QApplication.instance() or QApplication([])
    assert app is not None
    page = EntryPage(AppContext(SettingsManager(str(tmp_path / "settings.json"))))
    try:
        page.apply_prefill(doc_number="SCO-220-TEST0001", customer="測試客戶A", quantity=100, boxes=1)
        assert page.wms_scan_status.text().startswith("✓")
        page.apply_prefill(doc_number="SCO-220-TEST0002", customer="", quantity=200, boxes=2)
        assert page.doc_edit.text() == "SCO-220-TEST0002"
        assert page.customer_combo.currentText() == ""
        assert "查無客戶" in page.wms_scan_status.text()
    finally:
        page.close()
        page.deleteLater()


def test_scan_waits_for_previous_result(tmp_path):
    app = QApplication.instance() or QApplication([])
    assert app is not None
    page = EntryPage(AppContext(SettingsManager(str(tmp_path / "settings.json"))))
    try:
        emitted: list[str] = []
        page.wms_scan_requested.connect(emitted.append)
        page.wms_scan_edit.setText("SCO-220-TEST0001")
        page._on_wms_scan_submit()
        page.mark_wms_scan_picked("SCO-220-TEST0001")
        page.wms_scan_edit.setText("SCO-220-TEST0002")
        page._on_wms_scan_submit()
        assert emitted == ["SCO-220-TEST0001"]
        assert page.wms_scan_edit.text() == "SCO-220-TEST0002"
        page._wms_wait_timer.stop()             # 模擬取件後逾時
        page._on_wms_scan_timeout()
        assert "未回傳結果" in page.wms_scan_status.text()
        page._on_wms_scan_submit()
        assert emitted[-1] == "SCO-220-TEST0002"
    finally:
        page.close()
        page.deleteLater()


def test_prefill_asks_before_overwriting_unsaved(tmp_path, monkeypatch):
    from src.services.local_bridge import LocalBridgeServer
    from src.ui.main_window import MainWindow
    app = QApplication.instance() or QApplication([])
    monkeypatch.setattr(LocalBridgeServer, "start", lambda self: True)   # 不占用正式埠
    win = MainWindow(AppContext(SettingsManager(str(tmp_path / "settings.json"))))
    asked: list[str] = []
    answers = [False, True]

    def confirm(doc_number):
        asked.append(doc_number)
        return answers.pop(0)

    monkeypatch.setattr(win, "_confirm_prefill_overwrite", confirm)
    try:
        def payload(no):
            return {"doc_number": f"SCO-220-TEST000{no}", "customer": f"測試客戶{no}",
                    "quantity": no * 100, "boxes": no, "error": ""}

        win.apply_external_prefill(payload(1))  # 空白表單直接帶入
        assert win.entry.doc_edit.text() == "SCO-220-TEST0001"
        assert asked == []
        win.apply_external_prefill(payload(2))
        win.apply_external_prefill(payload(3))
        assert asked == []                      # 先回應連線，之後才詢問
        app.processEvents()
        assert asked == ["SCO-220-TEST0002", "SCO-220-TEST0003"]
        assert win.entry.doc_edit.text() == "SCO-220-TEST0003"
        assert win.entry.customer_combo.currentText() == "測試客戶3"
    finally:
        win.entry.clear_form()
        win.close()
        win.deleteLater()
