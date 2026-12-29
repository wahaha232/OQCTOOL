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
        }]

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
    finally:
        page.close()
        page.deleteLater()


def test_parse_http_request_handles_empty():
    assert parse_http_request(b"") == ("", "", {}, b"")
