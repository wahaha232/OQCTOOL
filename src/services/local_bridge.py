"""
本機橋接接收端點（v1.13.0）
============================
只監聽 127.0.0.1（本機 loopback），讓 Chrome 擴充功能在 WMS 掃條碼後，
將出通單號、客戶名稱、數量與箱數直接帶入「快速登打」表單。

設計原則：
  - 使用標準庫非阻塞 socket + QTimer，不引入 threading / QThread，也不依賴
    已自 PyInstaller spec 排除的 PySide6.QtNetwork。
  - 只接受來自內網 WMS 或本機的請求，並回應 Chrome Private Network Access 標頭。
  - 埠號被佔用或啟動失敗時僅記錄 warning，不影響主程式正常啟動。
"""
from __future__ import annotations

import json
import socket
import time
from typing import Callable

from PySide6.QtCore import QObject, QTimer

from src.utils.logger import get_logger

log = get_logger("local_bridge")

DEFAULT_HOST = "127.0.0.1"
DEFAULT_PORT = 47821
POLL_INTERVAL_MS = 150
MAX_REQUEST_BYTES = 16 * 1024

ALLOWED_ORIGINS = frozenset({
    "http://192.168.25.245",
    "http://127.0.0.1",
    "http://localhost",
})


def _cors_headers(origin: str) -> list[str]:
    allow = origin if origin in ALLOWED_ORIGINS else "http://192.168.25.245"
    return [
        f"Access-Control-Allow-Origin: {allow}",
        "Access-Control-Allow-Methods: GET, POST, OPTIONS",
        "Access-Control-Allow-Headers: Content-Type",
        "Access-Control-Allow-Private-Network: true",
        "Vary: Origin",
    ]


def _build_http_response(status: str, body: dict | None, origin: str = "") -> bytes:
    headers = [f"HTTP/1.1 {status}", *_cors_headers(origin), "Connection: close"]
    if body is None:
        raw = b""
    else:
        raw = json.dumps(body, ensure_ascii=False).encode("utf-8")
        headers.append("Content-Type: application/json; charset=utf-8")
    headers.append(f"Content-Length: {len(raw)}")
    return ("\r\n".join(headers) + "\r\n\r\n").encode("ascii") + raw


def parse_http_request(raw: bytes) -> tuple[str, str, dict[str, str], bytes]:
    """解析最小 HTTP/1.1 請求；回傳 (method, path, lower_headers, body)。"""
    head_bytes, _, body = raw.partition(b"\r\n\r\n")
    lines = head_bytes.decode("iso-8859-1", errors="replace").split("\r\n")
    if not lines or not lines[0].strip():
        return "", "", {}, b""
    parts = lines[0].split()
    method = parts[0].upper() if len(parts) >= 1 else ""
    path = parts[1].split("?", 1)[0] if len(parts) >= 2 else ""
    headers: dict[str, str] = {}
    for line in lines[1:]:
        if ":" in line:
            k, v = line.split(":", 1)
            headers[k.strip().lower()] = v.strip()
    return method, path, headers, body


def sanitize_prefill_payload(data: object) -> dict | None:
    """正規化外部送入的預填資料；非 dict 或無有效欄位時回傳 None。"""
    if not isinstance(data, dict):
        return None
    doc_number = str(data.get("doc_number") or "").strip()
    customer = str(data.get("customer") or "").strip()
    error = str(data.get("error") or "").strip()
    try:
        quantity = max(0, int(float(data.get("quantity") or 0)))
    except (TypeError, ValueError):
        quantity = 0
    try:
        boxes = max(0, int(float(data.get("boxes") or 0)))
    except (TypeError, ValueError):
        boxes = 0
    if not (doc_number or customer or quantity or boxes or error):
        return None
    return {
        "doc_number": doc_number,
        "customer": customer,
        "quantity": quantity,
        "boxes": boxes,
        "error": error,
    }


SCAN_TTL_SECONDS = 30.0


class LocalBridgeServer(QObject):
    """跑在 Qt 主事件迴圈上的本機 HTTP 接收端點。"""

    def __init__(
        self,
        on_prefill: Callable[[dict], None],
        on_scan_picked: Callable[[str], None] | None = None,
        host: str = DEFAULT_HOST,
        port: int = DEFAULT_PORT,
        parent: QObject | None = None,
    ):
        super().__init__(parent)
        self._on_prefill = on_prefill
        self._on_scan_picked = on_scan_picked
        self._host = host
        self._port = port
        self._sock: socket.socket | None = None
        self._pending_scan: dict | None = None
        self._scan_seq = 0
        self._timer = QTimer(self)
        self._timer.setInterval(POLL_INTERVAL_MS)
        self._timer.timeout.connect(self._poll)

    def queue_scan(self, barcode: str) -> int:
        """排入一筆待由背景 Chrome 執行的 WMS 條碼查詢，回傳序號。"""
        code = str(barcode or "").strip().upper()
        if not code:
            return 0
        self._scan_seq += 1
        self._pending_scan = {
            "id": self._scan_seq,
            "barcode": code,
            "queued_at": time.monotonic(),
        }
        return self._scan_seq

    def pop_next_scan(self) -> dict | None:
        """取出並清空待查條碼（逾時則自動丟棄）。"""
        item = self._pending_scan
        if item is None:
            return None
        self._pending_scan = None
        if time.monotonic() - item["queued_at"] > SCAN_TTL_SECONDS:
            return None
        return {"id": item["id"], "barcode": item["barcode"]}

    @property
    def port(self) -> int:
        if self._sock is not None:
            return self._sock.getsockname()[1]
        return self._port

    def start(self) -> bool:
        if self._sock is not None:
            return True
        sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        try:
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            sock.bind((self._host, self._port))
            sock.listen(5)
            sock.setblocking(False)
        except OSError as exc:
            sock.close()
            log.warning("本機橋接端點啟動失敗 (%s:%s): %s", self._host, self._port, exc)
            return False
        self._sock = sock
        self._timer.start()
        log.info("本機橋接端點已啟動: http://%s:%s", self._host, self.port)
        return True

    def stop(self) -> None:
        self._timer.stop()
        if self._sock is not None:
            try:
                self._sock.close()
            except OSError:
                pass
            self._sock = None

    def _poll(self) -> None:
        if self._sock is None:
            return
        for _ in range(8):
            try:
                conn, _addr = self._sock.accept()
            except BlockingIOError:
                break
            except OSError:
                break
            self._handle_connection(conn)

    def _handle_connection(self, conn: socket.socket) -> None:
        try:
            conn.settimeout(0.5)
            chunks: list[bytes] = []
            total = 0
            header_done = False
            content_len = 0
            body_received = 0
            while total < MAX_REQUEST_BYTES:
                try:
                    chunk = conn.recv(4096)
                except socket.timeout:
                    break
                if not chunk:
                    break
                chunks.append(chunk)
                total += len(chunk)
                if not header_done:
                    joined = b"".join(chunks)
                    idx = joined.find(b"\r\n\r\n")
                    if idx != -1:
                        header_done = True
                        _, _, hdrs, body_part = parse_http_request(joined)
                        try:
                            content_len = max(0, int(hdrs.get("content-length", "0")))
                        except ValueError:
                            content_len = 0
                        body_received = len(body_part)
                        if body_received >= content_len:
                            break
                else:
                    body_received += len(chunk)
                    if body_received >= content_len:
                        break

            raw = b"".join(chunks)
            response = self._dispatch(raw)
            conn.sendall(response)
        except OSError as exc:
            log.debug("本機橋接連線異常: %s", exc)
        finally:
            try:
                conn.close()
            except OSError:
                pass

    def _dispatch(self, raw: bytes) -> bytes:
        method, path, headers, body = parse_http_request(raw)
        origin = headers.get("origin", "")
        if origin and origin not in ALLOWED_ORIGINS:
            return _build_http_response("403 Forbidden", {"ok": False, "error": "forbidden origin"}, origin)

        if method == "OPTIONS":
            return _build_http_response("204 No Content", None, origin)

        if method == "GET" and path == "/health":
            return _build_http_response("200 OK", {"ok": True, "app": "OQCTOOL"}, origin)

        if method == "GET" and path == "/next-scan":
            scan = self.pop_next_scan()
            if scan is not None and self._on_scan_picked is not None:
                try:
                    self._on_scan_picked(scan["barcode"])
                except Exception as exc:              # noqa: BLE001
                    log.debug("on_scan_picked 回呼異常: %s", exc)
            return _build_http_response("200 OK", {"ok": True, "scan": scan}, origin)

        if method == "POST" and path == "/prefill":
            try:
                decoded = json.loads(body.decode("utf-8"))
            except (UnicodeDecodeError, json.JSONDecodeError):
                return _build_http_response("400 Bad Request", {"ok": False, "error": "invalid json"}, origin)

            payload = sanitize_prefill_payload(decoded)
            if payload is None:
                return _build_http_response("400 Bad Request", {"ok": False, "error": "empty payload"}, origin)

            try:
                self._on_prefill(payload)
            except Exception as exc:                  # noqa: BLE001
                log.error("套用外部預填資料失敗: %s", exc, exc_info=True)
                return _build_http_response("500 Internal Server Error", {"ok": False, "error": "apply failed"}, origin)
            return _build_http_response("200 OK", {"ok": True}, origin)

        return _build_http_response("404 Not Found", {"ok": False, "error": "not found"}, origin)
