"""
雲端更新服務（v1.15.0）
======================
透過 GitHub Releases 公開 API 檢查最新版本並下載可攜版更新：
  - 使用 Python 標準庫 urllib / zipfile / subprocess，不新增第三方套件，
    也不引入 threading / QThread 或 PySide6.QtNetwork。
  - 只接受 GitHub 官方 HTTPS 下載網域，並僅擷取執行檔本體（防 Zip Slip，
    絕不覆蓋使用者的 data/ 資料庫或 config/ 設定檔）。
  - Windows 執行中的 exe 無法覆蓋自身：先寫入 *.exe.new，再由暫存 PowerShell
    腳本等待原行程結束後替換並自動重啟。
"""
from __future__ import annotations

import json
import os
import subprocess
import tempfile
import urllib.error
import urllib.parse
import urllib.request
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from src.utils.logger import get_logger
from src.version import __version__

log = get_logger("updater")

GITHUB_OWNER = "wahaha232"
GITHUB_REPO = "OQCTOOL"
RELEASES_API_URL = f"https://api.github.com/repos/{GITHUB_OWNER}/{GITHUB_REPO}/releases/latest"
RELEASES_PAGE_URL = f"https://github.com/{GITHUB_OWNER}/{GITHUB_REPO}/releases"
TARGET_EXE_NAME = "OQC紀錄表登打小幫手.exe"

ALLOWED_DOWNLOAD_HOSTS = frozenset({
    "github.com",
    "objects.githubusercontent.com",
    "release-assets.githubusercontent.com",
})


class UpdateError(RuntimeError):
    """檢查或下載更新時的可預期錯誤。"""


class UpdateCancelled(RuntimeError):
    """使用者主動取消下載。"""


@dataclass(frozen=True)
class UpdateInfo:
    current_version: str
    latest_version: str
    has_update: bool
    release_url: str
    download_url: str
    asset_name: str
    asset_size: int
    notes: str
    message: str = ""


def parse_version_tuple(version_str: str) -> tuple[int, ...]:
    """將 'v1.15.0' 或 '1.14.2' 轉為可比較的整數 tuple；無法解析回傳 (0,)。"""
    cleaned = str(version_str or "").strip().lstrip("vV")
    parts: list[int] = []
    for token in cleaned.split("."):
        digits = ""
        for ch in token:
            if ch.isdigit():
                digits += ch
            else:
                break
        if not digits:
            break
        parts.append(int(digits))
    return tuple(parts) if parts else (0,)


def is_newer_version(latest: str, current: str) -> bool:
    a = parse_version_tuple(latest)
    b = parse_version_tuple(current)
    max_len = max(len(a), len(b))
    a_pad = a + (0,) * (max_len - len(a))
    b_pad = b + (0,) * (max_len - len(b))
    return a_pad > b_pad


def validate_download_url(url: str) -> str:
    """只允許 GitHub 官方 HTTPS 下載來源。"""
    parsed = urllib.parse.urlparse(str(url or "").strip())
    host = (parsed.hostname or "").lower()
    if parsed.scheme != "https" or host not in ALLOWED_DOWNLOAD_HOSTS:
        raise UpdateError(f"不信任的下載來源：{url}")
    return url


def _pick_portable_asset(assets: list[dict]) -> dict | None:
    zips = [a for a in assets if str(a.get("name", "")).lower().endswith(".zip")]
    for a in zips:
        if "portable" in str(a.get("name", "")).lower():
            return a
    if zips:
        return zips[0]
    for a in assets:
        if str(a.get("name", "")).lower().endswith(".exe"):
            return a
    return None


def check_latest_release(
    current_version: str = __version__,
    timeout: float = 8.0,
) -> UpdateInfo:
    """向 GitHub Releases API 查詢最新版本資訊。"""
    req = urllib.request.Request(
        RELEASES_API_URL,
        headers={
            "Accept": "application/vnd.github+json",
            "User-Agent": f"OQCTOOL/{current_version}",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:  # nosemgrep: python.lang.security.audit.dynamic-urllib-use-detected.dynamic-urllib-use-detected
            data = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            return UpdateInfo(
                current_version=current_version,
                latest_version=current_version,
                has_update=False,
                release_url=RELEASES_PAGE_URL,
                download_url="",
                asset_name="",
                asset_size=0,
                notes="",
                message="雲端目前尚未發布任何正式 Release 版本。",
            )
        raise UpdateError(f"GitHub API 回應錯誤（HTTP {exc.code}）") from exc
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        raise UpdateError(f"無法連線至 GitHub（請確認網路狀態）：{exc}") from exc
    except (UnicodeDecodeError, json.JSONDecodeError) as exc:
        raise UpdateError("無法解析 GitHub 版本資訊") from exc

    tag = str(data.get("tag_name") or "").strip()
    latest = tag.lstrip("vV") or current_version
    release_url = str(data.get("html_url") or RELEASES_PAGE_URL).strip()
    notes = str(data.get("body") or "").strip()
    asset = _pick_portable_asset(data.get("assets") or [])
    download_url = str(asset.get("browser_download_url") or "").strip() if asset else ""
    if download_url:
        validate_download_url(download_url)

    return UpdateInfo(
        current_version=current_version,
        latest_version=latest,
        has_update=is_newer_version(latest, current_version),
        release_url=release_url,
        download_url=download_url,
        asset_name=str(asset.get("name") or "") if asset else "",
        asset_size=int(asset.get("size") or 0) if asset else 0,
        notes=notes,
    )


def extract_exe_from_zip(zip_path: Path, dest_exe_path: Path) -> Path:
    """只從可攜版壓縮檔擷取主執行檔（防 Zip Slip，絕不覆蓋 data/config）。"""
    partial = dest_exe_path.with_name(dest_exe_path.name + ".partial")
    try:
        with zipfile.ZipFile(zip_path, "r") as zf:
            member = None
            for info in zf.infolist():
                if info.is_dir():
                    continue
                base = Path(info.filename.replace("\\", "/")).name
                if base == TARGET_EXE_NAME:
                    member = info
                    break
            if member is None:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    base = Path(info.filename.replace("\\", "/")).name
                    if base.lower().endswith(".exe"):
                        member = info
                        break
            if member is None:
                raise UpdateError(f"更新檔內找不到執行檔（{TARGET_EXE_NAME}）")
            with zf.open(member, "r") as src, open(partial, "wb") as dst:
                while True:
                    buf = src.read(65536)
                    if not buf:
                        break
                    dst.write(buf)
        os.replace(partial, dest_exe_path)
        return dest_exe_path
    except zipfile.BadZipFile as exc:
        raise UpdateError("下載的更新壓縮檔已損毀") from exc
    finally:
        if partial.exists():
            try:
                partial.unlink()
            except OSError:
                pass


def download_update_to_staging(
    download_url: str,
    target_exe: Path,
    *,
    asset_name: str = "",
    on_progress: Callable[[int, int], bool] | None = None,
    timeout: float = 30.0,
) -> Path:
    """下載更新檔並準備好 <target_exe>.new，回傳 staging 路徑。"""
    validate_download_url(download_url)
    staging_exe = target_exe.with_name(target_exe.name + ".new")
    is_zip = (asset_name or download_url).lower().endswith(".zip")

    fd, tmp_name = tempfile.mkstemp(prefix="oqctool_dl_", suffix=".zip" if is_zip else ".exe")
    os.close(fd)
    tmp_path = Path(tmp_name)

    req = urllib.request.Request(
        download_url,
        headers={"User-Agent": f"OQCTOOL/{__version__}"},
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp, open(tmp_path, "wb") as out:  # nosemgrep: python.lang.security.audit.dynamic-urllib-use-detected.dynamic-urllib-use-detected
            final_url = resp.geturl()
            validate_download_url(final_url)
            total = int(resp.headers.get("Content-Length") or 0)
            downloaded = 0
            while True:
                chunk = resp.read(65536)
                if not chunk:
                    break
                out.write(chunk)
                downloaded += len(chunk)
                if on_progress is not None and not on_progress(downloaded, total):
                    raise UpdateCancelled("使用者已取消下載")

        if is_zip:
            return extract_exe_from_zip(tmp_path, staging_exe)
        os.replace(tmp_path, staging_exe)
        return staging_exe
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        raise UpdateError(f"下載更新檔失敗：{exc}") from exc
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass


def launch_replace_and_restart(
    current_exe: Path,
    new_exe: Path,
    pid: int | None = None,
) -> Path:
    """啟動背景 PowerShell 腳本：等待原程式結束 → 替換 exe → 重啟新版。"""
    proc_id = int(pid if pid is not None else os.getpid())
    script_path = Path(tempfile.gettempdir()) / f"oqctool_update_{proc_id}.ps1"

    def _ps_quote(s: str) -> str:
        return "'" + s.replace("'", "''") + "'"

    ps_script = "\n".join([
        # 不沿用舊版 PyInstaller 的執行環境，否則新版會去找已刪除的暫存資料夾而啟動失敗
        "$env:PYINSTALLER_RESET_ENVIRONMENT = '1'",
        f"$targetPid = {proc_id}",
        f"$oldExe = {_ps_quote(str(current_exe.resolve()))}",
        f"$newExe = {_ps_quote(str(new_exe.resolve()))}",
        "for ($i = 0; $i -lt 30; $i++) {",
        "    if (-not (Get-Process -Id $targetPid -ErrorAction SilentlyContinue)) { break }",
        "    Start-Sleep -Milliseconds 500",
        "}",
        "$replaced = $false",
        "for ($j = 0; $j -lt 20; $j++) {",
        "    try {",
        "        Move-Item -LiteralPath $newExe -Destination $oldExe -Force -ErrorAction Stop",
        "        $replaced = $true",
        "        break",
        "    } catch {",
        "        Start-Sleep -Milliseconds 500",
        "    }",
        "}",
        "if (-not $replaced) {",
        "    (New-Object -ComObject WScript.Shell).Popup("
        "'更新未完成：程式檔案仍被占用，將開啟原版本。請稍後再試一次。', 30, 'OQCTOOL 更新', 48) | Out-Null",
        "}",
        "if (Test-Path -LiteralPath $oldExe) {",
        "    Start-Process -FilePath $oldExe",
        "}",
        "Remove-Item -LiteralPath $MyInvocation.MyCommand.Path -Force -ErrorAction SilentlyContinue",
        "",
    ])
    script_path.write_text(ps_script, encoding="utf-8-sig")

    creationflags = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    subprocess.Popen(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-WindowStyle",
            "Hidden",
            "-File",
            str(script_path),
        ],
        creationflags=creationflags,
        close_fds=True,
    )
    log.info("已啟動更新替換腳本: %s", script_path)
    return script_path
