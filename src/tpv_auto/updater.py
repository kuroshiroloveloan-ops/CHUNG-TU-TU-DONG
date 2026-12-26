from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path
import re
import uuid
import httpx

DEFAULT_GITHUB_REPO = "kuroshiroloveloan-ops/CHUNG-TU-TU-DONG"
UPDATER_CONFIG_FILENAME = "updater_config.json"
_SHA256_RE = re.compile(r"\b([A-Fa-f0-9]{64})\b")


class UpdaterError(RuntimeError):
    """Raised when checking, downloading, verifying, or applying an update fails."""

    def __init__(
        self,
        message: str,
        *,
        status_code: int = 502,
        error_code: str = "UPDATER_ERROR",
    ) -> None:
        super().__init__(message)
        self.status_code = status_code
        self.error_code = error_code


def parse_version_tuple(raw: str | None) -> tuple[int, int, int, int] | None:
    if not raw:
        return None
    cleaned = raw.strip()
    if cleaned[:1].lower() == "v":
        cleaned = cleaned[1:].strip()
    cleaned = cleaned.split("-", 1)[0].split("+", 1)[0].strip()
    parts = cleaned.split(".")
    if not (2 <= len(parts) <= 4):
        return None
    nums = [0, 0, 0, 0]
    for idx, token in enumerate(parts):
        if not token.isdigit():
            return None
        nums[idx] = int(token)
    return (nums[0], nums[1], nums[2], nums[3])


def format_short_version(raw: str | None) -> str:
    parsed = parse_version_tuple(raw)
    if parsed is None:
        return (raw or "1.0.0").strip().lstrip("vV") or "1.0.0"
    major, minor, build, rev = parsed
    if rev > 0:
        return f"{major}.{minor}.{build}.{rev}"
    return f"{major}.{minor}.{build}"


def is_newer_version(current_version: str, remote_tag: str) -> bool:
    cur = parse_version_tuple(current_version)
    rem = parse_version_tuple(remote_tag)
    if cur is None or rem is None:
        return False
    return rem > cur


def load_updater_config(app_data_dir: Path) -> dict:
    cfg_path = app_data_dir / UPDATER_CONFIG_FILENAME
    if not cfg_path.is_file():
        return {"github_repo": DEFAULT_GITHUB_REPO, "github_token": ""}
    try:
        raw = json.loads(cfg_path.read_text(encoding="utf-8"))
        return {
            "github_repo": str(raw.get("github_repo") or DEFAULT_GITHUB_REPO).strip(),
            "github_token": str(raw.get("github_token") or "").strip(),
        }
    except Exception:
        return {"github_repo": DEFAULT_GITHUB_REPO, "github_token": ""}


def save_updater_token(app_data_dir: Path, github_token: str) -> dict:
    app_data_dir.mkdir(parents=True, exist_ok=True)
    cfg = load_updater_config(app_data_dir)
    cfg["github_token"] = (github_token or "").strip()
    cfg_path = app_data_dir / UPDATER_CONFIG_FILENAME
    cfg_path.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    return {"ok": True, "has_token": bool(cfg["github_token"])}


def parse_github_release_payload(payload: dict) -> dict:
    if not isinstance(payload, dict) or not payload.get("tag_name"):
        raise UpdaterError("Không đọc được thông tin phiên bản từ GitHub Releases.")

    tag_name = str(payload.get("tag_name") or "").strip()
    release_title = str(payload.get("name") or tag_name).strip()
    html_url = str(payload.get("html_url") or "").strip()
    published_at = str(payload.get("published_at") or "").strip()
    body = str(payload.get("body") or "")

    assets = payload.get("assets") or []
    chosen_asset: dict | None = None
    for asset in assets:
        if not isinstance(asset, dict):
            continue
        aname = str(asset.get("name") or "")
        if aname.lower() == "customshub-tpv.exe":
            chosen_asset = asset
            break
    if chosen_asset is None:
        for asset in assets:
            if isinstance(asset, dict) and str(asset.get("name") or "").lower().endswith(".exe"):
                chosen_asset = asset
                break

    if chosen_asset is None:
        raise UpdaterError(
            f"Bản phát hành {tag_name} đang được GitHub đóng gói hoặc chưa đính kèm file .exe. Vui lòng thử lại sau ít phút."
        )

    asset_name = str(chosen_asset.get("name") or "CustomsHub-TPV.exe")
    expected_sha: str | None = None
    for line in body.splitlines():
        if asset_name.lower() in line.lower() or "sha-256" in line.lower():
            m = _SHA256_RE.search(line)
            if m:
                expected_sha = m.group(1).lower()
                break
    if expected_sha is None:
        m_any = _SHA256_RE.search(body)
        if m_any:
            expected_sha = m_any.group(1).lower()

    return {
        "tag_name": tag_name,
        "release_title": release_title,
        "html_url": html_url,
        "published_at": published_at,
        "body": body,
        "asset_name": asset_name,
        "asset_size": int(chosen_asset.get("size") or 0),
        "download_url": str(chosen_asset.get("browser_download_url") or "").strip(),
        "api_asset_url": str(chosen_asset.get("url") or "").strip(),
        "expected_sha256": expected_sha,
    }


def fetch_latest_github_release(
    repo_slug: str | None = None,
    github_token: str | None = None,
) -> dict:
    slug = (repo_slug or DEFAULT_GITHUB_REPO).strip()
    api_url = f"https://api.github.com/repos/{slug}/releases/latest"
    headers = {
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "CustomsHub-TPV-Updater",
    }
    token = (github_token or "").strip()
    if token:
        headers["Authorization"] = f"Bearer {token}"

    try:
        with httpx.Client(follow_redirects=True, timeout=15.0) as client:
            resp = client.get(api_url, headers=headers)
    except httpx.HTTPError as exc:
        raise UpdaterError(
            f"Không thể kết nối tới GitHub Releases ({exc}). Vui lòng kiểm tra mạng Internet.",
            status_code=502,
            error_code="NETWORK_ERROR",
        ) from exc

    if resp.status_code in (401, 403, 404):
        hint = (
            "Kho GitHub có thể đã chuyển sang chế độ Riêng tư (Private) hoặc Token không hợp lệ. "
            "Hãy mở mục 'Cài đặt Token (khi kho Private)' bên dưới để nhập GitHub Read-only Token."
        )
        raise UpdaterError(
            f"Không truy cập được bản phát hành mới nhất (HTTP {resp.status_code}). {hint}",
            status_code=resp.status_code,
            error_code="AUTH_OR_NOT_FOUND",
        )
    if resp.status_code != 200:
        raise UpdaterError(
            f"GitHub Releases trả về mã lỗi HTTP {resp.status_code}.",
            status_code=502,
            error_code="GITHUB_HTTP_ERROR",
        )

    return parse_github_release_payload(resp.json())


def verify_downloaded_pe_bytes(
    data: bytes,
    *,
    min_bytes: int = 1_000_000,
    expected_sha256: str | None = None,
) -> str:
    if not data or len(data) < 2 or data[:2] != b"MZ":
        raise UpdaterError(
            "File tải về không đúng định dạng thực thi Windows PE (.exe).",
            status_code=502,
            error_code="INVALID_PE_HEADER",
        )
    if len(data) < min_bytes:
        raise UpdaterError(
            f"Kích thước file tải về quá nhỏ ({len(data)} bytes), có thể bị gián đoạn mạng.",
            status_code=502,
            error_code="TRUNCATED_DOWNLOAD",
        )
    actual_sha = hashlib.sha256(data).hexdigest().lower()
    if expected_sha256 and actual_sha != expected_sha256.strip().lower():
        raise UpdaterError(
            f"Mã kiểm tra toàn vẹn SHA-256 không khớp (nhận {actual_sha[:12]}..., kỳ vọng {expected_sha256[:12]}...).",
            status_code=502,
            error_code="SHA256_MISMATCH",
        )
    return actual_sha


def download_verified_release_exe(
    release_info: dict,
    dst_dir: Path,
    *,
    github_token: str | None = None,
    min_bytes: int = 1_000_000,
) -> Path:
    dst_dir.mkdir(parents=True, exist_ok=True)
    token = (github_token or "").strip()
    api_asset_url = str(release_info.get("api_asset_url") or "").strip()
    direct_url = str(release_info.get("download_url") or "").strip()

    headers = {"User-Agent": "CustomsHub-TPV-Updater"}
    if token and api_asset_url:
        target_url = api_asset_url
        headers["Accept"] = "application/octet-stream"
        headers["Authorization"] = f"Bearer {token}"
        headers["X-GitHub-Api-Version"] = "2022-11-28"
    else:
        target_url = direct_url or api_asset_url
        if token:
            headers["Authorization"] = f"Bearer {token}"

    if not target_url:
        raise UpdaterError("Không tìm thấy đường dẫn tải file .exe trên GitHub Releases.")

    staged_path = dst_dir / f".update_{uuid.uuid4().hex[:8]}.exe.download"
    try:
        with httpx.Client(follow_redirects=True, timeout=120.0) as client:
            resp = client.get(target_url, headers=headers)
            if resp.status_code != 200:
                raise UpdaterError(
                    f"Tải bản cập nhật thất bại (HTTP {resp.status_code}).",
                    status_code=502,
                    error_code="DOWNLOAD_HTTP_ERROR",
                )
            payload = resp.content
        verify_downloaded_pe_bytes(
            payload,
            min_bytes=min_bytes,
            expected_sha256=release_info.get("expected_sha256"),
        )
        staged_path.write_bytes(payload)
        return staged_path
    except Exception:
        staged_path.unlink(missing_ok=True)
        raise


def atomic_swap_running_executable(current_exe: Path, staged_exe: Path) -> Path:
    """Atomically swap a running Windows executable by renaming current -> .old, then staged -> current."""
    current_exe = current_exe.resolve()
    staged_exe = staged_exe.resolve()
    if not current_exe.is_file():
        raise UpdaterError(f"Không tìm thấy file thực thi hiện tại: {current_exe}")
    if not staged_exe.is_file():
        raise UpdaterError(f"Không tìm thấy file cập nhật đã tải: {staged_exe}")

    backup_exe = current_exe.with_name(f"{current_exe.name}.old")
    if backup_exe.exists():
        try:
            backup_exe.unlink()
        except OSError:
            backup_exe = current_exe.with_name(f"{current_exe.name}.old.{uuid.uuid4().hex[:6]}")

    os.replace(current_exe, backup_exe)
    try:
        os.replace(staged_exe, current_exe)
    except Exception as exc:
        if not current_exe.exists() and backup_exe.exists():
            os.replace(backup_exe, current_exe)
        raise UpdaterError(f"Không thể ghi bản cập nhật mới: {exc}") from exc
    return backup_exe


def cleanup_stale_old_executables(current_exe: Path) -> None:
    exe_dir = current_exe.resolve().parent
    if not exe_dir.is_dir():
        return
    prefix_old = f"{current_exe.name}.old"
    for candidate in exe_dir.iterdir():
        if not candidate.is_file():
            continue
        if candidate.name == prefix_old or candidate.name.startswith(f"{prefix_old}."):
            try:
                candidate.unlink()
            except OSError:
                pass
        elif candidate.name.startswith(".update_") and candidate.name.endswith(".exe.download"):
            try:
                candidate.unlink()
            except OSError:
                pass
