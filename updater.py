from __future__ import annotations

import json
import os
import re
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen, urlretrieve


class UpdateError(RuntimeError):
    pass


@dataclass
class ReleaseInfo:
    version: str
    html_url: str
    body: str
    asset_name: str
    asset_download_url: str


def normalize_version(value: str) -> str:
    text = str(value or "").strip()
    if text.lower().startswith("v"):
        text = text[1:]
    return text


def version_key(value: str):
    text = normalize_version(value)
    parts = re.findall(r"\d+|[A-Za-z]+", text)
    key = []
    for part in parts:
        if part.isdigit():
            key.append((0, int(part)))
        else:
            key.append((1, part.lower()))
    return tuple(key)


def is_newer_version(current_version: str, latest_version: str) -> bool:
    return version_key(latest_version) > version_key(current_version)


def _pick_asset(assets: list[dict], asset_name_hint: str = "") -> dict:
    if not assets:
        raise UpdateError("GitHub Release 中没有可下载的安装包资产")

    hint = str(asset_name_hint or "").strip().lower()
    if hint:
        for asset in assets:
            if str(asset.get("name", "")).strip().lower() == hint:
                return asset

    for asset in assets:
        name = str(asset.get("name", "")).lower()
        if name.endswith(".exe"):
            return asset
    for asset in assets:
        name = str(asset.get("name", "")).lower()
        if name.endswith(".msi") or name.endswith(".zip"):
            return asset

    return assets[0]


def fetch_latest_release(repo: str, current_version: str = "", asset_name_hint: str = "") -> ReleaseInfo:
    repo = str(repo or "").strip().strip("/")
    if not repo or "/" not in repo:
        raise UpdateError("GitHub 仓库格式不正确，应为 owner/repo")

    api_url = f"https://api.github.com/repos/{repo}/releases/latest"
    req = Request(api_url, headers={"Accept": "application/vnd.github+json", "User-Agent": "SOPRunnerUpdater/1.0"})
    try:
        with urlopen(req, timeout=15) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
    except HTTPError as exc:
        raise UpdateError(f"检查更新失败，GitHub API 返回 HTTP {exc.code}") from exc
    except URLError as exc:
        raise UpdateError(f"检查更新失败，网络不可用：{exc}") from exc
    except Exception as exc:
        raise UpdateError(f"检查更新失败：{exc}") from exc

    latest_version = normalize_version(payload.get("tag_name") or payload.get("name") or "")
    if not latest_version:
        raise UpdateError("GitHub Release 缺少版本号(tag_name)")

    asset = _pick_asset(list(payload.get("assets") or []), asset_name_hint=asset_name_hint)
    return ReleaseInfo(
        version=latest_version,
        html_url=str(payload.get("html_url", "") or ""),
        body=str(payload.get("body", "") or ""),
        asset_name=str(asset.get("name", "") or ""),
        asset_download_url=str(asset.get("browser_download_url", "") or ""),
    )


def download_release_asset(release: ReleaseInfo, target_dir: str | Path) -> Path:
    if not release.asset_download_url:
        raise UpdateError("当前 Release 没有可下载的安装包链接")

    target_dir = Path(target_dir)
    target_dir.mkdir(parents=True, exist_ok=True)
    filename = release.asset_name or f"installer_{release.version}.exe"
    target_path = target_dir / filename
    try:
        urlretrieve(release.asset_download_url, target_path)
    except Exception as exc:
        raise UpdateError(f"下载安装包失败：{exc}") from exc

    if not target_path.exists() or target_path.stat().st_size <= 0:
        raise UpdateError("安装包下载失败：文件为空或不存在")
    return target_path


def launch_installer(installer_path: str | Path) -> None:
    installer_path = Path(installer_path)
    if not installer_path.exists():
        raise UpdateError(f"安装包不存在：{installer_path}")

    if sys.platform.startswith("win"):
        os.startfile(str(installer_path))
        return
    subprocess.Popen([str(installer_path)])
