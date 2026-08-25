"""
SharePoint tutorial sync
------------------------
Pulls tutorial content from SharePoint via sharing links (no Azure setup) or,
optionally, Microsoft Graph with an Azure AD app for org-only links.
"""

from __future__ import annotations

import base64
import hashlib
import json
import os
import re
import shutil
import subprocess
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Protocol
from urllib.parse import urlparse

import requests

APP_DIR = Path(__file__).parent
DATA_DIR = APP_DIR / "data"
ASSETS_DIR = APP_DIR / "assets"
SYNC_DIR = APP_DIR / ".sharepoint_sync"
MANIFEST_PATH = SYNC_DIR / "manifest.json"
TOOLS_CONFIG_PATH = APP_DIR / "sharepoint_tools.json"

GRAPH_ROOT = "https://graph.microsoft.com/v1.0"
ONEDRIVE_ROOT = "https://api.onedrive.com/v1.0"
PRESENTATION_SUFFIXES = {".ppt", ".pptx", ".ppsx"}
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".gif"}
METADATA_FILENAMES = ("tutorial.json", "metadata.json")
SHARE_LINK_MARKERS = ("/:", "1drv.ms", "sharepoint.com", "onedrive.live.com")


class SharePointConfigError(Exception):
    """Raised when SharePoint sync is misconfigured."""


class SharePointSyncError(Exception):
    """Raised when a SharePoint sync operation fails."""


def azure_auth_configured() -> bool:
    required = ("AZURE_TENANT_ID", "AZURE_CLIENT_ID", "AZURE_CLIENT_SECRET")
    return all(os.getenv(key) for key in required)


def sharepoint_enabled() -> bool:
    return TOOLS_CONFIG_PATH.exists()


def load_tools_config() -> dict[str, Any]:
    if not TOOLS_CONFIG_PATH.exists():
        return {"auth_mode": "link", "tools": []}
    with open(TOOLS_CONFIG_PATH, "r", encoding="utf-8") as f:
        payload = json.load(f)
    if isinstance(payload, list):
        return {"auth_mode": "link", "tools": payload}
    tools = payload.get("tools", [])
    if not isinstance(tools, list):
        raise SharePointConfigError("sharepoint_tools.json must contain a 'tools' list.")
    auth_mode = payload.get("auth_mode", "azure" if azure_auth_configured() else "link")
    return {"auth_mode": auth_mode, "tools": tools}


def load_tools_list() -> list[dict[str, Any]]:
    return load_tools_config()["tools"]


def resolve_auth_mode(tool_cfg: dict[str, Any]) -> str:
    tool_auth = tool_cfg.get("auth")
    if tool_auth:
        return tool_auth
    return load_tools_config()["auth_mode"]


def load_manifest() -> dict[str, Any]:
    if not MANIFEST_PATH.exists():
        return {"tools": {}}
    with open(MANIFEST_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def save_manifest(manifest: dict[str, Any]) -> None:
    SYNC_DIR.mkdir(parents=True, exist_ok=True)
    with open(MANIFEST_PATH, "w", encoding="utf-8") as f:
        json.dump(manifest, f, indent=2)


def _utc_now_iso() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat()


def _encode_share_url(url: str) -> str:
    encoded = base64.urlsafe_b64encode(url.encode("utf-8")).decode("ascii").rstrip("=")
    return f"u!{encoded}"


def _looks_like_share_link(url: str) -> bool:
    lowered = url.lower()
    return any(marker in lowered for marker in SHARE_LINK_MARKERS)


def _http_resource_signature(url: str) -> str:
    response = requests.head(url, allow_redirects=True, timeout=60)
    if response.status_code >= 400:
        response = requests.get(url, stream=True, timeout=60)
        response.raise_for_status()
        response.close()
        return hashlib.sha256(url.encode()).hexdigest()
    etag = response.headers.get("ETag", "")
    modified = response.headers.get("Last-Modified", "")
    length = response.headers.get("Content-Length", "")
    return f"{etag}|{modified}|{length}"


class ShareAccessClient(Protocol):
    def get_drive_item_by_url(self, url: str) -> dict[str, Any]:
        ...

    def list_children(self, item: dict[str, Any], source_url: str) -> list[dict[str, Any]]:
        ...

    def download_item(self, item: dict[str, Any], destination: Path, source_url: str) -> None:
        ...


class LinkShareClient:
    """Uses public/anyone SharePoint sharing links — no Azure credentials."""

    def _request(self, url: str) -> requests.Response:
        response = requests.get(url, timeout=60)
        if response.status_code >= 400:
            raise SharePointSyncError(
                f"Could not access SharePoint link ({response.status_code}). "
                "Make sure the link is shared as 'Anyone with the link can view', "
                "or switch auth_mode to 'azure' for org-only links."
            )
        return response

    def get_drive_item_by_url(self, url: str) -> dict[str, Any]:
        share_id = _encode_share_url(url.strip())
        for root in (GRAPH_ROOT, ONEDRIVE_ROOT):
            endpoint = f"{root}/shares/{share_id}/driveItem"
            response = requests.get(endpoint, timeout=60)
            if response.status_code < 400:
                item = response.json()
                item["_share_id"] = share_id
                item["_source_url"] = url.strip()
                return item
        raise SharePointSyncError(
            "Could not open the SharePoint link without sign-in. "
            "Re-share the folder/file as 'Anyone with the link can view', "
            "or ask IT to enable Azure sync for internal-only links."
        )

    def list_children(self, item: dict[str, Any], source_url: str) -> list[dict[str, Any]]:
        share_id = item.get("_share_id") or _encode_share_url(source_url.strip())
        endpoint = f"{GRAPH_ROOT}/shares/{share_id}/driveItem/children"
        items: list[dict[str, Any]] = []
        while endpoint:
            response = self._request(endpoint)
            payload = response.json()
            items.extend(payload.get("value", []))
            endpoint = payload.get("@odata.nextLink")
        return items

    def download_item(self, item: dict[str, Any], destination: Path, source_url: str) -> None:
        destination.parent.mkdir(parents=True, exist_ok=True)
        download_url = item.get("@microsoft.graph.downloadUrl")
        if not download_url:
            share_id = item.get("_share_id") or _encode_share_url(source_url.strip())
            download_url = f"{GRAPH_ROOT}/shares/{share_id}/driveItem/content"
        response = requests.get(download_url, timeout=300, stream=True)
        if response.status_code >= 400:
            raise SharePointSyncError(
                f"Could not download SharePoint file ({response.status_code}): {response.text[:300]}"
            )
        with open(destination, "wb") as handle:
            for chunk in response.iter_content(chunk_size=1024 * 1024):
                if chunk:
                    handle.write(chunk)


class AuthenticatedGraphClient:
    """Uses Azure AD app credentials for org-only SharePoint links."""

    def __init__(self) -> None:
        import msal

        tenant_id = os.environ["AZURE_TENANT_ID"]
        client_id = os.environ["AZURE_CLIENT_ID"]
        client_secret = os.environ["AZURE_CLIENT_SECRET"]
        authority = f"https://login.microsoftonline.com/{tenant_id}"
        self._app = msal.ConfidentialClientApplication(
            client_id,
            authority=authority,
            client_credential=client_secret,
        )
        self._token: str | None = None

    def _get_token(self) -> str:
        if self._token:
            return self._token
        result = self._app.acquire_token_for_client(
            scopes=["https://graph.microsoft.com/.default"]
        )
        if "access_token" not in result:
            message = result.get("error_description") or result.get("error") or "Unknown auth error"
            raise SharePointSyncError(f"Could not authenticate with Microsoft Graph: {message}")
        self._token = result["access_token"]
        return self._token

    def _headers(self) -> dict[str, str]:
        return {"Authorization": f"Bearer {self._get_token()}"}

    def get_drive_item_by_url(self, url: str) -> dict[str, Any]:
        share_id = _encode_share_url(url.strip())
        response = requests.get(
            f"{GRAPH_ROOT}/shares/{share_id}/driveItem",
            headers=self._headers(),
            timeout=60,
        )
        if response.status_code >= 400:
            raise SharePointSyncError(
                f"Could not resolve SharePoint link ({response.status_code}): {response.text[:300]}"
            )
        item = response.json()
        item["_source_url"] = url.strip()
        return item

    def list_children(self, item: dict[str, Any], source_url: str) -> list[dict[str, Any]]:
        del source_url
        drive_id = item["parentReference"]["driveId"]
        item_id = item["id"]
        items: list[dict[str, Any]] = []
        url = f"{GRAPH_ROOT}/drives/{drive_id}/items/{item_id}/children"
        while url:
            response = requests.get(url, headers=self._headers(), timeout=60)
            if response.status_code >= 400:
                raise SharePointSyncError(
                    f"Could not list SharePoint folder ({response.status_code}): {response.text[:300]}"
                )
            payload = response.json()
            items.extend(payload.get("value", []))
            url = payload.get("@odata.nextLink")
        return items

    def download_item(self, item: dict[str, Any], destination: Path, source_url: str) -> None:
        del source_url
        destination.parent.mkdir(parents=True, exist_ok=True)
        download_url = item.get("@microsoft.graph.downloadUrl")
        if download_url:
            response = requests.get(download_url, timeout=300, stream=True)
        else:
            drive_id = item["parentReference"]["driveId"]
            item_id = item["id"]
            response = requests.get(
                f"{GRAPH_ROOT}/drives/{drive_id}/items/{item_id}/content",
                headers=self._headers(),
                timeout=300,
                stream=True,
            )
        if response.status_code >= 400:
            raise SharePointSyncError(
                f"Could not download SharePoint file ({response.status_code}): {response.text[:300]}"
            )
        with open(destination, "wb") as handle:
            for chunk in response.iter_content(chunk_size=1024 * 1024):
                if chunk:
                    handle.write(chunk)


def build_client(tool_cfg: dict[str, Any]) -> ShareAccessClient:
    auth_mode = resolve_auth_mode(tool_cfg)
    if auth_mode == "azure":
        if not azure_auth_configured():
            raise SharePointSyncError(
                "Tool is configured with auth='azure' but Azure credentials are missing in .env."
            )
        return AuthenticatedGraphClient()
    return LinkShareClient()


def _is_folder(item: dict[str, Any]) -> bool:
    return "folder" in item


def _item_modified(item: dict[str, Any]) -> str:
    return item.get("lastModifiedDateTime") or item.get("fileSystemInfo", {}).get("lastModifiedDateTime") or ""


def _folder_signature(children: list[dict[str, Any]]) -> str:
    parts = []
    for child in sorted(children, key=lambda c: c.get("name", "").lower()):
        parts.append(f"{child.get('name','')}:{_item_modified(child)}:{child.get('size', 0)}")
    return "|".join(parts)


def _safe_name(name: str) -> str:
    return re.sub(r"[^\w.\- ]+", "_", name).strip() or "file"


def _pick_metadata_file(children: list[dict[str, Any]]) -> dict[str, Any] | None:
    by_name = {c.get("name", "").lower(): c for c in children if "file" in c}
    for candidate in METADATA_FILENAMES:
        if candidate in by_name:
            return by_name[candidate]
    for child in children:
        name = child.get("name", "")
        if name.lower().endswith(".json") and "file" in child:
            return child
    return None


def _pick_presentation(children: list[dict[str, Any]]) -> dict[str, Any] | None:
    for child in children:
        if "file" in child and Path(child.get("name", "")).suffix.lower() in PRESENTATION_SUFFIXES:
            return child
    return None


def _convert_presentation_to_images(ppt_path: Path, output_dir: Path) -> list[str]:
    output_dir.mkdir(parents=True, exist_ok=True)
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise SharePointSyncError(
            "A PowerPoint file was found but LibreOffice is not installed. "
            "Install LibreOffice, or upload tutorial.json plus slide images to SharePoint instead."
        )

    with tempfile.TemporaryDirectory() as tmp:
        tmp_path = Path(tmp)
        pdf_path = tmp_path / f"{ppt_path.stem}.pdf"
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(tmp_path), str(ppt_path)],
            check=True,
            capture_output=True,
            text=True,
        )
        if not pdf_path.exists():
            raise SharePointSyncError(f"LibreOffice did not produce a PDF for {ppt_path.name}.")

        prefix = output_dir / "slide"
        subprocess.run(
            ["pdftoppm", "-jpeg", "-r", "100", str(pdf_path), str(prefix)],
            check=True,
            capture_output=True,
            text=True,
        )

    images = sorted(output_dir.glob("slide-*.jpg"), key=lambda p: p.name)
    if not images:
        raise SharePointSyncError(f"No slide images were generated from {ppt_path.name}.")
    return [img.name for img in images]


def _build_tool_from_presentation(
    tool_cfg: dict[str, Any],
    image_names: list[str],
    source_url: str,
    modified: str,
) -> dict[str, Any]:
    tool_id = tool_cfg["id"]
    display_name = tool_cfg.get("name") or tool_id
    steps = []
    for idx, image_name in enumerate(image_names, start=1):
        steps.append(
            {
                "title": f"Slide {idx}",
                "image": image_name,
                "text": f"Follow the instructions shown in slide {idx} of the {display_name} tutorial.",
            }
        )
    return {
        "id": tool_id,
        "name": display_name,
        "subtitle": tool_cfg.get("subtitle", ""),
        "icon": tool_cfg.get("icon", "\U0001F6E0\uFE0F"),
        "description": tool_cfg.get(
            "description",
            f"Tutorial synced from SharePoint for {display_name}.",
        ),
        "sharepoint_url": source_url,
        "sharepoint_last_modified": modified,
        "sections": [{"title": tool_cfg.get("section_title", "Tutorial"), "steps": steps}],
    }


def _write_tool(tool: dict[str, Any]) -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    tool_id = tool["id"]
    with open(DATA_DIR / f"{tool_id}.json", "w", encoding="utf-8") as f:
        json.dump(tool, f, indent=2)


def _sync_folder_tool(
    client: ShareAccessClient,
    tool_cfg: dict[str, Any],
    folder_item: dict[str, Any],
    force: bool,
) -> dict[str, Any]:
    tool_id = tool_cfg["id"]
    source_url = tool_cfg["sharepoint_url"]
    children = client.list_children(folder_item, source_url)
    signature = _folder_signature(children)
    manifest = load_manifest()
    previous = manifest.get("tools", {}).get(tool_id, {})
    if not force and previous.get("signature") == signature:
        return {"tool_id": tool_id, "status": "skipped", "reason": "unchanged"}

    asset_dir = ASSETS_DIR / tool_id
    if asset_dir.exists():
        shutil.rmtree(asset_dir)
    asset_dir.mkdir(parents=True, exist_ok=True)

    metadata_item = _pick_metadata_file(children)
    if metadata_item:
        metadata_path = asset_dir / _safe_name(metadata_item["name"])
        client.download_item(metadata_item, metadata_path, source_url)
        with open(metadata_path, "r", encoding="utf-8") as f:
            tool = json.load(f)
        tool["id"] = tool.get("id", tool_id)
        tool["sharepoint_url"] = source_url
        tool["sharepoint_last_modified"] = _item_modified(metadata_item)

        for child in children:
            if "file" not in child:
                continue
            if Path(child.get("name", "")).suffix.lower() in IMAGE_SUFFIXES:
                client.download_item(child, asset_dir / _safe_name(child["name"]), source_url)
        _write_tool(tool)
        manifest.setdefault("tools", {})[tool_id] = {
            "signature": signature,
            "source_url": source_url,
            "synced_at": _utc_now_iso(),
            "mode": "folder+json",
            "auth": resolve_auth_mode(tool_cfg),
        }
        save_manifest(manifest)
        return {"tool_id": tool_id, "status": "updated", "mode": "folder+json"}

    presentation = _pick_presentation(children)
    if presentation:
        ppt_path = asset_dir / _safe_name(presentation["name"])
        client.download_item(presentation, ppt_path, source_url)
        image_names = _convert_presentation_to_images(ppt_path, asset_dir)
        tool = _build_tool_from_presentation(
            tool_cfg,
            image_names,
            source_url,
            _item_modified(presentation),
        )
        _write_tool(tool)
        manifest.setdefault("tools", {})[tool_id] = {
            "signature": signature,
            "source_url": source_url,
            "synced_at": _utc_now_iso(),
            "mode": "folder+ppt",
            "auth": resolve_auth_mode(tool_cfg),
        }
        save_manifest(manifest)
        return {"tool_id": tool_id, "status": "updated", "mode": "folder+ppt"}

    image_children = [
        c for c in children if "file" in c and Path(c.get("name", "")).suffix.lower() in IMAGE_SUFFIXES
    ]
    if image_children:
        image_names = []
        for child in sorted(image_children, key=lambda c: c.get("name", "").lower()):
            filename = _safe_name(child["name"])
            client.download_item(child, asset_dir / filename, source_url)
            image_names.append(filename)
        tool = _build_tool_from_presentation(tool_cfg, image_names, source_url, signature)
        _write_tool(tool)
        manifest.setdefault("tools", {})[tool_id] = {
            "signature": signature,
            "source_url": source_url,
            "synced_at": _utc_now_iso(),
            "mode": "folder+images",
            "auth": resolve_auth_mode(tool_cfg),
        }
        save_manifest(manifest)
        return {"tool_id": tool_id, "status": "updated", "mode": "folder+images"}

    raise SharePointSyncError(
        f"SharePoint folder for '{tool_id}' must contain tutorial.json, a PowerPoint file, or slide images."
    )


def _sync_file_tool(
    client: ShareAccessClient,
    tool_cfg: dict[str, Any],
    file_item: dict[str, Any],
    force: bool,
) -> dict[str, Any]:
    tool_id = tool_cfg["id"]
    source_url = tool_cfg["sharepoint_url"]
    modified = _item_modified(file_item)
    manifest = load_manifest()
    previous = manifest.get("tools", {}).get(tool_id, {})
    if not force and previous.get("last_modified") == modified:
        return {"tool_id": tool_id, "status": "skipped", "reason": "unchanged"}

    suffix = Path(file_item.get("name", "")).suffix.lower()
    asset_dir = ASSETS_DIR / tool_id
    if asset_dir.exists():
        shutil.rmtree(asset_dir)
    asset_dir.mkdir(parents=True, exist_ok=True)

    if suffix == ".json":
        json_path = asset_dir / _safe_name(file_item["name"])
        client.download_item(file_item, json_path, source_url)
        with open(json_path, "r", encoding="utf-8") as f:
            tool = json.load(f)
        tool["id"] = tool.get("id", tool_id)
        tool["sharepoint_url"] = source_url
        tool["sharepoint_last_modified"] = modified
        _write_tool(tool)
    elif suffix in PRESENTATION_SUFFIXES:
        ppt_path = asset_dir / _safe_name(file_item["name"])
        client.download_item(file_item, ppt_path, source_url)
        image_names = _convert_presentation_to_images(ppt_path, asset_dir)
        tool = _build_tool_from_presentation(tool_cfg, image_names, source_url, modified)
        _write_tool(tool)
    else:
        raise SharePointSyncError(
            f"Unsupported SharePoint file type for '{tool_id}': {suffix or 'unknown'}. "
            "Link a .pptx file or a folder containing tutorial content."
        )

    manifest.setdefault("tools", {})[tool_id] = {
        "last_modified": modified,
        "source_url": source_url,
        "synced_at": _utc_now_iso(),
        "mode": "file",
        "auth": resolve_auth_mode(tool_cfg),
    }
    save_manifest(manifest)
    return {"tool_id": tool_id, "status": "updated", "mode": "file"}


def _sync_direct_url_tool(tool_cfg: dict[str, Any], force: bool) -> dict[str, Any]:
    tool_id = tool_cfg["id"]
    source_url = tool_cfg.get("tutorial_json_url") or tool_cfg.get("sharepoint_url")
    if not source_url:
        raise SharePointSyncError("Direct URL sync requires 'sharepoint_url' or 'tutorial_json_url'.")

    signature = _http_resource_signature(source_url)
    manifest = load_manifest()
    previous = manifest.get("tools", {}).get(tool_id, {})
    if not force and previous.get("signature") == signature:
        return {"tool_id": tool_id, "status": "skipped", "reason": "unchanged"}

    response = requests.get(source_url, timeout=120)
    if response.status_code >= 400:
        raise SharePointSyncError(
            f"Could not download tutorial JSON ({response.status_code}) from {source_url}"
        )
    tool = response.json()
    tool["id"] = tool.get("id", tool_id)
    tool["sharepoint_url"] = source_url
    tool["sharepoint_last_modified"] = response.headers.get("Last-Modified", "")
    _write_tool(tool)

    manifest.setdefault("tools", {})[tool_id] = {
        "signature": signature,
        "source_url": source_url,
        "synced_at": _utc_now_iso(),
        "mode": "direct-json",
        "auth": "direct",
    }
    save_manifest(manifest)
    return {"tool_id": tool_id, "status": "updated", "mode": "direct-json"}


def sync_tool(tool_cfg: dict[str, Any], force: bool = False) -> dict[str, Any]:
    tool_id = tool_cfg.get("id")
    source_url = tool_cfg.get("sharepoint_url")
    tutorial_json_url = tool_cfg.get("tutorial_json_url")

    if not tool_id:
        return {"tool_id": "unknown", "status": "error", "error": "Each tool entry needs an 'id'."}
    if not source_url and not tutorial_json_url:
        return {
            "tool_id": tool_id,
            "status": "error",
            "error": "Each tool entry needs 'sharepoint_url' or 'tutorial_json_url'.",
        }

    try:
        if tutorial_json_url or (
            source_url
            and Path(urlparse(source_url).path).suffix.lower() == ".json"
            and not _looks_like_share_link(source_url)
        ):
            return _sync_direct_url_tool(tool_cfg, force)

        client = build_client(tool_cfg)
        item = client.get_drive_item_by_url(source_url)
        if _is_folder(item):
            return _sync_folder_tool(client, tool_cfg, item, force)
        return _sync_file_tool(client, tool_cfg, item, force)
    except (
        SharePointSyncError,
        requests.RequestException,
        subprocess.CalledProcessError,
        json.JSONDecodeError,
    ) as exc:
        return {"tool_id": tool_id, "status": "error", "error": str(exc)}


def sync_all_tools(force: bool = False) -> dict[str, Any]:
    if not sharepoint_enabled():
        return {
            "enabled": False,
            "results": [],
            "message": "SharePoint sync is not configured yet.",
        }

    config = load_tools_config()
    results = [sync_tool(tool_cfg, force) for tool_cfg in config["tools"]]
    return {
        "enabled": True,
        "auth_mode": config["auth_mode"],
        "synced_at": _utc_now_iso(),
        "results": results,
    }


def should_auto_sync() -> bool:
    if not sharepoint_enabled():
        return False
    interval_minutes = int(os.getenv("SHAREPOINT_SYNC_INTERVAL_MINUTES", "60"))
    manifest = load_manifest()
    synced_at = manifest.get("last_auto_sync")
    if not synced_at:
        return True
    try:
        last = datetime.fromisoformat(synced_at.replace("Z", "+00:00"))
    except ValueError:
        return True
    age_minutes = (datetime.now(timezone.utc) - last.astimezone(timezone.utc)).total_seconds() / 60
    return age_minutes >= interval_minutes


def auto_sync_if_needed(force: bool = False) -> dict[str, Any] | None:
    if not sharepoint_enabled():
        return None
    if not force and not should_auto_sync():
        return None
    summary = sync_all_tools(force=force)
    manifest = load_manifest()
    manifest["last_auto_sync"] = _utc_now_iso()
    save_manifest(manifest)
    return summary


def get_sync_status() -> dict[str, Any]:
    manifest = load_manifest()
    config = load_tools_config() if TOOLS_CONFIG_PATH.exists() else {"auth_mode": "link", "tools": []}
    return {
        "enabled": sharepoint_enabled(),
        "auth_mode": config["auth_mode"],
        "azure_configured": azure_auth_configured(),
        "tools_configured": len(config["tools"]),
        "last_auto_sync": manifest.get("last_auto_sync"),
        "tools": manifest.get("tools", {}),
    }
