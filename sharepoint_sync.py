"""
SharePoint tutorial sync
------------------------
Pulls tutorial content from SharePoint document libraries via Microsoft Graph.
When a linked file or folder changes on SharePoint, the local data/ and assets/
cache is refreshed automatically.
"""

from __future__ import annotations

import base64
import json
import os
import re
import shutil
import subprocess
import tempfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import msal
import requests

APP_DIR = Path(__file__).parent
DATA_DIR = APP_DIR / "data"
ASSETS_DIR = APP_DIR / "assets"
SYNC_DIR = APP_DIR / ".sharepoint_sync"
MANIFEST_PATH = SYNC_DIR / "manifest.json"
TOOLS_CONFIG_PATH = APP_DIR / "sharepoint_tools.json"

GRAPH_ROOT = "https://graph.microsoft.com/v1.0"
PRESENTATION_SUFFIXES = {".ppt", ".pptx", ".ppsx"}
IMAGE_SUFFIXES = {".jpg", ".jpeg", ".png", ".webp", ".gif"}
METADATA_FILENAMES = ("tutorial.json", "metadata.json")


class SharePointConfigError(Exception):
    """Raised when SharePoint sync is misconfigured."""


class SharePointSyncError(Exception):
    """Raised when a SharePoint sync operation fails."""


def sharepoint_enabled() -> bool:
    required = ("AZURE_TENANT_ID", "AZURE_CLIENT_ID", "AZURE_CLIENT_SECRET")
    return all(os.getenv(key) for key in required) and TOOLS_CONFIG_PATH.exists()


def load_tools_config() -> list[dict[str, Any]]:
    if not TOOLS_CONFIG_PATH.exists():
        return []
    with open(TOOLS_CONFIG_PATH, "r", encoding="utf-8") as f:
        payload = json.load(f)
    tools = payload.get("tools", payload if isinstance(payload, list) else [])
    if not isinstance(tools, list):
        raise SharePointConfigError("sharepoint_tools.json must contain a 'tools' list.")
    return tools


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


class GraphClient:
    def __init__(self) -> None:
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
        return response.json()

    def list_children(self, drive_id: str, item_id: str) -> list[dict[str, Any]]:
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

    def download_file(self, drive_id: str, item_id: str, destination: Path) -> None:
        destination.parent.mkdir(parents=True, exist_ok=True)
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
    files = [c for c in children if "file" in c]
    for child in files:
        if Path(child.get("name", "")).suffix.lower() in PRESENTATION_SUFFIXES:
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
    client: GraphClient,
    tool_cfg: dict[str, Any],
    folder_item: dict[str, Any],
    force: bool,
) -> dict[str, Any]:
    tool_id = tool_cfg["id"]
    drive_id = folder_item["parentReference"]["driveId"]
    item_id = folder_item["id"]
    source_url = tool_cfg["sharepoint_url"]
    children = client.list_children(drive_id, item_id)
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
        client.download_file(drive_id, metadata_item["id"], metadata_path)
        with open(metadata_path, "r", encoding="utf-8") as f:
            tool = json.load(f)
        tool["id"] = tool.get("id", tool_id)
        tool["sharepoint_url"] = source_url
        tool["sharepoint_last_modified"] = _item_modified(metadata_item)

        for child in children:
            if "file" not in child:
                continue
            suffix = Path(child.get("name", "")).suffix.lower()
            if suffix in IMAGE_SUFFIXES:
                client.download_file(
                    drive_id,
                    child["id"],
                    asset_dir / _safe_name(child["name"]),
                )
        _write_tool(tool)
        manifest.setdefault("tools", {})[tool_id] = {
            "signature": signature,
            "source_url": source_url,
            "synced_at": _utc_now_iso(),
            "mode": "folder+json",
        }
        save_manifest(manifest)
        return {"tool_id": tool_id, "status": "updated", "mode": "folder+json"}

    presentation = _pick_presentation(children)
    if presentation:
        ppt_path = asset_dir / _safe_name(presentation["name"])
        client.download_file(drive_id, presentation["id"], ppt_path)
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
            client.download_file(drive_id, child["id"], asset_dir / filename)
            image_names.append(filename)
        tool = _build_tool_from_presentation(
            tool_cfg,
            image_names,
            source_url,
            signature,
        )
        _write_tool(tool)
        manifest.setdefault("tools", {})[tool_id] = {
            "signature": signature,
            "source_url": source_url,
            "synced_at": _utc_now_iso(),
            "mode": "folder+images",
        }
        save_manifest(manifest)
        return {"tool_id": tool_id, "status": "updated", "mode": "folder+images"}

    raise SharePointSyncError(
        f"SharePoint folder for '{tool_id}' must contain tutorial.json, a PowerPoint file, or slide images."
    )


def _sync_file_tool(
    client: GraphClient,
    tool_cfg: dict[str, Any],
    file_item: dict[str, Any],
    force: bool,
) -> dict[str, Any]:
    tool_id = tool_cfg["id"]
    drive_id = file_item["parentReference"]["driveId"]
    item_id = file_item["id"]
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
        client.download_file(drive_id, item_id, json_path)
        with open(json_path, "r", encoding="utf-8") as f:
            tool = json.load(f)
        tool["id"] = tool.get("id", tool_id)
        tool["sharepoint_url"] = source_url
        tool["sharepoint_last_modified"] = modified
        _write_tool(tool)
    elif suffix in PRESENTATION_SUFFIXES:
        ppt_path = asset_dir / _safe_name(file_item["name"])
        client.download_file(drive_id, item_id, ppt_path)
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
    }
    save_manifest(manifest)
    return {"tool_id": tool_id, "status": "updated", "mode": "file"}


def sync_all_tools(force: bool = False) -> dict[str, Any]:
    if not sharepoint_enabled():
        return {
            "enabled": False,
            "results": [],
            "message": "SharePoint sync is not configured yet.",
        }

    client = GraphClient()
    results = []
    for tool_cfg in load_tools_config():
        tool_id = tool_cfg.get("id")
        source_url = tool_cfg.get("sharepoint_url")
        if not tool_id or not source_url:
            results.append(
                {
                    "tool_id": tool_id or "unknown",
                    "status": "error",
                    "error": "Each tool entry needs both 'id' and 'sharepoint_url'.",
                }
            )
            continue
        try:
            item = client.get_drive_item_by_url(source_url)
            if _is_folder(item):
                results.append(_sync_folder_tool(client, tool_cfg, item, force))
            else:
                results.append(_sync_file_tool(client, tool_cfg, item, force))
        except (SharePointSyncError, requests.RequestException, subprocess.CalledProcessError, json.JSONDecodeError) as exc:
            results.append({"tool_id": tool_id, "status": "error", "error": str(exc)})

    return {"enabled": True, "synced_at": _utc_now_iso(), "results": results}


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
    tools = load_tools_config() if TOOLS_CONFIG_PATH.exists() else []
    return {
        "enabled": sharepoint_enabled(),
        "tools_configured": len(tools),
        "last_auto_sync": manifest.get("last_auto_sync"),
        "tools": manifest.get("tools", {}),
    }
