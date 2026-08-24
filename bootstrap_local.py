#!/usr/bin/env python3
"""Generate basic tutorial JSON files from slide images already in assets/."""

from __future__ import annotations

import json
from pathlib import Path

APP_DIR = Path(__file__).parent
ASSETS_DIR = APP_DIR / "assets"
DATA_DIR = APP_DIR / "data"

TOOL_DEFAULTS = {
    "odriv": {
        "name": "oDriv (ASDCA v2)",
        "subtitle": "Objective drivability assessment workflow",
        "icon": "🚗",
        "description": "Step-by-step guide for running oDriv analysis and comparing vehicle variants.",
        "section_title": "oDriv tutorial",
    },
    "benchmarking": {
        "name": "Online Benchmarking Tool (CADET)",
        "subtitle": "Vehicle benchmarking workflow",
        "icon": "📊",
        "description": "How to launch analysis, upload vehicle data, and compare benchmark results.",
        "section_title": "Benchmarking tutorial",
    },
}


def build_tool(tool_id: str, image_names: list[str]) -> dict:
    defaults = TOOL_DEFAULTS.get(
        tool_id,
        {
            "name": tool_id,
            "subtitle": "",
            "icon": "🛠️",
            "description": f"Tutorial for {tool_id}.",
            "section_title": "Tutorial",
        },
    )
    steps = []
    for idx, image_name in enumerate(image_names, start=1):
        steps.append(
            {
                "title": f"Slide {idx}",
                "image": image_name,
                "text": f"Follow the instructions shown in slide {idx}.",
            }
        )
    return {
        "id": tool_id,
        "name": defaults["name"],
        "subtitle": defaults["subtitle"],
        "icon": defaults["icon"],
        "description": defaults["description"],
        "sections": [{"title": defaults["section_title"], "steps": steps}],
    }


def main() -> None:
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    for asset_dir in sorted(ASSETS_DIR.iterdir()) if ASSETS_DIR.exists() else []:
        if not asset_dir.is_dir():
            continue
        images = sorted(
            [p.name for p in asset_dir.iterdir() if p.suffix.lower() in {".jpg", ".jpeg", ".png", ".webp"}],
            key=str.lower,
        )
        if not images:
            continue
        tool = build_tool(asset_dir.name, images)
        out_path = DATA_DIR / f"{asset_dir.name}.json"
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(tool, f, indent=2)
        print(f"Wrote {out_path} ({len(images)} steps)")


if __name__ == "__main__":
    main()
