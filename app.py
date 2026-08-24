"""
Tool Tutorial Dashboard
------------------------
A Streamlit dashboard that presents step-by-step tutorials for each internal
calibration / drivability / benchmarking tool. Content is data-driven: to add
a new tool, drop a new JSON file in data/ (see data/odriv.json for the schema)
and a matching folder of step images in assets/<tool_id>/. No code changes
needed.
"""

import json
import os
from pathlib import Path

import streamlit as st
from dotenv import load_dotenv

import sharepoint_sync

# --------------------------------------------------------------------------
# Config
# --------------------------------------------------------------------------

load_dotenv()

APP_DIR = Path(__file__).parent
DATA_DIR = APP_DIR / "data"
ASSETS_DIR = APP_DIR / "assets"

st.set_page_config(
    page_title="Tool Tutorials",
    page_icon="\U0001F6E0\uFE0F",
    layout="wide",
    initial_sidebar_state="collapsed",
)

ACCENT = "#0B3D91"  # deep engineering blue


# --------------------------------------------------------------------------
# Data loading
# --------------------------------------------------------------------------

@st.cache_data
def load_tools(_sync_token: str = ""):
    """Load every tool JSON in data/, sorted by name. Returns a dict keyed by id."""
    del _sync_token  # bust cache when SharePoint sync completes
    tools = {}
    if not DATA_DIR.exists():
        return tools
    for path in sorted(DATA_DIR.glob("*.json")):
        try:
            with open(path, "r", encoding="utf-8") as f:
                tool = json.load(f)
            tool_id = tool.get("id", path.stem)
            tool["_flat_steps"] = _flatten_steps(tool)
            tools[tool_id] = tool
        except (json.JSONDecodeError, OSError) as e:
            st.warning(f"Could not load {path.name}: {e}")
    return dict(sorted(tools.items(), key=lambda item: item[1].get("name", item[0])))


def _flatten_steps(tool):
    """Turn nested sections->steps into a single ordered list with section context."""
    flat = []
    for section in tool.get("sections", []):
        for step in section.get("steps", []):
            flat.append(
                {
                    "section_title": section.get("title", ""),
                    "step_title": step.get("title", ""),
                    "image": step.get("image"),
                    "text": step.get("text", ""),
                }
            )
    return flat


def image_path(tool_id, filename):
    if not filename:
        return None
    p = ASSETS_DIR / tool_id / filename
    return p if p.exists() else None


# --------------------------------------------------------------------------
# Session state
# --------------------------------------------------------------------------

if "view" not in st.session_state:
    st.session_state.view = "home"
if "current_tool" not in st.session_state:
    st.session_state.current_tool = None
if "step_idx" not in st.session_state:
    st.session_state.step_idx = 0
if "search_query" not in st.session_state:
    st.session_state.search_query = ""
if "sync_token" not in st.session_state:
    st.session_state.sync_token = ""
if "last_sync_summary" not in st.session_state:
    st.session_state.last_sync_summary = None


def go_home():
    st.session_state.view = "home"
    st.session_state.current_tool = None
    st.session_state.step_idx = 0


def open_tool(tool_id, step_idx=0):
    st.session_state.view = "tool"
    st.session_state.current_tool = tool_id
    st.session_state.step_idx = step_idx


def refresh_from_sharepoint(force: bool = True):
    summary = sharepoint_sync.auto_sync_if_needed(force=force)
    st.session_state.last_sync_summary = summary
    st.session_state.sync_token = sharepoint_sync.load_manifest().get("last_auto_sync", "")
    load_tools.clear()


def run_startup_sharepoint_sync():
    if not sharepoint_sync.sharepoint_enabled():
        return
    try:
        summary = sharepoint_sync.auto_sync_if_needed(force=False)
        if summary:
            st.session_state.last_sync_summary = summary
            st.session_state.sync_token = sharepoint_sync.load_manifest().get("last_auto_sync", "")
            load_tools.clear()
    except Exception as exc:
        st.session_state.last_sync_summary = {
            "enabled": True,
            "results": [{"tool_id": "all", "status": "error", "error": str(exc)}],
        }


run_startup_sharepoint_sync()


# --------------------------------------------------------------------------
# Light styling
# --------------------------------------------------------------------------

st.markdown(
    f"""
    <style>
    .tt-card {{
        border: 1px solid #e2e5ea;
        border-radius: 10px;
        padding: 1.1rem 1.2rem;
        margin-bottom: 0.9rem;
        background: #ffffff;
        transition: box-shadow 0.15s ease;
    }}
    .tt-card:hover {{
        box-shadow: 0 3px 14px rgba(11, 61, 145, 0.12);
    }}
    .tt-card-icon {{
        font-size: 1.7rem;
    }}
    .tt-card-title {{
        font-weight: 700;
        font-size: 1.08rem;
        margin: 0.25rem 0 0.1rem 0;
        color: #14213d;
    }}
    .tt-card-subtitle {{
        color: #5b6472;
        font-size: 0.88rem;
        margin-bottom: 0.5rem;
    }}
    .tt-card-desc {{
        color: #333c4d;
        font-size: 0.86rem;
        line-height: 1.35rem;
    }}
    .tt-meta {{
        color: #8792a2;
        font-size: 0.78rem;
        margin-top: 0.5rem;
    }}
    .tt-breadcrumb {{
        color: #5b6472;
        font-size: 0.85rem;
        margin-bottom: 0.1rem;
    }}
    .tt-step-title {{
        font-size: 1.5rem;
        font-weight: 700;
        color: #14213d;
        margin-bottom: 0.6rem;
    }}
    .tt-progress {{
        color: #8792a2;
        font-size: 0.8rem;
        margin-bottom: 1.0rem;
    }}
    section[data-testid="stSidebar"] .stButton button {{
        text-align: left;
        justify-content: flex-start;
    }}
    </style>
    """,
    unsafe_allow_html=True,
)


# --------------------------------------------------------------------------
# SharePoint sync UI
# --------------------------------------------------------------------------

def render_sharepoint_panel():
    status = sharepoint_sync.get_sync_status()
    with st.expander("SharePoint sync", expanded=not status["enabled"]):
        if status["enabled"]:
            auth_mode = status.get("auth_mode", "link")
            if auth_mode == "link":
                st.caption(
                    "Link mode: paste SharePoint sharing links — no Azure setup required. "
                    "Each link must allow 'Anyone with the link can view'."
                )
            else:
                st.caption(
                    "Azure mode: using Microsoft Graph with your app credentials for "
                    "organization-only SharePoint links."
                )
            st.caption(
                f"The dashboard checks for updates every "
                f"{os.getenv('SHAREPOINT_SYNC_INTERVAL_MINUTES', '60')} minutes."
            )
            if status.get("last_auto_sync"):
                st.caption(f"Last checked: {status['last_auto_sync']}")
            if st.button("Refresh from SharePoint now", use_container_width=True):
                with st.spinner("Syncing tutorials from SharePoint..."):
                    refresh_from_sharepoint(force=True)
                st.rerun()
        else:
            st.info(
                "SharePoint sync is not configured yet. Copy "
                "`sharepoint_tools.example.json` to `sharepoint_tools.json`, paste your "
                "SharePoint sharing links for each tool, then restart the app."
            )

        summary = st.session_state.last_sync_summary
        if summary and summary.get("results"):
            for result in summary["results"]:
                tool_id = result.get("tool_id", "unknown")
                state = result.get("status")
                if state == "updated":
                    st.success(f"{tool_id}: updated from SharePoint")
                elif state == "skipped":
                    st.caption(f"{tool_id}: already up to date")
                elif state == "error":
                    st.error(f"{tool_id}: {result.get('error', 'sync failed')}")


# --------------------------------------------------------------------------
# Home view
# --------------------------------------------------------------------------

def render_home(tools):
    st.title("\U0001F6E0\uFE0F Tool Tutorials")
    st.caption(
        "Step-by-step guides for the tools used across calibration, drivability, "
        "and benchmarking work \u2014 sourced from the team's training decks."
    )

    render_sharepoint_panel()

    query = st.text_input(
        "Search tutorials",
        value=st.session_state.search_query,
        placeholder="Search by tool name or step (e.g. \u201cupload\u201d, \u201cconstant speed\u201d, \u201coDriv\u201d)",
        label_visibility="collapsed",
    )
    st.session_state.search_query = query

    if query.strip():
        render_search_results(tools, query.strip())
        return

    if not tools:
        st.info(
            "No tutorials yet. Add a JSON file under `data/` and matching "
            "images under `assets/<tool_id>/` to get started."
        )
        return

    cols = st.columns(3)
    for i, (tool_id, tool) in enumerate(tools.items()):
        with cols[i % 3]:
            n_steps = len(tool.get("_flat_steps", []))
            icon = tool.get("icon") or "\U0001F6E0\uFE0F"
            sharepoint_link = tool.get("sharepoint_url", "")
            sharepoint_meta = ""
            if sharepoint_link:
                sharepoint_meta = (
                    f'<div class="tt-meta">Linked to SharePoint'
                    f'{f" · updated {tool.get('sharepoint_last_modified', '')[:10]}" if tool.get("sharepoint_last_modified") else ""}'
                    f"</div>"
                )
            st.markdown(
                f"""
                <div class="tt-card">
                    <div class="tt-card-icon">{icon}</div>
                    <div class="tt-card-title">{tool.get('name', tool_id)}</div>
                    <div class="tt-card-subtitle">{tool.get('subtitle', '')}</div>
                    <div class="tt-card-desc">{tool.get('description', '')}</div>
                    <div class="tt-meta">{n_steps} steps &middot; {len(tool.get('sections', []))} sections</div>
                    {sharepoint_meta}
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.button(
                "Open tutorial \u2192",
                key=f"open_{tool_id}",
                use_container_width=True,
                on_click=open_tool,
                args=(tool_id, 0),
            )


def render_search_results(tools, query):
    q = query.lower()
    results = []
    for tool_id, tool in tools.items():
        for idx, step in enumerate(tool.get("_flat_steps", [])):
            haystack = " ".join(
                [
                    tool.get("name", ""),
                    step["section_title"],
                    step["step_title"],
                    step["text"],
                ]
            ).lower()
            if q in haystack:
                results.append((tool_id, tool, idx, step))

    if not results:
        st.warning(f"No steps match \u201c{query}\u201d.")
        return

    st.caption(f"{len(results)} matching step(s)")
    for tool_id, tool, idx, step in results[:40]:
        with st.container():
            snippet = step["text"][:180]
            if len(step["text"]) > 180:
                snippet += "\u2026"
            st.markdown(
                f"""
                <div class="tt-card">
                    <div class="tt-meta">{tool.get('icon','')} {tool.get('name', tool_id)} &nbsp;\u203A&nbsp; {step['section_title']}</div>
                    <div class="tt-card-title" style="font-size:1rem;">{step['step_title']}</div>
                    <div class="tt-card-desc">{snippet}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )
            st.button(
                "Jump to step \u2192",
                key=f"jump_{tool_id}_{idx}",
                on_click=open_tool,
                args=(tool_id, idx),
            )


# --------------------------------------------------------------------------
# Tool tutorial view
# --------------------------------------------------------------------------

def render_tool(tools, tool_id):
    tool = tools.get(tool_id)
    if tool is None:
        st.error("That tool couldn't be found.")
        st.button("\u2190 Back to dashboard", on_click=go_home)
        return

    flat_steps = tool.get("_flat_steps", [])
    n = len(flat_steps)
    st.session_state.step_idx = max(0, min(st.session_state.step_idx, n - 1))
    idx = st.session_state.step_idx
    step = flat_steps[idx] if n else None

    # Sidebar: section / step navigator
    with st.sidebar:
        st.button("\u2190 All tools", on_click=go_home, use_container_width=True)
        st.markdown(f"### {tool.get('icon','')} {tool.get('name', tool_id)}")
        st.caption(tool.get("subtitle", ""))
        st.divider()

        running_idx = 0
        for section in tool.get("sections", []):
            with st.expander(section.get("title", ""), expanded=_section_contains(section, idx, running_idx)):
                for step_i, s in enumerate(section.get("steps", [])):
                    this_idx = running_idx + step_i
                    marker = "\u25B8 " if this_idx == idx else ""
                    label = f"{marker}{s.get('title','')}"
                    if st.button(label, key=f"nav_{tool_id}_{this_idx}", use_container_width=True):
                        st.session_state.step_idx = this_idx
                        st.rerun()
            running_idx += len(section.get("steps", []))

    # Main content
    top_l, top_r = st.columns([5, 1])
    with top_r:
        st.button("\u2190 All tools", on_click=go_home, use_container_width=True)

    if step is None:
        st.info("This tutorial doesn't have any steps yet.")
        return

    st.markdown(f'<div class="tt-breadcrumb">{tool.get("name", tool_id)} &nbsp;\u203A&nbsp; {step["section_title"]}</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="tt-step-title">{step["step_title"]}</div>', unsafe_allow_html=True)
    st.markdown(f'<div class="tt-progress">Step {idx + 1} of {n}</div>', unsafe_allow_html=True)
    st.progress((idx + 1) / n)

    if tool.get("sharepoint_url"):
        st.link_button("Open source on SharePoint", tool["sharepoint_url"])

    img = image_path(tool_id, step.get("image"))
    if img:
        st.image(str(img), use_container_width=True)
    else:
        st.info("No screenshot available for this step.")

    st.write(step["text"])

    st.divider()
    nav_l, nav_mid, nav_r = st.columns([1, 2, 1])
    with nav_l:
        if idx > 0:
            if st.button("\u2190 Previous", use_container_width=True):
                st.session_state.step_idx -= 1
                st.rerun()
    with nav_r:
        if idx < n - 1:
            if st.button("Next \u2192", use_container_width=True, type="primary"):
                st.session_state.step_idx += 1
                st.rerun()
        else:
            st.success("End of tutorial \u2705")


def _section_contains(section, current_idx, section_start_idx):
    n_steps = len(section.get("steps", []))
    return section_start_idx <= current_idx < section_start_idx + n_steps


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    tools = load_tools(st.session_state.sync_token)

    if st.session_state.view == "tool" and st.session_state.current_tool:
        render_tool(tools, st.session_state.current_tool)
    else:
        render_home(tools)


if __name__ == "__main__":
    main()
