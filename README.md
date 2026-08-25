# Tool Tutorial Dashboard

A Streamlit dashboard with a step-by-step tutorial page per tool, built from
your existing training PPTs. Tutorials can be loaded locally or synced
automatically from SharePoint whenever the source files change.

## Running it

```bash
pip install -r requirements.txt

# Optional: load the bundled sample tutorials from the zip files
unzip -q odriv.zip -d assets/
unzip -q benchmarking.zip -d assets/
python3 bootstrap_local.py

streamlit run app.py
```

This opens in your browser at `http://localhost:8501`.

## What's in here

```
app.py                     # the whole app
sharepoint_sync.py         # Microsoft Graph sync from SharePoint
sharepoint_tools.json      # your tool links (copy from sharepoint_tools.example.json)
bootstrap_local.py         # optional helper to generate JSON from local slide images
data/
  odriv.json                # tutorial content (synced or local)
  benchmarking.json
assets/
  odriv/slide-XX.jpg         # one screenshot per tutorial step
  benchmarking/slide-XX.jpg
```

Each tool's slides were rendered to full-page screenshots and organized into
tutorial "steps" and "sections" mirroring how the source deck was structured
(e.g. "Launch Analysis → Upload Vehicle Data → Step 5: Existing car vs new
car"), with fresh, concise instructional text extracted from the slide
content and speaker notes.

## SharePoint auto-sync (recommended)

Instead of manually copying files into the repo every time a training deck
changes, link each tool to its SharePoint location. The dashboard checks
SharePoint on startup and on a timer; when a linked file or folder changes,
the tutorial updates automatically.

### Option A — Link mode (no Azure setup)

This is the easiest path. You only paste SharePoint **sharing links** — no app
registration, no client secrets, no IT admin step.

1. In SharePoint, open the tutorial folder or PowerPoint file
2. Click **Share** → set access to **Anyone with the link can view**
3. Copy the sharing link (the kind that looks like `.../:f:/s/...` or `.../:p:/s/...`)

```bash
cp sharepoint_tools.example.json sharepoint_tools.json
```

Edit `sharepoint_tools.json`:

```json
{
  "auth_mode": "link",
  "tools": [
    {
      "id": "odriv",
      "name": "oDriv (ASDCA v2)",
      "sharepoint_url": "PASTE YOUR SHAREPOINT SHARING LINK HERE"
    }
  ]
}
```

Restart the app and click **Refresh from SharePoint now** on the home page.

When you update the PowerPoint, JSON, or images on SharePoint, the dashboard
picks up the change on the next sync (default: every 60 minutes, or when you
click refresh).

**Note:** Link mode only works when the SharePoint item is shared publicly
("Anyone with the link"). If your organization blocks that, use Option B below.

### Option B — Azure mode (org-only / internal links)

Use this when sharing links cannot be set to "Anyone with the link" and the
content stays internal to your organization.

1. In [Azure Portal](https://portal.azure.com) → **App registrations** → **New registration**
2. Create a client secret under **Certificates & secrets**
3. Under **API permissions**, add Microsoft Graph **Application** permissions:
   - `Sites.Read.All`
   - `Files.Read.All`
4. Click **Grant admin consent** for your tenant

```bash
cp .env.example .env
```

Edit `.env`:

```bash
AZURE_TENANT_ID=your-tenant-id
AZURE_CLIENT_ID=your-client-id
AZURE_CLIENT_SECRET=your-client-secret
```

Set `"auth_mode": "azure"` in `sharepoint_tools.json` (or `"auth": "azure"` on
individual tools). Regular SharePoint URLs work here — not just public sharing links.

### Supported SharePoint link types

| Link points to | What happens on sync |
|---|---|
| **Folder** containing `tutorial.json` + images | Uses your structured JSON and downloads the images |
| **Folder** containing a `.pptx` file | Converts the deck to slide images (requires LibreOffice + `pdftoppm`) |
| **Folder** containing only slide images | Builds one step per image |
| **Single `.pptx` file** | Converts the deck to slide images |
| **Single `.json` file** | Uses that JSON directly |

When you update the PowerPoint, JSON, or images on SharePoint, the dashboard
picks up the change on the next sync (default: every 60 minutes, or when you
click refresh).

### SharePoint folder layout (best quality)

For the richest tutorials, keep this in each tool folder on SharePoint:

```
oDriv/
  tutorial.json      # sections, step titles, instructional text
  slide-01.jpg
  slide-02.jpg
  ...
```

The JSON schema is the same as the local `data/<tool_id>.json` format below.
When you edit `tutorial.json` or replace slide images on SharePoint, the app
syncs the changes automatically.

## Adding a new tool later

With SharePoint configured, add a new entry to `sharepoint_tools.json` with the
tool's SharePoint link. No code changes are needed.

For local-only content, drop a new JSON file in `data/` (see schema below) and
matching images in `assets/<tool_id>/`.

```json
{
  "id": "your_tool_id",
  "name": "Display Name",
  "subtitle": "One-line subtitle shown on the home card",
  "icon": "🔧",
  "description": "1-3 sentence description shown on the home card.",
  "sections": [
    {
      "title": "Section name (groups related steps in the sidebar)",
      "steps": [
        {
          "title": "Step title",
          "image": "step1.jpg",
          "text": "Instructional text for this step."
        }
      ]
    }
  ]
}
```

Restart the app (or refresh from SharePoint). The new tool appears
automatically on the home page and is searchable.

### Fastest way to bootstrap a new tool from a PPT

If the source is a PowerPoint deck like the first two:

```bash
soffice --headless --convert-to pdf your_deck.pptx
pdftoppm -jpeg -r 100 your_deck.pdf slide
python bootstrap_local.py
```

That gives one JPEG per slide, already containing whatever screenshots,
callouts, and annotations were built into the deck — use those directly as
step images and write step titles/text from the slide content.

## Notes

- The search box on the home page matches against tool names, section
  titles, step titles, and step text — useful once there are many tools.
- Step images are the actual rendered PPT slides (not individually cropped
  screenshots), so any diagrams, callouts, or arrows the original author drew
  on the slide are preserved as-is.
- `sharepoint_tools.json` and `.env` are gitignored so credentials and links
  stay on your machine or deployment environment.
