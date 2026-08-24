# Tool Tutorial Dashboard

A Streamlit dashboard with a step-by-step tutorial page per tool, built from
your existing training PPTs.

## Running it

```bash
pip install -r requirements.txt
streamlit run app.py
```

This opens in your browser at `http://localhost:8501`.

## What's in here

```
app.py                     # the whole app
data/
  odriv.json                # ASDCA v2 & oDriv tutorial content
  benchmarking.json          # Online Benchmarking Tool (CADET) tutorial content
assets/
  odriv/slide-XX.jpg         # one screenshot per tutorial step (rendered from the PPT slides)
  benchmarking/slide-XX.jpg
```

Each tool's slides were rendered to full-page screenshots and organized into
tutorial "steps" and "sections" mirroring how the source deck was structured
(e.g. "Launch Analysis \u2192 Upload Vehicle Data \u2192 Step 5: Existing car vs new
car"), with fresh, concise instructional text extracted from the slide
content and speaker notes.

## Adding a new tool later

No code changes are needed \u2014 the app auto-discovers every `data/<tool_id>.json`
file. To add a tool:

1. Create `data/<tool_id>.json` following this schema:

```json
{
  "id": "your_tool_id",
  "name": "Display Name",
  "subtitle": "One-line subtitle shown on the home card",
  "icon": "\ud83d\udd27",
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

2. Put the matching images in `assets/<your_tool_id>/` (referenced by the
   `"image"` filename in the JSON \u2014 relative to that folder).
3. Restart the app. The new tool appears automatically on the home page and
   is searchable.

### Fastest way to bootstrap a new tool from a PPT

If the source is a PowerPoint deck like the first two:

```bash
soffice --headless --convert-to pdf your_deck.pptx
pdftoppm -jpeg -r 100 your_deck.pdf slide
```

That gives one JPEG per slide, already containing whatever screenshots,
callouts, and annotations were built into the deck \u2014 use those directly as
step images and write step titles/text from the slide content.

## Notes

- The search box on the home page matches against tool names, section
  titles, step titles, and step text \u2014 useful once there are many tools.
- Step images are the actual rendered PPT slides (not individually cropped
  screenshots), so any diagrams, callouts, or arrows the original author drew
  on the slide are preserved as-is.
