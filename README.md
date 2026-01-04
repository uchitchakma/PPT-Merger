# PPT Joiner

Simple Flask UI + API for merging multiple `.pptx` decks into a single presentation without reformatting the slides. A lightweight in-repo PPTX packager walks the Open Packaging Convention structure directly, copying slide parts (plus their layouts, masters, media, etc.) so colors, fonts, and layouts remain unchanged.

## Getting started

```bash
python -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
flask --app app run
```

Then open http://127.0.0.1:5000 to use the drag-and-drop interface. Upload at least two PowerPoint files (max 20 at once) and click **Merge Presentations**. The browser will download `merged-presentation.pptx` once the server finishes stitching the slides.

## Notes

- Upload limit is set to 300MB per request. Adjust `MAX_CONTENT_LENGTH` in `app.py` if you need more room.
- The server stores uploads in a temporary folder that is removed as soon as the merge completes.
- The merger copies every referenced slide resource (layouts, masters, media, charts, etc.) into the base package and updates relationships/content-types so the resulting PPTX opens cleanly in PowerPoint.
# PPT-Merger
