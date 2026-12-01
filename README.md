# slidora
# Slidora — AI Presentation Generator

Slidora is a FastAPI-powered presentation generation web application that creates slide decks from prompts or uploaded documents, chooses varied layouts, searches and filters images, and exports decks to `.pptx` and `.pdf` with slide preview PNGs[cite: 2, 3, 4, 5].

---

## Features

* **Topic-Grounded Web & Wikipedia Research:** Pulls summaries, sections, search snippets, and metrics for topics when no source files are uploaded[cite: 3, 4].
* **Multi-Document Synthesis:** Parses `.pdf`, `.docx`, `.pptx`, `.potx`, and `.txt` files to extract text, headings, metrics, and multi-source comparison tables while ignoring generic `"Untitled Presentation"` titles[cite: 2, 5].
* **Non-Repeating Content & Varied Layouts:** Tracks used points across slides, pairs headings with supporting sub-points (`•`), and avoids repeating the same layout on consecutive slides[cite: 2, 3, 4, 5].
* **Conditional Architecture Diagrams:** Only includes `architecture_diagram` slides when the deck is long enough and the topic or notes explicitly involve system architectures, pipelines, or workflows, with font scaling and wrapping on diagram nodes[cite: 1, 2].
* **Filtered Visual Selection:** Skips watermarked stock domains, presentation-template mockups, and overly tall portrait posters, with duplicate-URL exclusion support across slides[cite: 2, 3, 4, 5].
* **PPTX & Preview Rendering:** Generates `.pptx` decks via `python-pptx` using built-in or user-uploaded templates, applies design briefs, converts to PDF via LibreOffice (`soffice`), and renders slide previews with PyMuPDF (`fitz`)[cite: 2].

---

## Project Structure

```text
slidora/
├── app/
│   ├── config.py                  # Settings, environment variables, and storage paths
│   ├── database.py                # SQLAlchemy session and database setup
│   ├── models.py                  # Project, Slide, Asset, Template, ExportHistory models
│   ├── schemas.py                 # Pydantic schemas
│   ├── main.py                    # FastAPI routes and export endpoints
│   └── services/
│       ├── builtin_templates.py   # Built-in presentation templates
│       ├── design_brief.py        # Theme palettes, typography, and brief application
│       ├── image_service.py       # Image search, filtering, downloads, and fallback visuals
│       ├── llm_service.py         # Web research, document notes, outlines, and slide AI
│       ├── parser.py              # Document parsing helpers
│       ├── pipeline.py            # Generation and deck rebuild pipeline
│       └── template_engine.py     # PPTX slide rendering and PDF/PNG preview export
├── static/
│   ├── css/slidora.css
│   └── js/slidora.js
├── templates/                     # HTML templates
└── storage/                       # Uploads, templates, assets, outputs, and exports
```

---

## Local Setup & Run (Windows PowerShell)

1. **Create and activate a virtual environment, then install dependencies:**

   ```powershell
   python -m venv venv
   .\venv\Scripts\Activate.ps1
   pip install -r requirements.txt
   ```

2. **Create a `.env` file in the project root:**

   ```env
   APP_SECRET_KEY=change-this-secret-key
   DATABASE_URL=sqlite:///./slidora.db
   ANTHROPIC_API_KEY=
   CLAUDE_MODEL=claude-3-5-sonnet-20241022
   GOOGLE_CSE_API_KEY=
   GOOGLE_CSE_CX=
   UNSPLASH_ACCESS_KEY=
   PEXELS_API_KEY=
   STORAGE_DIR=./storage
   LIBREOFFICE_BIN=soffice
   ```

3. **Run the FastAPI server:**

   ```powershell
   python -m uvicorn app.main:app --reload --port 8000
   ```

---

## Git Commands

```powershell
git status
git add .
git commit -m "Update slide generation, web research grounding, and image filtering"
git push
```
