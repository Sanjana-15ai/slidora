from pathlib import Path
from typing import Any, Dict, List, Optional

from sqlalchemy.orm import Session

from app.config import STORAGE_PATH, settings
from app.database import SessionLocal
from app.models import Asset, ExportHistory, Project, Slide, Template
from app.services.image_service import fetch_web_image
from app.services.design_brief import (
    apply_design_brief,
    brief_to_theme_colors,
    create_design_brief,
    load_project_brief,
    save_project_brief,
)
from app.services.llm_service import generate_presentation_outline, summarize_documents
from app.services.template_engine import build_presentation_from_template, render_pptx_to_pdf_and_images

try:
    from app.services.document_parser import parse_document  # type: ignore
except ModuleNotFoundError:

    def parse_document(file_path: Path) -> Dict[str, Any]:
        ext = file_path.suffix.lower()
        text = ""
        headings: List[str] = []

        if ext == ".txt":
            text = file_path.read_text(encoding="utf-8", errors="ignore")
        elif ext == ".pdf":
            try:
                import fitz

                doc = fitz.open(str(file_path))
                pages = []
                for i, page in enumerate(doc):
                    t = page.get_text("text") or ""
                    if t.strip():
                        pages.append(f"[Page {i + 1}] {t.strip()}")
                text = "\n\n".join(pages)
            except Exception:
                try:
                    from pypdf import PdfReader

                    reader = PdfReader(str(file_path))
                    text = "\n\n".join((p.extract_text() or "") for p in reader.pages)
                except Exception:
                    text = ""
        elif ext == ".docx":
            try:
                from docx import Document

                d = Document(str(file_path))
                paras = []
                for p in d.paragraphs:
                    if p.text.strip():
                        paras.append(p.text.strip())
                        if (p.style and "Heading" in p.style.name) and len(p.text.strip()) <= 80:
                            headings.append(p.text.strip())
                text = "\n".join(paras)
            except Exception:
                text = ""
        elif ext in (".pptx", ".potx"):
            try:
                from pptx import Presentation

                prs = Presentation(str(file_path))
                slides_txt = []
                for idx, sld in enumerate(prs.slides, start=1):
                    parts = []
                    for sh in sld.shapes:
                        if sh.has_text_frame and sh.text_frame.text.strip():
                            parts.append(sh.text_frame.text.strip())
                    if parts:
                        slides_txt.append(f"[Slide {idx}] " + " | ".join(parts))
                text = "\n".join(slides_txt)
            except Exception:
                text = ""

        lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
        chunks = [text[i : i + 3000] for i in range(0, min(len(text), 15000), 3000)] if text else []

        return {
            "filename": file_path.name,
            "text": text,
            "lines": lines,
            "headings": headings,
            "chunks": chunks,
            "tables": [],
            "references": [],
        }


def _set_progress(db: Session, project: Project, pct: int, step: str, status: str = "processing") -> None:
    project.progress_pct = pct
    project.progress_step = step
    project.status = status
    db.add(project)
    db.commit()


def _resolve_template(db: Session, project: Project) -> Template:
    template = db.query(Template).filter(Template.id == project.template_id).first()
    if not template:
        template = db.query(Template).first()
    return template


def _get_or_create_brief(
    project: Project, template: Template, new_look: bool = False, lock_theme: bool = False
) -> Optional[Dict[str, Any]]:
    """
    Built-in templates get a unique design brief per deck.
    User-uploaded templates keep their own branding (fonts/colors/logos), so no brief.
    """
    if not template.is_builtin:
        return None

    saved = None if new_look else load_project_brief(project.id)
    if saved and (lock_theme or saved.get("template_id") == template.id):
        return saved

    brief = create_design_brief(
        user_id=project.user_id,
        topic=project.topic or project.title or "",
        audience=project.audience or "",
        tone=project.tone or "",
        template_id=template.id,
    )
    save_project_brief(project.id, brief)
    return brief


def rebuild_project_deck_files(
    db: Session, project: Project, lock_theme: bool = False, new_look: bool = False
) -> Path:
    template = _resolve_template(db, project)
    tpl_path = Path(template.file_path)
    brief = _get_or_create_brief(project, template, new_look=new_look, lock_theme=lock_theme)

    slides_sorted = sorted(list(project.slides or []), key=lambda s: s.position)
    slides_spec_for_render: List[Dict[str, Any]] = []

    for s_obj in slides_sorted:
        img_path_str: Optional[str] = None
        if getattr(s_obj, "asset", None) and getattr(s_obj.asset, "file_path", None):
            candidate = Path(s_obj.asset.file_path)
            if candidate.exists():
                img_path_str = str(candidate)

        slides_spec_for_render.append(
            {
                "eyebrow": getattr(s_obj, "eyebrow", "") or "",
                "layout_type": s_obj.layout_type,
                "title": s_obj.title,
                "subtitle": s_obj.subtitle or "",
                "bullets": s_obj.bullets or [],
                "right_bullets": getattr(s_obj, "right_bullets", None) or [],
                "table_data": getattr(s_obj, "table_data", None),
                "chart_data": getattr(s_obj, "chart_data", None),
                "diagram_data": getattr(s_obj, "diagram_data", None),
                "speaker_notes": getattr(s_obj, "speaker_notes", "") or "",
                "image_path": img_path_str,
                "image_attribution": getattr(s_obj, "image_attribution", "") or "",
                "source_attribution": getattr(s_obj, "source_attribution", "") or "",
            }
        )

    if brief:
        theme_colors = brief_to_theme_colors(brief)
    else:
        theme_colors = dict(getattr(template, "theme_colors", None) or {})
        theme_colors.setdefault("shape_style", "rounded")
    out_dir = STORAGE_PATH / "exports" / project.id
    out_dir.mkdir(parents=True, exist_ok=True)
    pptx_out = out_dir / f"{project.id}_deck.pptx"

    build_presentation_from_template(
        template_path=tpl_path,
        slides_spec=slides_spec_for_render,
        output_pptx_path=pptx_out,
        include_notes=bool(project.include_notes),
        is_builtin_template=bool(template.is_builtin),
        theme_colors=theme_colors,
    )

    if brief:
        apply_design_brief(pptx_out, brief, layout_types=[s["layout_type"] or "" for s in slides_spec_for_render])

    pdf_out, png_paths = render_pptx_to_pdf_and_images(pptx_out, out_dir / "previews")
    project.latest_pptx_path = str(pptx_out)
    project.latest_pdf_path = str(pdf_out) if pdf_out and pdf_out.exists() else None

    for idx, s_obj in enumerate(slides_sorted):
        if idx < len(png_paths):
            s_obj.preview_image_path = str(png_paths[idx])
            db.add(s_obj)

    db.add(project)
    db.commit()
    return pptx_out


def run_generation_pipeline(
    project_id: str,
    uploaded_doc_paths: List[str],
    uploaded_asset_ids: List[str],
    num_slides: int = 10,
) -> None:
    db: Session = SessionLocal()
    try:
        project = db.query(Project).filter(Project.id == project_id).first()
        if not project:
            return

        _set_progress(db, project, 12, "Parsing source documents...")

        parsed_docs: List[Dict[str, Any]] = []
        doc_names: List[str] = []
        for dp_str in uploaded_doc_paths:
            dp = Path(dp_str)
            if dp.exists():
                parsed = parse_document(dp)
                parsed_docs.append(parsed)
                doc_names.append(parsed["filename"])

        _set_progress(db, project, 32, "Synthesizing topic & source insights...")
        merged_summary = summarize_documents(parsed_docs) if parsed_docs else ""

        _set_progress(db, project, 45, "Inventing a unique visual identity...")
        topic_text = project.topic or project.title
        brief = _get_or_create_brief(project, _resolve_template(db, project), new_look=True)

        _set_progress(db, project, 52, "Designing unique slide sequence...")
        outline = generate_presentation_outline(
            topic=topic_text,
            merged_summary=merged_summary,
            num_slides=num_slides,
            audience=project.audience or "college students",
            tone=project.tone or "academic",
            language=project.language or "English",
            include_notes=bool(project.include_notes),
            doc_names=doc_names,
            parsed_docs=parsed_docs,
        )

        if not project.title or project.title.startswith("Untitled"):
            project.title = outline.get("deck_title") or topic_text or "Generated Presentation"

        _set_progress(db, project, 68, "Selecting visuals & layouts...")

        # ---- User-uploaded images (kept in the order the user added them) ----
        image_mode = project.image_mode or "both"
        available_assets: List[Asset] = []
        if uploaded_asset_ids and image_mode in ("uploaded", "both"):
            found = {
                a.id: a
                for a in db.query(Asset)
                .filter(Asset.id.in_(uploaded_asset_ids), Asset.user_id == project.user_id)
                .all()
            }
            available_assets = [
                found[i] for i in uploaded_asset_ids if i in found and Path(found[i].file_path).exists()
            ]

        slides_raw = outline.get("slides") or []
        if brief and slides_raw and str(slides_raw[0].get("layout_type", "")).startswith("title"):
            slides_raw[0]["layout_type"] = brief["cover_style"]

        # Layouts that can actually display an image
        image_layouts = (
            "title",
            "title_dark_hero",
            "title_split_band",
            "editorial_split",
            "feature_list",
            "image_text",
        )

        # Put the user's images on the slides that can show one, in order.
        # Extra images stay in the Asset Library and can be attached from the editor.
        image_slide_idxs = [
            i for i, sr in enumerate(slides_raw) if str(sr.get("layout_type", "editorial_split")) in image_layouts
        ]
        user_image_for_slide: Dict[int, Asset] = {
            slide_i: asset for slide_i, asset in zip(image_slide_idxs, available_assets)
        }

        for idx, s_raw in enumerate(slides_raw):
            ltype = s_raw.get("layout_type", "editorial_split")
            kw = s_raw.get("image_keyword") or s_raw.get("title") or project.title
            chosen_asset: Optional[Asset] = None

            needs_image = ltype in image_layouts

            if idx in user_image_for_slide:
                chosen_asset = user_image_for_slide[idx]
            elif needs_image and image_mode in ("web", "both"):
                fetched = fetch_web_image(kw)
                if fetched:
                    chosen_asset = Asset(
                        user_id=project.user_id,
                        project_id=project.id,
                        filename=fetched["filename"],
                        file_path=fetched["file_path"],
                        source_type=fetched.get("source_type", "web"),
                        source_url=fetched.get("source_url", ""),
                        attribution=fetched.get("attribution", ""),
                        width=fetched.get("width", 0),
                        height=fetched.get("height", 0),
                    )
                    db.add(chosen_asset)
                    db.flush()

            slide_kwargs: Dict[str, Any] = {
                "project_id": project.id,
                "position": idx,
                "layout_type": ltype,
                "title": s_raw.get("title", f"Slide {idx + 1}"),
                "subtitle": s_raw.get("subtitle", ""),
                "bullets": s_raw.get("bullets") or [],
                "right_bullets": s_raw.get("right_bullets") or [],
                "table_data": s_raw.get("table_data"),
                "speaker_notes": s_raw.get("speaker_notes", ""),
                "image_keyword": kw,
                "asset_id": chosen_asset.id if chosen_asset else None,
                "source_attribution": s_raw.get("source_attribution", ""),
                "is_ai_generated": bool(s_raw.get("is_ai_generated", not parsed_docs)),
            }
            if hasattr(Slide, "eyebrow"):
                slide_kwargs["eyebrow"] = s_raw.get("eyebrow", "")
            if hasattr(Slide, "chart_data"):
                slide_kwargs["chart_data"] = s_raw.get("chart_data")
            if hasattr(Slide, "diagram_data"):
                slide_kwargs["diagram_data"] = s_raw.get("diagram_data")
            if hasattr(Slide, "image_attribution") and chosen_asset:
                slide_kwargs["image_attribution"] = chosen_asset.attribution or ""

            db.add(Slide(**slide_kwargs))

        db.commit()
        db.refresh(project)

        _set_progress(db, project, 85, "Rendering PowerPoint & slide previews...")
        pptx_out = rebuild_project_deck_files(db, project)

        if pptx_out.exists():
            db.add(
                ExportHistory(
                    project_id=project.id,
                    format="pptx",
                    file_path=str(pptx_out),
                    file_size_bytes=pptx_out.stat().st_size,
                )
            )

        project.status = "ready"
        project.progress_pct = 100
        project.progress_step = "Complete"
        db.add(project)
        db.commit()

    except Exception as exc:
        db.rollback()
        proj = db.query(Project).filter(Project.id == project_id).first()
        if proj:
            proj.status = "failed"
            proj.error_message = str(exc)
            db.add(proj)
            db.commit()
        raise
    finally:
        db.close()