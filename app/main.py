import hashlib
import shutil
import uuid
from datetime import datetime, timedelta
from pathlib import Path
from typing import List, Optional

from fastapi import (
    BackgroundTasks,
    Depends,
    FastAPI,
    File,
    Form,
    HTTPException,
    Request,
    UploadFile,
)
from fastapi.responses import FileResponse, HTMLResponse, RedirectResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates
from PIL import Image
from sqlalchemy.orm import Session
from starlette.middleware.sessions import SessionMiddleware

from app.config import (
    ASSETS_DIR,
    STORAGE_PATH,
    TEMPLATES_STORAGE_DIR,
    UPLOADS_DIR,
    settings,
)
from app.database import Base, SessionLocal, engine, get_db
from app.models import Asset, ExportHistory, Project, Slide, Template, User
from app.schemas import (
    AIActionRequest,
    ChangeTemplateRequest,
    ProjectRenameRequest,
    ReorderRequest,
    SlideCreate,
    SlideUpdate,
)
from app.services.builtin_templates import ensure_builtin_templates
from app.services.image_service import fetch_web_image
from app.services.llm_service import transform_slide_with_ai
from app.services.pipeline import rebuild_project_deck_files, run_generation_pipeline
from app.services.template_engine import inspect_template_layouts, render_pptx_to_pdf_and_images

app = FastAPI(title="Slidora — AI Presentation Generator")
app.add_middleware(SessionMiddleware, secret_key=settings.APP_SECRET_KEY)

BASE_DIR = Path(__file__).resolve().parent.parent
app.mount("/static", StaticFiles(directory=str(BASE_DIR / "static")), name="static")
app.mount("/storage", StaticFiles(directory=str(STORAGE_PATH)), name="storage")
templates = Jinja2Templates(directory=str(BASE_DIR / "templates"))


def _hash_pw(pw: str) -> str:
    return hashlib.sha256(f"slidora::{pw}".encode()).hexdigest()


def purge_expired_trash(db: Session) -> None:
    cutoff = datetime.utcnow() - timedelta(days=settings.TRASH_RETENTION_DAYS)
    expired_projects = db.query(Project).filter(Project.deleted_at.isnot(None), Project.deleted_at < cutoff).all()
    for p in expired_projects:
        db.delete(p)
    expired_assets = db.query(Asset).filter(Asset.deleted_at.isnot(None), Asset.deleted_at < cutoff).all()
    for a in expired_assets:
        try:
            Path(a.file_path).unlink(missing_ok=True)
        except Exception:
            pass
        db.delete(a)
    if expired_projects or expired_assets:
        db.commit()


@app.on_event("startup")
def on_startup():
    Base.metadata.create_all(bind=engine)
    db = SessionLocal()
    try:
        ensure_builtin_templates(db)
        purge_expired_trash(db)
        demo = db.query(User).filter(User.email == "demo@slidora.ai").first()
        if not demo:
            demo = User(
                email="demo@slidora.ai",
                name="Alex Rivera",
                password_hash=_hash_pw("slidora123"),
                preferences={"theme": "light"},
            )
            db.add(demo)
            db.commit()
    finally:
        db.close()


def get_current_user(request: Request, db: Session = Depends(get_db)) -> Optional[User]:
    uid = request.session.get("user_id")
    if uid:
        user = db.query(User).filter(User.id == uid).first()
        if user:
            return user
    return None


def require_user(request: Request, db: Session = Depends(get_db)) -> User:
    user = get_current_user(request, db)
    if not user:
        demo = db.query(User).filter(User.email == "demo@slidora.ai").first()
        if demo:
            request.session["user_id"] = demo.id
            return demo
        raise HTTPException(status_code=401, detail="Not authenticated")
    return user


def _rel_storage_url(abs_path: Optional[str]) -> str:
    if not abs_path:
        return ""
    try:
        rel = Path(abs_path).resolve().relative_to(STORAGE_PATH)
        return f"/storage/{rel.as_posix()}"
    except Exception:
        return ""


templates.env.globals["storage_url"] = _rel_storage_url


@app.get("/", response_class=HTMLResponse)
def landing_page(request: Request, db: Session = Depends(get_db)):
    user = get_current_user(request, db)
    builtin_templates = db.query(Template).filter(Template.is_builtin == True).limit(6).all()
    return templates.TemplateResponse(
        "landing.html",
        {"request": request, "user": user, "templates": builtin_templates},
    )


@app.get("/login", response_class=HTMLResponse)
def login_page(request: Request):
    return templates.TemplateResponse("login.html", {"request": request, "error": None})


@app.post("/login")
def login_submit(
    request: Request,
    email: str = Form(...),
    password: str = Form(...),
    name: str = Form(""),
    mode: str = Form("login"),
    db: Session = Depends(get_db),
):
    email_clean = email.strip().lower()
    user = db.query(User).filter(User.email == email_clean).first()
    if mode == "register":
        if user:
            return templates.TemplateResponse(
                "login.html", {"request": request, "error": "Account already exists. Please sign in."}
            )
        user = User(
            email=email_clean,
            name=name.strip() or email_clean.split("@")[0].title(),
            password_hash=_hash_pw(password),
        )
        db.add(user)
        db.commit()
    else:
        if not user or user.password_hash != _hash_pw(password):
            return templates.TemplateResponse(
                "login.html", {"request": request, "error": "Invalid email or password."}
            )
    request.session["user_id"] = user.id
    return RedirectResponse(url="/dashboard", status_code=303)


@app.post("/auth/demo")
def demo_login(request: Request, db: Session = Depends(get_db)):
    demo = db.query(User).filter(User.email == "demo@slidora.ai").first()
    if demo:
        request.session["user_id"] = demo.id
    return RedirectResponse(url="/dashboard", status_code=303)


@app.get("/logout")
def logout(request: Request):
    request.session.clear()
    return RedirectResponse(url="/", status_code=303)


@app.get("/dashboard", response_class=HTMLResponse)
def dashboard_page(
    request: Request,
    q: str = "",
    sort: str = "updated",
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    query = db.query(Project).filter(Project.user_id == user.id, Project.deleted_at.is_(None))
    if q.strip():
        query = query.filter(Project.title.ilike(f"%{q.strip()}%"))
    if sort == "title":
        query = query.order_by(Project.title.asc())
    else:
        query = query.order_by(Project.updated_at.desc())
    projects = query.all()
    trash_count = (
        db.query(Project).filter(Project.user_id == user.id, Project.deleted_at.isnot(None)).count()
    )
    return templates.TemplateResponse(
        "dashboard.html",
        {
            "request": request,
            "user": user,
            "projects": projects,
            "q": q,
            "sort": sort,
            "trash_count": trash_count,
            "active_nav": "dashboard",
        },
    )


@app.get("/create", response_class=HTMLResponse)
def create_page(
    request: Request,
    template_id: str = "",
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    all_templates = (
        db.query(Template)
        .filter((Template.is_builtin == True) | (Template.user_id == user.id))
        .order_by(Template.is_builtin.asc(), Template.created_at.desc())
        .all()
    )
    user_assets = (
        db.query(Asset)
        .filter(Asset.user_id == user.id, Asset.deleted_at.is_(None), Asset.source_type == "uploaded")
        .order_by(Asset.created_at.desc())
        .all()
    )
    return templates.TemplateResponse(
        "create.html",
        {
            "request": request,
            "user": user,
            "templates": all_templates,
            "selected_template_id": template_id,
            "user_assets": user_assets,
            "active_nav": "create",
        },
    )


@app.get("/templates", response_class=HTMLResponse)
def templates_gallery_page(
    request: Request,
    category: str = "",
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    q = db.query(Template).filter((Template.is_builtin == True) | (Template.user_id == user.id))
    if category:
        q = q.filter(Template.category == category)
    items = q.order_by(Template.is_builtin.asc(), Template.created_at.desc()).all()
    categories = sorted(list({t.category for t in db.query(Template).all() if t.category}))
    return templates.TemplateResponse(
        "templates_gallery.html",
        {
            "request": request,
            "user": user,
            "templates": items,
            "categories": categories,
            "selected_category": category,
            "active_nav": "templates",
        },
    )


@app.get("/assets", response_class=HTMLResponse)
def asset_library_page(
    request: Request,
    source_type: str = "",
    q: str = "",
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    query = db.query(Asset).filter(Asset.user_id == user.id, Asset.deleted_at.is_(None))
    if source_type in ("uploaded", "web", "extracted"):
        query = query.filter(Asset.source_type == source_type)
    if q.strip():
        query = query.filter(
            (Asset.filename.ilike(f"%{q.strip()}%")) | (Asset.attribution.ilike(f"%{q.strip()}%"))
        )
    assets = query.order_by(Asset.created_at.desc()).all()
    return templates.TemplateResponse(
        "assets.html",
        {
            "request": request,
            "user": user,
            "assets": assets,
            "source_type": source_type,
            "q": q,
            "active_nav": "assets",
        },
    )


@app.get("/trash", response_class=HTMLResponse)
def trash_page(
    request: Request,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    deleted_projects = (
        db.query(Project)
        .filter(Project.user_id == user.id, Project.deleted_at.isnot(None))
        .order_by(Project.deleted_at.desc())
        .all()
    )
    deleted_assets = (
        db.query(Asset)
        .filter(Asset.user_id == user.id, Asset.deleted_at.isnot(None))
        .order_by(Asset.deleted_at.desc())
        .all()
    )
    return templates.TemplateResponse(
        "trash.html",
        {
            "request": request,
            "user": user,
            "deleted_projects": deleted_projects,
            "deleted_assets": deleted_assets,
            "retention_days": settings.TRASH_RETENTION_DAYS,
            "active_nav": "trash",
        },
    )


@app.get("/settings", response_class=HTMLResponse)
def settings_page(
    request: Request,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    return templates.TemplateResponse(
        "settings.html",
        {
            "request": request,
            "user": user,
            "has_claude": bool(settings.ANTHROPIC_API_KEY and not settings.ANTHROPIC_API_KEY.startswith("sk-ant-xxx")),
            "has_google_cse": bool(settings.GOOGLE_CSE_API_KEY),
            "has_unsplash": bool(settings.UNSPLASH_ACCESS_KEY),
            "has_pexels": bool(settings.PEXELS_API_KEY),
            "active_nav": "settings",
        },
    )


@app.get("/projects/{project_id}/editor", response_class=HTMLResponse)
def editor_page(
    project_id: str,
    request: Request,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    project = (
        db.query(Project)
        .filter(Project.id == project_id, Project.user_id == user.id, Project.deleted_at.is_(None))
        .first()
    )
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")

    all_templates = (
        db.query(Template)
        .filter((Template.is_builtin == True) | (Template.user_id == user.id))
        .all()
    )
    assets = (
        db.query(Asset)
        .filter(Asset.user_id == user.id, Asset.deleted_at.is_(None))
        .order_by(Asset.created_at.desc())
        .all()
    )
    exports = (
        db.query(ExportHistory)
        .filter(ExportHistory.project_id == project.id)
        .order_by(ExportHistory.created_at.desc())
        .limit(10)
        .all()
    )
    return templates.TemplateResponse(
        "editor.html",
        {
            "request": request,
            "user": user,
            "project": project,
            "templates": all_templates,
            "assets": assets,
            "exports": exports,
            "active_nav": "dashboard",
        },
    )


@app.post("/api/templates/upload")
async def upload_custom_template(
    file: UploadFile = File(...),
    name: str = Form(""),
    category: str = Form("Custom Uploaded"),
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    ext = Path(file.filename or "").suffix.lower()
    if ext not in (".pptx", ".potx"):
        raise HTTPException(status_code=400, detail="Only .pptx or .potx files are supported.")

    tid = str(uuid.uuid4())
    user_tpl_dir = TEMPLATES_STORAGE_DIR / user.id
    user_tpl_dir.mkdir(parents=True, exist_ok=True)
    saved_path = user_tpl_dir / f"{tid}{ext}"
    saved_path.write_bytes(await file.read())

    inspect_path = saved_path
    if ext == ".potx":
        pptx_copy = user_tpl_dir / f"{tid}.pptx"
        shutil.copy(saved_path, pptx_copy)
        inspect_path = pptx_copy

    layouts_meta = inspect_template_layouts(inspect_path)
    _, preview_imgs = render_pptx_to_pdf_and_images(inspect_path, user_tpl_dir)
    thumb_path = str(preview_imgs[0]) if preview_imgs else None

    tpl = Template(
        id=tid,
        user_id=user.id,
        name=name.strip() or Path(file.filename or "Custom Template").stem,
        category=category,
        description=f"Custom template ({len(layouts_meta)} detected layouts)",
        is_builtin=False,
        file_path=str(inspect_path),
        thumbnail_path=thumb_path,
        layouts_meta=layouts_meta,
    )
    db.add(tpl)
    db.commit()
    db.refresh(tpl)
    return {
        "id": tpl.id,
        "name": tpl.name,
        "layouts_count": len(layouts_meta),
        "thumbnail_url": _rel_storage_url(tpl.thumbnail_path),
    }


@app.post("/api/assets/upload")
async def upload_asset_images(
    files: List[UploadFile] = File(...),
    tags: str = Form(""),
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    tag_list = [t.strip() for t in tags.split(",") if t.strip()]
    created = []
    for f in files:
        ext = Path(f.filename or "").suffix.lower()
        if ext not in (".png", ".jpg", ".jpeg", ".webp", ".gif"):
            continue
        raw = await f.read()
        aid = str(uuid.uuid4())
        fname = f"user_{aid[:10]}{ext}"
        fpath = ASSETS_DIR / fname
        fpath.write_bytes(raw)
        try:
            with Image.open(fpath) as im:
                w, h = im.size
        except Exception:
            w, h = 0, 0

        asset = Asset(
            id=aid,
            user_id=user.id,
            filename=f.filename or fname,
            file_path=str(fpath),
            source_type="uploaded",
            source_url="user://upload",
            attribution=f"Uploaded by {user.name}",
            tags=tag_list or ["uploaded"],
            width=w,
            height=h,
        )
        db.add(asset)
        db.flush()
        created.append(
            {
                "id": asset.id,
                "filename": asset.filename,
                "url": _rel_storage_url(asset.file_path),
                "source_type": asset.source_type,
            }
        )
    db.commit()
    return {"assets": created}


@app.delete("/api/assets/{asset_id}")
def soft_delete_asset(asset_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)):
    asset = db.query(Asset).filter(Asset.id == asset_id, Asset.user_id == user.id).first()
    if not asset:
        raise HTTPException(status_code=404, detail="Asset not found")
    asset.deleted_at = datetime.utcnow()
    db.commit()
    return {"status": "trashed"}


@app.post("/api/assets/{asset_id}/restore")
def restore_asset(asset_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)):
    asset = db.query(Asset).filter(Asset.id == asset_id, Asset.user_id == user.id).first()
    if not asset:
        raise HTTPException(status_code=404, detail="Asset not found")
    asset.deleted_at = None
    db.commit()
    return {"status": "restored"}


@app.delete("/api/assets/{asset_id}/permanent")
def permanent_delete_asset(asset_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)):
    asset = db.query(Asset).filter(Asset.id == asset_id, Asset.user_id == user.id).first()
    if not asset:
        raise HTTPException(status_code=404, detail="Asset not found")
    try:
        Path(asset.file_path).unlink(missing_ok=True)
    except Exception:
        pass
    db.delete(asset)
    db.commit()
    return {"status": "deleted"}


@app.post("/api/projects/generate")
async def create_and_generate_project(
    background_tasks: BackgroundTasks,
    title: str = Form(""),
    topic: str = Form(""),
    num_slides: int = Form(10),
    audience: str = Form("college students"),
    tone: str = Form("academic"),
    language: str = Form("English"),
    include_notes: bool = Form(True),
    template_id: str = Form(""),
    image_mode: str = Form("both"),
    selected_asset_ids: str = Form(""),
    documents: List[UploadFile] = File(default=[]),
    custom_images: List[UploadFile] = File(default=[]),
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    valid_docs = [d for d in documents if d.filename]
    if len(valid_docs) > 10:
        raise HTTPException(status_code=400, detail="Maximum 10 source files allowed.")
    if not valid_docs and not topic.strip():
        raise HTTPException(status_code=400, detail="Please upload at least one file or enter a topic.")

    num_slides = max(5, min(30, num_slides))
    if not template_id:
        first_tpl = db.query(Template).filter(Template.is_builtin == True).first()
        template_id = first_tpl.id if first_tpl else None

    proj_id = str(uuid.uuid4())
    proj_upload_dir = UPLOADS_DIR / proj_id
    proj_upload_dir.mkdir(parents=True, exist_ok=True)

    saved_doc_paths: List[str] = []
    source_names: List[str] = []
    for doc in valid_docs:
        ext = Path(doc.filename).suffix.lower()
        if ext not in (".pdf", ".pptx", ".potx", ".docx", ".txt"):
            continue
        dest = proj_upload_dir / doc.filename
        dest.write_bytes(await doc.read())
        saved_doc_paths.append(str(dest))
        source_names.append(doc.filename)

    # CHANGED: user-uploaded images (max 20), order preserved
    asset_ids: List[str] = [a.strip() for a in selected_asset_ids.split(",") if a.strip()]
    valid_images = [i for i in custom_images if i.filename][:20]
    for img_file in valid_images:
        ext = Path(img_file.filename).suffix.lower()
        if ext not in (".png", ".jpg", ".jpeg", ".webp"):
            continue
        aid = str(uuid.uuid4())
        fname = f"user_{aid[:10]}{ext}"
        fpath = ASSETS_DIR / fname
        fpath.write_bytes(await img_file.read())
        try:
            with Image.open(fpath) as im:
                w, h = im.size
        except Exception:
            w, h = 0, 0
        asset = Asset(
            id=aid,
            user_id=user.id,
            project_id=proj_id,
            filename=img_file.filename,
            file_path=str(fpath),
            source_type="uploaded",
            source_url="user://upload",
            attribution=f"Uploaded by {user.name}",
            tags=["uploaded", "project"],
            width=w,
            height=h,
        )
        db.add(asset)
        asset_ids.append(aid)

    project = Project(
        id=proj_id,
        user_id=user.id,
        template_id=template_id,
        title=title.strip() or (topic.strip()[:80] if topic.strip() else "Untitled Presentation"),
        topic=topic.strip(),
        mode="files" if saved_doc_paths else "topic",
        audience=audience,
        tone=tone,
        language=language,
        include_notes=include_notes,
        image_mode=image_mode,
        status="processing",
        progress_step="Queued for document parsing...",
        progress_pct=5,
        source_files=source_names,
    )
    db.add(project)
    db.commit()

    background_tasks.add_task(
        run_generation_pipeline,
        project_id=proj_id,
        uploaded_doc_paths=saved_doc_paths,
        uploaded_asset_ids=asset_ids,
        num_slides=num_slides,
    )

    return {"project_id": proj_id, "status": "processing"}


@app.get("/api/projects/{project_id}/status")
def project_status(project_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)):
    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")
    return {
        "id": project.id,
        "status": project.status,
        "progress_step": project.progress_step,
        "progress_pct": project.progress_pct,
        "error_message": project.error_message,
    }


@app.post("/api/projects/{project_id}/rename")
def rename_project(
    project_id: str,
    payload: ProjectRenameRequest,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")
    project.title = payload.title.strip() or project.title
    db.commit()
    return {"id": project.id, "title": project.title}


@app.post("/api/projects/{project_id}/duplicate")
def duplicate_project(project_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)):
    src = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not src:
        raise HTTPException(status_code=404, detail="Project not found")
    copy_proj = Project(
        user_id=user.id,
        template_id=src.template_id,
        title=f"{src.title} (Copy)",
        topic=src.topic,
        mode=src.mode,
        audience=src.audience,
        tone=src.tone,
        language=src.language,
        include_notes=src.include_notes,
        image_mode=src.image_mode,
        status="ready",
        progress_step="Complete",
        progress_pct=100,
        source_files=list(src.source_files or []),
    )
    db.add(copy_proj)
    db.flush()
    for s in src.slides:
        db.add(
            Slide(
                project_id=copy_proj.id,
                position=s.position,
                layout_type=s.layout_type,
                layout_index=s.layout_index,
                title=s.title,
                subtitle=s.subtitle,
                bullets=list(s.bullets or []),
                right_bullets=list(s.right_bullets or []),
                table_data=s.table_data,
                speaker_notes=s.speaker_notes,
                image_keyword=s.image_keyword,
                asset_id=s.asset_id,
                source_attribution=s.source_attribution,
                is_ai_generated=s.is_ai_generated,
            )
        )
    db.commit()
    rebuild_project_deck_files(db, copy_proj)
    return {"id": copy_proj.id, "title": copy_proj.title}


@app.delete("/api/projects/{project_id}")
def soft_delete_project(project_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)):
    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")
    project.deleted_at = datetime.utcnow()
    db.commit()
    return {"status": "trashed"}


@app.post("/api/projects/{project_id}/restore")
def restore_project(project_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)):
    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")
    project.deleted_at = None
    db.commit()
    return {"status": "restored"}


@app.delete("/api/projects/{project_id}/permanent")
def permanent_delete_project(
    project_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)
):
    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")
    db.delete(project)
    db.commit()
    return {"status": "deleted"}


@app.post("/api/trash/empty")
def empty_trash(db: Session = Depends(get_db), user: User = Depends(require_user)):
    for p in db.query(Project).filter(Project.user_id == user.id, Project.deleted_at.isnot(None)).all():
        db.delete(p)
    for a in db.query(Asset).filter(Asset.user_id == user.id, Asset.deleted_at.isnot(None)).all():
        try:
            Path(a.file_path).unlink(missing_ok=True)
        except Exception:
            pass
        db.delete(a)
    db.commit()
    return {"status": "emptied"}


@app.post("/api/projects/{project_id}/change-template")
def change_project_template(
    project_id: str,
    payload: ChangeTemplateRequest,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    tpl = db.query(Template).filter(Template.id == payload.template_id).first()
    if not project or not tpl:
        raise HTTPException(status_code=404, detail="Project or template not found")
    project.template_id = tpl.id
    for s in project.slides:
        s.layout_index = None
    db.commit()
    rebuild_project_deck_files(db, project)
    return {"status": "updated", "template_name": tpl.name}


@app.post("/api/projects/{project_id}/slides")
def add_slide(
    project_id: str,
    payload: SlideCreate,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")
    pos = payload.position if payload.position is not None else len(project.slides)
    slide = Slide(
        project_id=project.id,
        position=pos,
        layout_type=payload.layout_type,
        title=payload.title,
        subtitle=payload.subtitle,
        bullets=payload.bullets,
        speaker_notes=payload.speaker_notes,
        image_keyword=payload.image_keyword,
    )
    db.add(slide)
    db.commit()
    for idx, s in enumerate(
        db.query(Slide).filter(Slide.project_id == project.id).order_by(Slide.position.asc(), Slide.updated_at.desc()).all()
    ):
        s.position = idx
    db.commit()
    rebuild_project_deck_files(db, project)
    return {"id": slide.id}


@app.patch("/api/slides/{slide_id}")
def update_slide(
    slide_id: str,
    payload: SlideUpdate,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    slide = db.query(Slide).filter(Slide.id == slide_id).first()
    if not slide or slide.project.user_id != user.id:
        raise HTTPException(status_code=404, detail="Slide not found")

    data = payload.model_dump(exclude_unset=True)
    for k, v in data.items():
        setattr(slide, k, v)
    db.commit()
    rebuild_project_deck_files(db, slide.project)
    return {
        "id": slide.id,
        "preview_url": _rel_storage_url(slide.preview_image_path),
    }


@app.delete("/api/slides/{slide_id}")
def delete_slide(slide_id: str, db: Session = Depends(get_db), user: User = Depends(require_user)):
    slide = db.query(Slide).filter(Slide.id == slide_id).first()
    if not slide or slide.project.user_id != user.id:
        raise HTTPException(status_code=404, detail="Slide not found")
    project = slide.project
    db.delete(slide)
    db.commit()
    for idx, s in enumerate(
        db.query(Slide).filter(Slide.project_id == project.id).order_by(Slide.position.asc()).all()
    ):
        s.position = idx
    db.commit()
    rebuild_project_deck_files(db, project)
    return {"status": "deleted"}


@app.post("/api/projects/{project_id}/reorder")
def reorder_slides(
    project_id: str,
    payload: ReorderRequest,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")
    slide_map = {s.id: s for s in project.slides}
    for idx, sid in enumerate(payload.slide_ids):
        if sid in slide_map:
            slide_map[sid].position = idx
    db.commit()
    rebuild_project_deck_files(db, project)
    return {"status": "reordered"}


@app.post("/api/slides/{slide_id}/ai-action")
def run_slide_ai_action(
    slide_id: str,
    payload: AIActionRequest,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    slide = db.query(Slide).filter(Slide.id == slide_id).first()
    if not slide or slide.project.user_id != user.id:
        raise HTTPException(status_code=404, detail="Slide not found")

    project = slide.project
    if payload.action == "regenerate_image":
        kw = slide.image_keyword or slide.title or project.topic
        fetched = fetch_web_image(kw)
        if fetched:
            asset = Asset(
                user_id=user.id,
                project_id=project.id,
                filename=fetched["filename"],
                file_path=fetched["file_path"],
                source_type="web",
                source_url=fetched.get("source_url", ""),
                attribution=fetched.get("attribution", ""),
                tags=[kw[:30], "regenerated"],
                width=fetched.get("width", 0),
                height=fetched.get("height", 0),
            )
            db.add(asset)
            db.flush()
            slide.asset_id = asset.id
            db.commit()
            rebuild_project_deck_files(db, project)
            return {"status": "image_regenerated", "asset_id": asset.id}

    updated = transform_slide_with_ai(
        slide_data={
            "title": slide.title,
            "subtitle": slide.subtitle,
            "bullets": slide.bullets or [],
            "right_bullets": slide.right_bullets or [],
            "speaker_notes": slide.speaker_notes,
            "image_keyword": slide.image_keyword,
        },
        action=payload.action,
        tone=project.tone,
        audience=project.audience,
    )
    slide.title = updated["title"]
    slide.subtitle = updated["subtitle"]
    slide.bullets = updated["bullets"]
    slide.right_bullets = updated["right_bullets"]
    slide.speaker_notes = updated["speaker_notes"]
    slide.image_keyword = updated["image_keyword"]
    db.commit()
    rebuild_project_deck_files(db, project)
    return {"status": "updated"}


@app.get("/api/projects/{project_id}/export/{fmt}")
def export_project(
    project_id: str,
    fmt: str,
    db: Session = Depends(get_db),
    user: User = Depends(require_user),
):
    fmt = fmt.lower()
    if fmt not in ("pptx", "pdf"):
        raise HTTPException(status_code=400, detail="Format must be pptx or pdf")

    project = db.query(Project).filter(Project.id == project_id, Project.user_id == user.id).first()
    if not project:
        raise HTTPException(status_code=404, detail="Project not found")

    if not project.latest_pptx_path or not Path(project.latest_pptx_path).exists():
        rebuild_project_deck_files(db, project)

    target_path = project.latest_pptx_path if fmt == "pptx" else project.latest_pdf_path
    if not target_path or not Path(target_path).exists():
        raise HTTPException(
            status_code=500,
            detail="PDF conversion requires LibreOffice headless installed on the server. PPTX export is ready.",
        )

    p = Path(target_path)
    safe_name = "".join(c if c.isalnum() or c in (" ", "-", "_") else "_" for c in project.title).strip() or "Slidora_Deck"

    hist = ExportHistory(
        project_id=project.id,
        format=fmt,
        file_path=str(p),
        file_size_bytes=p.stat().st_size,
    )
    db.add(hist)
    db.commit()

    media_type = (
        "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        if fmt == "pptx"
        else "application/pdf"
    )
    return FileResponse(path=str(p), filename=f"{safe_name}.{fmt}", media_type=media_type)