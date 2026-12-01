import uuid
from datetime import datetime
from sqlalchemy import Boolean, Column, DateTime, ForeignKey, Integer, JSON, String, Text
from sqlalchemy.orm import relationship
from app.database import Base


def generate_uuid() -> str:
    return str(uuid.uuid4())


class User(Base):
    __tablename__ = "users"

    id = Column(String(36), primary_key=True, default=generate_uuid)
    email = Column(String(255), unique=True, nullable=False, index=True)
    name = Column(String(255), nullable=False)
    password_hash = Column(String(255), nullable=True)
    google_sub = Column(String(255), nullable=True, unique=True)
    preferences = Column(JSON, default=dict)
    created_at = Column(DateTime, default=datetime.utcnow)

    projects = relationship("Project", back_populates="user", cascade="all, delete-orphan")
    templates = relationship("Template", back_populates="user", cascade="all, delete-orphan")
    assets = relationship("Asset", back_populates="user", cascade="all, delete-orphan")


class Template(Base):
    __tablename__ = "templates"

    id = Column(String(36), primary_key=True, default=generate_uuid)
    user_id = Column(String(36), ForeignKey("users.id"), nullable=True, index=True)
    name = Column(String(255), nullable=False)
    category = Column(String(100), default="General")
    description = Column(Text, default="")
    is_builtin = Column(Boolean, default=False, index=True)
    file_path = Column(String(512), nullable=False)
    thumbnail_path = Column(String(512), nullable=True)
    layouts_meta = Column(JSON, default=list)
    theme_colors = Column(JSON, default=dict)
    created_at = Column(DateTime, default=datetime.utcnow)

    user = relationship("User", back_populates="templates")
    projects = relationship("Project", back_populates="template")


class Project(Base):
    __tablename__ = "projects"

    id = Column(String(36), primary_key=True, default=generate_uuid)
    user_id = Column(String(36), ForeignKey("users.id"), nullable=False, index=True)
    template_id = Column(String(36), ForeignKey("templates.id"), nullable=True)
    title = Column(String(255), nullable=False)
    topic = Column(Text, default="")
    mode = Column(String(50), default="topic")
    audience = Column(String(100), default="college students")
    tone = Column(String(100), default="academic")
    language = Column(String(100), default="English")
    include_notes = Column(Boolean, default=True)
    image_mode = Column(String(50), default="both")
    status = Column(String(50), default="ready")
    progress_step = Column(String(120), default="Ready")
    progress_pct = Column(Integer, default=100)
    error_message = Column(Text, nullable=True)
    source_files = Column(JSON, default=list)
    thumbnail_path = Column(String(512), nullable=True)
    latest_pptx_path = Column(String(512), nullable=True)
    latest_pdf_path = Column(String(512), nullable=True)
    deleted_at = Column(DateTime, nullable=True, index=True)
    created_at = Column(DateTime, default=datetime.utcnow)
    updated_at = Column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    user = relationship("User", back_populates="projects")
    template = relationship("Template", back_populates="projects")
    slides = relationship("Slide", back_populates="project", order_by="Slide.position", cascade="all, delete-orphan")
    exports = relationship("ExportHistory", back_populates="project", cascade="all, delete-orphan")


class Slide(Base):
    __tablename__ = "slides"

    id = Column(String(36), primary_key=True, default=generate_uuid)
    project_id = Column(String(36), ForeignKey("projects.id"), nullable=False, index=True)
    position = Column(Integer, nullable=False, default=0)
    eyebrow = Column(String(150), default="")
    layout_type = Column(String(100), default="title_content")
    layout_index = Column(Integer, nullable=True)
    title = Column(String(500), nullable=False, default="")
    subtitle = Column(String(500), default="")
    bullets = Column(JSON, default=list)
    right_bullets = Column(JSON, default=list)
    table_data = Column(JSON, nullable=True)
    chart_data = Column(JSON, nullable=True)
    diagram_data = Column(JSON, nullable=True)
    speaker_notes = Column(Text, default="")
    image_keyword = Column(String(255), default="")
    asset_id = Column(String(36), ForeignKey("assets.id"), nullable=True)
    source_attribution = Column(String(500), default="")
    is_ai_generated = Column(Boolean, default=False)
    preview_image_path = Column(String(512), nullable=True)
    updated_at = Column(DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    project = relationship("Project", back_populates="slides")
    asset = relationship("Asset")


class Asset(Base):
    __tablename__ = "assets"

    id = Column(String(36), primary_key=True, default=generate_uuid)
    user_id = Column(String(36), ForeignKey("users.id"), nullable=False, index=True)
    project_id = Column(String(36), nullable=True)
    filename = Column(String(255), nullable=False)
    file_path = Column(String(512), nullable=False)
    source_type = Column(String(50), default="uploaded", index=True)
    source_url = Column(String(1024), default="")
    attribution = Column(String(512), default="")
    tags = Column(JSON, default=list)
    width = Column(Integer, default=0)
    height = Column(Integer, default=0)
    deleted_at = Column(DateTime, nullable=True, index=True)
    created_at = Column(DateTime, default=datetime.utcnow)

    user = relationship("User", back_populates="assets")


class ExportHistory(Base):
    __tablename__ = "export_history"

    id = Column(String(36), primary_key=True, default=generate_uuid)
    project_id = Column(String(36), ForeignKey("projects.id"), nullable=False, index=True)
    format = Column(String(20), nullable=False)
    file_path = Column(String(512), nullable=False)
    file_size_bytes = Column(Integer, default=0)
    created_at = Column(DateTime, default=datetime.utcnow)

    project = relationship("Project", back_populates="exports")

