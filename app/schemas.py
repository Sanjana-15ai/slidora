from typing import Any, Dict, List, Optional
from pydantic import BaseModel, Field


class SlideUpdate(BaseModel):
    eyebrow: Optional[str] = None
    title: Optional[str] = None
    subtitle: Optional[str] = None
    layout_type: Optional[str] = None
    layout_index: Optional[int] = None
    bullets: Optional[List[str]] = None
    right_bullets: Optional[List[str]] = None
    table_data: Optional[Dict[str, Any]] = None
    chart_data: Optional[Dict[str, Any]] = None
    diagram_data: Optional[Dict[str, Any]] = None
    speaker_notes: Optional[str] = None
    image_keyword: Optional[str] = None
    asset_id: Optional[str] = None
    source_attribution: Optional[str] = None


class SlideCreate(BaseModel):
    position: Optional[int] = None
    eyebrow: str = "SECTION OVERVIEW"
    layout_type: str = "title_content"
    title: str = "New Slide"
    subtitle: str = ""
    bullets: List[str] = Field(default_factory=lambda: ["Key point one", "Key point two"])
    speaker_notes: str = ""
    image_keyword: str = ""


class ReorderRequest(BaseModel):
    slide_ids: List[str]


class AIActionRequest(BaseModel):
    action: str


class ProjectRenameRequest(BaseModel):
    title: str


class ChangeTemplateRequest(BaseModel):
    template_id: str

