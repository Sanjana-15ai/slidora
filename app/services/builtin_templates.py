from pathlib import Path
from typing import Dict, List

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Inches
from sqlalchemy.orm import Session

from app.config import TEMPLATES_STORAGE_DIR
from app.models import Template
from app.services.template_engine import inspect_template_layouts, render_pptx_to_pdf_and_images

# 55 Built-in Gallery Templates across Academic, Corporate, Tech, Minimal, Creative & Scientific themes
PALETTE_SEEDS = [
    ("Oxford Academic Ivory", "Academic & Research", "#FAF8F5", "#1E293B", "#991B1B", "#334155", "Georgia"),
    ("Swiss Grid Cobalt", "Minimal", "#FFFFFF", "#0F172A", "#2563EB", "#334155", "Calibri"),
    ("Obsidian Neural Cyan", "Dark Tech", "#0B1120", "#F8FAFC", "#38BDF8", "#CBD5E1", "Calibri"),
    ("Apex Executive Emerald", "Corporate", "#F8FAFC", "#0F2942", "#0D9488", "#1E293B", "Calibri"),
    ("Studio Terracotta Sand", "Creative", "#FDF6EC", "#292524", "#C2410C", "#44403C", "Georgia"),
    ("Symposium Research Teal", "Research Poster", "#F1F5F9", "#064E3B", "#059669", "#0F172A", "Calibri"),
    ("Aurora Midnight Indigo", "Modern Gradient", "#131129", "#F5F3FF", "#A78BFA", "#DDD6FE", "Calibri"),
    ("Clinical BioMed Sky", "Academic & Research", "#F0F9FF", "#0C4A6E", "#0284C7", "#1E293B", "Calibri"),
    ("Venture Pitch Amber", "Corporate", "#18181B", "#FAFAFA", "#F59E0B", "#E4E4E7", "Calibri"),
    ("Botanical Sage Moss", "Creative", "#F4F7F4", "#14532D", "#16A34A", "#1F2937", "Georgia"),
    ("Cambridge Royal Navy", "Academic & Research", "#F8FAFC", "#172554", "#1D4ED8", "#1E293B", "Georgia"),
    ("Nordic Frost Minimal", "Minimal", "#F9FAFB", "#111827", "#0284C7", "#374151", "Calibri"),
    ("Cyberpunk Neon Violet", "Dark Tech", "#090D16", "#F8FAFC", "#C084FC", "#CBD5E1", "Calibri"),
    ("McKinsey Consulting Blue", "Corporate", "#FFFFFF", "#0A2540", "#0066CC", "#334155", "Calibri"),
    ("Warm Alabaster Coral", "Creative", "#FFF8F6", "#1C1917", "#E11D48", "#44403C", "Georgia"),
    ("IEEE Engineering Slate", "Research Poster", "#F8FAFC", "#0F172A", "#0369A1", "#334155", "Calibri"),
    ("Deep Space Orion", "Dark Tech", "#070B19", "#F1F5F9", "#60A5FA", "#CBD5E1", "Calibri"),
    ("Harvard Crimson Classic", "Academic & Research", "#FCFBF9", "#1F2937", "#A51C30", "#374151", "Georgia"),
    ("Monochrome Graphite", "Minimal", "#FFFFFF", "#18181B", "#52525B", "#3F3F46", "Calibri"),
    ("FinTech Mint Dark", "Corporate", "#0D1B1E", "#F0FDFA", "#10B981", "#CCFBF1", "Calibri"),
    ("Solaris Gold Horizon", "Creative", "#FFFBEB", "#292524", "#D97706", "#44403C", "Georgia"),
    ("Quantum Lab Indigo", "Research Poster", "#EEF2FF", "#1E1B4B", "#4F46E5", "#312E81", "Calibri"),
    ("Carbon Matrix Green", "Dark Tech", "#0A0F0D", "#ECFDF5", "#22C55E", "#D1FAE5", "Calibri"),
    ("Boardroom Burgundy", "Corporate", "#FAF9F6", "#271A1C", "#881337", "#3F2E32", "Georgia"),
    ("Paperback Editorial", "Minimal", "#FBF9F5", "#1C1917", "#B45309", "#292524", "Georgia"),
    ("MedTech Azure Clean", "Academic & Research", "#F5FAFF", "#082F49", "#0EA5E9", "#1E293B", "Calibri"),
    ("Electric Cobalt Studio", "Modern Gradient", "#0F172A", "#F8FAFC", "#3B82F6", "#E2E8F0", "Calibri"),
    ("Sakura Rose Minimal", "Creative", "#FFF5F7", "#2D1B22", "#DB2777", "#4A2C37", "Georgia"),
    ("Genomics Biotech Mint", "Research Poster", "#F2FBF9", "#064E3B", "#0D9488", "#1E293B", "Calibri"),
    ("Obsidian Crimson Pro", "Dark Tech", "#111115", "#FAFAFA", "#F43F5E", "#D4D4D8", "Calibri"),
    ("Stanford Cardinal Clean", "Academic & Research", "#FAF9F8", "#1F2937", "#8C1515", "#374151", "Georgia"),
    ("Bain Strategy Charcoal", "Corporate", "#FFFFFF", "#111827", "#DC2626", "#374151", "Calibri"),
    ("Arctic Ice Minimal", "Minimal", "#F4F8FB", "#0F172A", "#0284C7", "#334155", "Calibri"),
    ("Tangerine Product Launch", "Creative", "#FFF7ED", "#27272A", "#EA580C", "#3F3F46", "Calibri"),
    ("Aerospace Telemetry Dark", "Dark Tech", "#060D1A", "#F8FAFC", "#06B6D4", "#CBD5E1", "Calibri"),
    ("Nature Journal Clean", "Research Poster", "#FFFFFF", "#1E293B", "#15803D", "#334155", "Georgia"),
    ("Twilight Plum Executive", "Modern Gradient", "#1A1025", "#FAF5FF", "#D946EF", "#E9D5FF", "Calibri"),
    ("MIT Tech Review Style", "Academic & Research", "#F8FAFC", "#09090B", "#E11D48", "#27272A", "Calibri"),
    ("Sandstone Architecture", "Minimal", "#F7F5F0", "#292524", "#78716C", "#44403C", "Georgia"),
    ("Sequoia Capital Pitch", "Corporate", "#F6FBF9", "#052E16", "#16A34A", "#14532D", "Calibri"),
    ("Cobalt Blueprint Tech", "Research Poster", "#EFF6FF", "#1E3A8A", "#2563EB", "#1E40AF", "Calibri"),
    ("Midnight Gold Luxury", "Corporate", "#12100E", "#FEFCE8", "#EAB308", "#FEF08A", "Georgia"),
    ("Lavender Mist Clean", "Minimal", "#FAF8FF", "#1E1B4B", "#7C3AED", "#312E81", "Calibri"),
    ("Oceanic Teal Keynote", "Modern Gradient", "#082026", "#ECFEFF", "#22D3EE", "#CFFAFE", "Calibri"),
    ("Earth & Clay Workshop", "Creative", "#F6F1EB", "#2C221E", "#9A3412", "#43342E", "Georgia"),
    ("Defense & Robotics Slate", "Dark Tech", "#0F1419", "#F1F5F9", "#F97316", "#CBD5E1", "Calibri"),
    ("Lancet Clinical Review", "Academic & Research", "#F8FAFC", "#0F2942", "#0369A1", "#334155", "Georgia"),
    ("Pure White Editorial", "Minimal", "#FFFFFF", "#09090B", "#18181B", "#3F3F46", "Calibri"),
    ("Emerald Forest Summit", "Creative", "#0B1F17", "#ECFDF5", "#34D399", "#A7F3D0", "Calibri"),
    ("Deloitte Impact Green", "Corporate", "#F8FAFC", "#0F172A", "#65A30D", "#334155", "Calibri"),
    ("Astrophysics Deep Indigo", "Research Poster", "#090D24", "#EEF2FF", "#818CF8", "#C7D2FE", "Calibri"),
    ("Warm Ivory Thesis", "Academic & Research", "#FDFBF7", "#1E293B", "#1D4ED8", "#334155", "Georgia"),
    ("Coral Reef Modern", "Creative", "#FFF9F8", "#1F2937", "#F97316", "#374151", "Calibri"),
    ("Titanium Dark Enterprise", "Corporate", "#14171F", "#F8FAFC", "#6366F1", "#CBD5E1", "Calibri"),
    ("Clean Slate Seminar", "Minimal", "#F8FAFC", "#0F172A", "#4F46E5", "#334155", "Calibri"),
]

BUILTIN_SPECS: List[Dict] = [
    {
        "slug": f"tpl_{i+1:02d}_{name.lower().replace(' ', '_').replace('&', 'and')}",
        "name": name,
        "category": cat,
        "description": f"{cat} theme featuring {font} typography, structured insight cards, and high-contrast {accent} accents.",
        "bg": bg,
        "primary": prim,
        "accent": accent,
        "text": txt,
        "font": font,
    }
    for i, (name, cat, bg, prim, accent, txt, font) in enumerate(PALETTE_SEEDS)
]


def _hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _create_pptx_template_file(spec: Dict, out_path: Path) -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    bg_rgb = _hex_to_rgb(spec["bg"])
    prim_rgb = _hex_to_rgb(spec["primary"])
    acc_rgb = _hex_to_rgb(spec["accent"])
    txt_rgb = _hex_to_rgb(spec["text"])
    font_name = spec["font"]

    master = prs.slide_masters[0]
    bg = master.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = bg_rgb

    for layout in prs.slide_layouts:
        for ph in layout.placeholders:
            if ph.has_text_frame:
                p = ph.text_frame.paragraphs[0]
                p.font.name = font_name
                if ph.placeholder_format.idx == 0:
                    p.font.color.rgb = prim_rgb
                    p.font.bold = True
                else:
                    p.font.color.rgb = txt_rgb

    sample_slide = prs.slides.add_slide(prs.slide_layouts[0])
    bar = sample_slide.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(0.14))
    bar.fill.solid()
    bar.fill.fore_color.rgb = acc_rgb
    bar.line.fill.background()

    if sample_slide.shapes.title:
        sample_slide.shapes.title.text = spec["name"]
        for p in sample_slide.shapes.title.text_frame.paragraphs:
            p.font.color.rgb = prim_rgb
            p.font.name = font_name
    if len(sample_slide.placeholders) > 1:
        sample_slide.placeholders[1].text = f"{spec['category']} • Slidora Template"
        for p in sample_slide.placeholders[1].text_frame.paragraphs:
            p.font.color.rgb = acc_rgb
            p.font.name = font_name

    prs.save(str(out_path))
    return out_path


def _generate_template_thumbnail(spec: Dict, thumb_path: Path) -> Path:
    w, h = 640, 360
    img = Image.new("RGB", (w, h), spec["bg"])
    draw = ImageDraw.Draw(img)

    draw.rectangle([0, 0, w, 12], fill=spec["accent"])
    draw.rectangle([42, 64, 110, 72], fill=spec["accent"])

    try:
        f_title = ImageFont.truetype("arialbd.ttf", 24)
        f_sub = ImageFont.truetype("arial.ttf", 14)
        f_chip = ImageFont.truetype("arialbd.ttf", 11)
    except Exception:
        f_title = f_sub = f_chip = ImageFont.load_default()

    draw.text((42, 86), spec["name"], fill=spec["primary"], font=f_title)
    draw.text((42, 122), spec["category"].upper(), fill=spec["accent"], font=f_chip)

    # 3 mini preview cards matching editorial layout
    for i in range(3):
        cx = 42 + i * 190
        draw.rounded_rectangle([cx, 165, cx + 172, 305], radius=8, outline=spec["accent"], width=2)
        draw.rectangle([cx + 16, 184, cx + 56, 190], fill=spec["accent"])
        draw.rectangle([cx + 16, 206, cx + 140, 214], fill=spec["primary"])
        draw.rectangle([cx + 16, 228, cx + 150, 234], fill=spec["text"])
        draw.rectangle([cx + 16, 244, cx + 125, 250], fill=spec["text"])

    img.save(thumb_path, format="PNG")
    return thumb_path


def ensure_builtin_templates(db: Session) -> None:
    existing = {t.name: t for t in db.query(Template).filter(Template.is_builtin == True).all()}
    builtin_dir = TEMPLATES_STORAGE_DIR / "builtin"
    builtin_dir.mkdir(parents=True, exist_ok=True)

    for spec in BUILTIN_SPECS:
        if spec["name"] in existing:
            continue
        pptx_path = builtin_dir / f"{spec['slug']}.pptx"
        thumb_path = builtin_dir / f"{spec['slug']}_thumb.png"

        _create_pptx_template_file(spec, pptx_path)
        _generate_template_thumbnail(spec, thumb_path)

        layouts_meta = inspect_template_layouts(pptx_path)
        tpl = Template(
            user_id=None,
            name=spec["name"],
            category=spec["category"],
            description=spec["description"],
            is_builtin=True,
            file_path=str(pptx_path),
            thumbnail_path=str(thumb_path),
            layouts_meta=layouts_meta,
            theme_colors={
                "bg": spec["bg"],
                "primary": spec["primary"],
                "accent": spec["accent"],
                "text": spec["text"],
            },
        )
        db.add(tpl)
    db.commit()

