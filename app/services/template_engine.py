import shutil
import subprocess
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from app.config import settings


def _hex_to_rgb(hex_str: str, fallback: str = "#1E293B") -> RGBColor:
    h = (hex_str or fallback).lstrip("#")
    if len(h) != 6:
        h = fallback.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _is_dark_hex(hex_str: str) -> bool:
    h = (hex_str or "#FFFFFF").lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return (0.299 * r + 0.587 * g + 0.114 * b) < 128


def _card_surface_rgb(bg_hex: str) -> RGBColor:
    h = (bg_hex or "#FFFFFF").lstrip("#")
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    if _is_dark_hex(bg_hex):
        return RGBColor(min(255, r + 18), min(255, g + 22), min(255, b + 34))
    return RGBColor(max(0, r - 6), max(0, g - 6), max(0, b - 4))


def _box_shape(shape_style: str) -> int:
    return MSO_SHAPE.RECTANGLE if shape_style in ("sharp", "editorial_flat") else MSO_SHAPE.ROUNDED_RECTANGLE


def _split_heading_and_body(text: str, default_head: str = "Key Point") -> Tuple[str, str]:
    clean = (text or "").strip()
    if " | " in clean:
        left_part, right_part = clean.split(" | ", 1)
        return left_part.strip(), right_part.strip()
    if "." in clean:
        dot_pos = clean.index(".")
        prev_is_digit = dot_pos > 0 and clean[dot_pos - 1].isdigit()
        next_is_digit = (dot_pos + 1) < len(clean) and clean[dot_pos + 1].isdigit()
        if not (prev_is_digit and next_is_digit) and 2 <= dot_pos <= 46:
            head = clean[: dot_pos + 1].strip()
            body = clean[dot_pos + 1 :].strip()
            if body:
                return head, body
    return default_head, clean


def _extract_template_branding_and_logos(prs: Presentation) -> Tuple[List[Dict[str, Any]], RGBColor, RGBColor, RGBColor]:
    logos: List[Dict[str, Any]] = []
    prim_rgb = RGBColor(15, 23, 42)
    acc_rgb = RGBColor(153, 27, 27)
    txt_rgb = RGBColor(30, 41, 59)

    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.shape_type == 13:
                try:
                    img = shape.image
                    if shape.width <= Inches(3.2) and shape.height <= Inches(3.2):
                        logos.append(
                            {
                                "blob": img.blob,
                                "ext": img.ext or "png",
                                "left": shape.left,
                                "top": shape.top,
                                "width": shape.width,
                                "height": shape.height,
                            }
                        )
                except Exception:
                    pass
            elif shape.has_text_frame:
                for p in shape.text_frame.paragraphs:
                    for r in p.runs:
                        try:
                            if r.font.color and r.font.color.type == 1:
                                c = r.font.color.rgb
                                if r.font.bold and r.font.size and r.font.size.pt >= 16:
                                    prim_rgb = c
                                elif r.font.bold:
                                    acc_rgb = c
                        except Exception:
                            pass

    unique_logos: List[Dict[str, Any]] = []
    seen = set()
    for lg in logos:
        key = (len(lg["blob"]), lg["left"], lg["top"])
        if key not in seen:
            seen.add(key)
            unique_logos.append(lg)

    return unique_logos[:2], prim_rgb, acc_rgb, txt_rgb


def inspect_template_layouts(pptx_path: Path) -> List[Dict[str, Any]]:
    prs = Presentation(str(pptx_path))
    layouts_info: List[Dict[str, Any]] = []

    for idx, layout in enumerate(prs.slide_layouts):
        ph_types: List[str] = []
        has_title = False
        body_count = 0
        has_picture = False

        for ph in layout.placeholders:
            p_type = ph.placeholder_format.type
            p_name = ph.name or ""
            ph_types.append(f"{p_name}({p_type})")
            if p_type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE):
                has_title = True
            elif p_type == PP_PLACEHOLDER.PICTURE:
                has_picture = True
            elif p_type in (PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT):
                body_count += 1

        lname = (layout.name or "").lower()
        semantic = "title_content"
        if "title" in lname and ("only" in lname or "slide" in lname or idx == 0):
            semantic = "title"
        elif "section" in lname or "header" in lname:
            semantic = "section_header"
        elif "two" in lname or "comparison" in lname or body_count >= 2:
            semantic = "two_column"
        elif "picture" in lname or "caption" in lname or has_picture:
            semantic = "image_text"
        elif "blank" in lname:
            semantic = "blank"

        layouts_info.append(
            {
                "index": idx,
                "name": layout.name or f"Layout {idx}",
                "semantic": semantic,
                "has_title": has_title,
                "body_count": body_count,
                "has_picture": has_picture,
                "placeholders": ph_types,
            }
        )
    return layouts_info


def _pick_blank_or_clean_layout(prs: Presentation, explicit_index: Optional[int] = None):
    layouts = list(prs.slide_layouts)
    if explicit_index is not None and 0 <= explicit_index < len(layouts):
        return layouts[explicit_index]

    for layout in layouts:
        if "blank" in (layout.name or "").lower():
            return layout

    return min(layouts, key=lambda l: len(l.placeholders) + len(l.shapes))


def _sanitize_slide_background_and_shapes(slide):
    for ph in list(slide.placeholders):
        sp = ph._element
        sp.getparent().remove(sp)

    for sh in list(slide.shapes):
        if sh.shape_type != 13 and not sh.has_text_frame and not sh.has_table:
            sp = sh._element
            sp.getparent().remove(sp)


def _add_editorial_header(
    slide,
    slide_w: int,
    eyebrow: str,
    title: str,
    subtitle: str,
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
    max_text_w: Optional[int] = None,
    left_offset: Optional[int] = None,
):
    x_left = left_offset if left_offset is not None else Inches(0.75)
    content_w = max_text_w or (slide_w - x_left - Inches(1.85))

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, slide_w, Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = acc_rgb
    bar.line.fill.background()

    eb_box = slide.shapes.add_textbox(x_left, Inches(0.28), content_w, Inches(0.28))
    r_eb = eb_box.text_frame.paragraphs[0].add_run()
    r_eb.text = (eyebrow or "OVERVIEW").upper()
    r_eb.font.size = Pt(11)
    r_eb.font.bold = True
    r_eb.font.color.rgb = acc_rgb

    t_box = slide.shapes.add_textbox(x_left, Inches(0.56), content_w, Inches(0.76))
    tf_t = t_box.text_frame
    tf_t.word_wrap = True
    r_t = tf_t.paragraphs[0].add_run()
    r_t.text = title[:90]
    r_t.font.size = Pt(22 if max_text_w else 24)
    r_t.font.bold = True
    r_t.font.color.rgb = prim_rgb

    if subtitle:
        s_box = slide.shapes.add_textbox(x_left, Inches(1.30), content_w, Inches(0.40))
        tf_s = s_box.text_frame
        tf_s.word_wrap = True
        r_s = tf_s.paragraphs[0].add_run()
        r_s.text = subtitle[:165]
        r_s.font.size = Pt(13)
        r_s.font.color.rgb = txt_rgb


def _append_rich_paragraphs(
    tf,
    body_text: str,
    font_pt: int,
    txt_rgb: RGBColor,
    acc_rgb: RGBColor,
    start_empty: bool = True,
    max_main_chars: int = 185,
    max_sub_chars: int = 155,
):
    parts = [p.strip() for p in body_text.split(" • ") if p.strip()]
    if not parts:
        parts = [body_text.strip()]

    p_main = tf.paragraphs[0] if start_empty else tf.add_paragraph()
    p_main.space_after = Pt(8)
    p_main.line_spacing = 1.22
    r_main = p_main.add_run()
    r_main.text = parts[0][:max_main_chars]
    r_main.font.size = Pt(font_pt)
    r_main.font.color.rgb = txt_rgb

    for sub in parts[1:3]:
        p_sub = tf.add_paragraph()
        p_sub.space_after = Pt(6)
        p_sub.line_spacing = 1.18
        r_dot = p_sub.add_run()
        r_dot.text = "• "
        r_dot.font.bold = True
        r_dot.font.size = Pt(max(11, font_pt - 1))
        r_dot.font.color.rgb = acc_rgb

        r_txt = p_sub.add_run()
        r_txt.text = sub[:max_sub_chars]
        r_txt.font.size = Pt(max(11, font_pt - 1))
        r_txt.font.color.rgb = txt_rgb


def _draw_framed_image_card(
    slide,
    left: int,
    top: int,
    box_w: int,
    box_h: int,
    image_path: Path,
    acc_rgb: RGBColor,
    card_rgb: RGBColor,
    shape_style: str = "rounded",
):
    if not image_path.exists():
        return
    try:
        with Image.open(image_path) as im:
            rgb_im = im.convert("RGB")
            iw, ih = rgb_im.size
            if iw < 40 or ih < 40:
                return
            safe_img_path = image_path.with_name(f"{image_path.stem}_rgb.png")
            rgb_im.save(safe_img_path, format="PNG")
    except Exception:
        return

    frame = slide.shapes.add_shape(_box_shape(shape_style), left, top, box_w, box_h)
    frame.fill.solid()
    frame.fill.fore_color.rgb = card_rgb
    frame.line.color.rgb = acc_rgb
    frame.line.width = Pt(0.75)

    pad = Inches(0.14)
    inner_w = max(1, box_w - 2 * pad)
    inner_h = max(1, box_h - 2 * pad)
    target_ratio = inner_w / max(1, inner_h)
    img_ratio = iw / max(1, ih)

    if img_ratio > target_ratio:
        draw_w = inner_w
        draw_h = int(inner_w / img_ratio)
    else:
        draw_h = inner_h
        draw_w = int(inner_h * img_ratio)

    offset_x = left + pad + (inner_w - draw_w) // 2
    offset_y = top + pad + (inner_h - draw_h) // 2
    slide.shapes.add_picture(str(safe_img_path), offset_x, offset_y, width=draw_w, height=draw_h)


def _render_dark_hero_cover(
    slide,
    slide_w: int,
    slide_h: int,
    spec: Dict[str, Any],
    image_path: Optional[Path],
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    shape_style: str = "rounded",
):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, slide_w, slide_h)
    bg.fill.solid()
    bg.fill.fore_color.rgb = RGBColor(15, 23, 42)
    bg.line.fill.background()

    accent_strip = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(1.65), Inches(0.95), Inches(0.08))
    accent_strip.fill.solid()
    accent_strip.fill.fore_color.rgb = acc_rgb
    accent_strip.line.fill.background()

    has_img = bool(image_path and image_path.exists())
    text_w = Inches(6.8) if has_img else (slide_w - Inches(2.2))

    eb_box = slide.shapes.add_textbox(Inches(0.85), Inches(1.92), text_w, Inches(0.35))
    reb = eb_box.text_frame.paragraphs[0].add_run()
    reb.text = (spec.get("eyebrow") or "EXECUTIVE BRIEFING").upper()
    reb.font.size = Pt(12)
    reb.font.bold = True
    reb.font.color.rgb = RGBColor(148, 163, 184)

    t_box = slide.shapes.add_textbox(Inches(0.85), Inches(2.35), text_w, Inches(2.25))
    tf_t = t_box.text_frame
    tf_t.word_wrap = True
    rt = tf_t.paragraphs[0].add_run()
    rt.text = (spec.get("title") or "Presentation")[:90]
    rt.font.size = Pt(36 if has_img else 42)
    rt.font.bold = True
    rt.font.color.rgb = RGBColor(255, 255, 255)

    if spec.get("subtitle"):
        s_box = slide.shapes.add_textbox(Inches(0.85), Inches(4.70), text_w, Inches(1.2))
        tf_s = s_box.text_frame
        tf_s.word_wrap = True
        rs = tf_s.paragraphs[0].add_run()
        rs.text = spec["subtitle"][:175]
        rs.font.size = Pt(16)
        rs.font.color.rgb = RGBColor(203, 213, 225)

    if has_img and image_path is not None:
        _draw_framed_image_card(
            slide,
            left=Inches(7.95),
            top=Inches(1.55),
            box_w=Inches(4.55),
            box_h=slide_h - Inches(2.4),
            image_path=image_path,
            acc_rgb=acc_rgb,
            card_rgb=RGBColor(30, 41, 59),
            shape_style=shape_style,
        )
    _ = prim_rgb


def _render_split_band_cover(
    slide,
    slide_w: int,
    slide_h: int,
    spec: Dict[str, Any],
    image_path: Optional[Path],
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
    shape_style: str = "rounded",
):
    band_w = Inches(4.4)
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, band_w, slide_h)
    band.fill.solid()
    band.fill.fore_color.rgb = acc_rgb
    band.line.fill.background()

    eb_box = slide.shapes.add_textbox(Inches(0.65), Inches(1.45), band_w - Inches(1.2), Inches(0.8))
    tf_eb = eb_box.text_frame
    tf_eb.word_wrap = True
    reb = tf_eb.paragraphs[0].add_run()
    reb.text = (spec.get("eyebrow") or "PRESENTATION").upper()
    reb.font.size = Pt(13)
    reb.font.bold = True
    reb.font.color.rgb = RGBColor(255, 255, 255)

    if image_path and image_path.exists():
        _draw_framed_image_card(
            slide,
            left=Inches(0.65),
            top=Inches(2.45),
            box_w=band_w - Inches(1.3),
            box_h=Inches(3.6),
            image_path=image_path,
            acc_rgb=RGBColor(255, 255, 255),
            card_rgb=prim_rgb,
            shape_style=shape_style,
        )

    right_x = band_w + Inches(0.75)
    right_w = slide_w - right_x - Inches(0.85)

    t_box = slide.shapes.add_textbox(right_x, Inches(2.05), right_w, Inches(2.3))
    tf_t = t_box.text_frame
    tf_t.word_wrap = True
    rt = tf_t.paragraphs[0].add_run()
    rt.text = (spec.get("title") or "Presentation")[:90]
    rt.font.size = Pt(38)
    rt.font.bold = True
    rt.font.color.rgb = prim_rgb

    if spec.get("subtitle"):
        s_box = slide.shapes.add_textbox(right_x, Inches(4.45), right_w, Inches(1.4))
        tf_s = s_box.text_frame
        tf_s.word_wrap = True
        rs = tf_s.paragraphs[0].add_run()
        rs.text = spec["subtitle"][:175]
        rs.font.size = Pt(16)
        rs.font.color.rgb = txt_rgb


def _render_centered_cover(
    slide,
    slide_w: int,
    slide_h: int,
    spec: Dict[str, Any],
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
):
    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, slide_w, Inches(0.12))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = acc_rgb
    top_bar.line.fill.background()

    bot_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, slide_h - Inches(0.12), slide_w, Inches(0.12))
    bot_bar.fill.solid()
    bot_bar.fill.fore_color.rgb = prim_rgb
    bot_bar.line.fill.background()

    center_w = slide_w - Inches(2.6)
    eb_box = slide.shapes.add_textbox(Inches(1.3), Inches(2.0), center_w, Inches(0.4))
    p_eb = eb_box.text_frame.paragraphs[0]
    p_eb.alignment = PP_ALIGN.CENTER
    reb = p_eb.add_run()
    reb.text = (spec.get("eyebrow") or "PRESENTATION").upper()
    reb.font.size = Pt(13)
    reb.font.bold = True
    reb.font.color.rgb = acc_rgb

    t_box = slide.shapes.add_textbox(Inches(1.3), Inches(2.55), center_w, Inches(2.0))
    tf_t = t_box.text_frame
    tf_t.word_wrap = True
    pt = tf_t.paragraphs[0]
    pt.alignment = PP_ALIGN.CENTER
    rt = pt.add_run()
    rt.text = (spec.get("title") or "Presentation")[:90]
    rt.font.size = Pt(42)
    rt.font.bold = True
    rt.font.color.rgb = prim_rgb

    rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, int(slide_w / 2) - Inches(0.75), Inches(4.68), Inches(1.5), Inches(0.06))
    rule.fill.solid()
    rule.fill.fore_color.rgb = acc_rgb
    rule.line.fill.background()

    if spec.get("subtitle"):
        s_box = slide.shapes.add_textbox(Inches(1.8), Inches(4.92), slide_w - Inches(3.6), Inches(1.2))
        tf_s = s_box.text_frame
        tf_s.word_wrap = True
        ps = tf_s.paragraphs[0]
        ps.alignment = PP_ALIGN.CENTER
        rs = ps.add_run()
        rs.text = spec["subtitle"][:175]
        rs.font.size = Pt(16)
        rs.font.color.rgb = txt_rgb


def _render_builtin_cover_slide(
    slide,
    slide_w: int,
    slide_h: int,
    spec: Dict[str, Any],
    image_path: Optional[Path],
    card_rgb: RGBColor,
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
    slide_idx: int = 1,
    shape_style: str = "rounded",
):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, slide_w, Inches(0.10))
    bar.fill.solid()
    bar.fill.fore_color.rgb = acc_rgb
    bar.line.fill.background()

    has_img = bool(image_path and image_path.exists())
    image_on_left = has_img and (slide_idx % 2 == 0)

    if has_img and image_path is not None:
        if image_on_left:
            _draw_framed_image_card(
                slide,
                left=Inches(0.75),
                top=Inches(1.55),
                box_w=Inches(4.55),
                box_h=slide_h - Inches(2.4),
                image_path=image_path,
                acc_rgb=acc_rgb,
                card_rgb=card_rgb,
                shape_style=shape_style,
            )
            tx_left = Inches(5.65)
            text_w = Inches(6.2)
        else:
            tx_left = Inches(1.05)
            text_w = Inches(6.5)
            _draw_framed_image_card(
                slide,
                left=Inches(7.85),
                top=Inches(1.55),
                box_w=Inches(4.65),
                box_h=slide_h - Inches(2.4),
                image_path=image_path,
                acc_rgb=acc_rgb,
                card_rgb=card_rgb,
                shape_style=shape_style,
            )
    else:
        tx_left = Inches(1.05)
        text_w = slide_w - Inches(2.4)

    pill = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, tx_left - Inches(0.28), Inches(1.75), Inches(0.08), Inches(3.7)
    )
    pill.fill.solid()
    pill.fill.fore_color.rgb = acc_rgb
    pill.line.fill.background()

    eb_box = slide.shapes.add_textbox(tx_left, Inches(1.75), text_w, Inches(0.35))
    reb = eb_box.text_frame.paragraphs[0].add_run()
    reb.text = (spec.get("eyebrow") or "PRESENTATION").upper()
    reb.font.size = Pt(12)
    reb.font.bold = True
    reb.font.color.rgb = acc_rgb

    t_box = slide.shapes.add_textbox(tx_left, Inches(2.18), text_w, Inches(2.15))
    tf_t = t_box.text_frame
    tf_t.word_wrap = True
    rt = tf_t.paragraphs[0].add_run()
    rt.text = (spec.get("title") or "Presentation")[:90]
    rt.font.size = Pt(34 if has_img else 40)
    rt.font.bold = True
    rt.font.color.rgb = prim_rgb

    if spec.get("subtitle"):
        s_box = slide.shapes.add_textbox(tx_left, Inches(4.45), text_w, Inches(1.25))
        tf_s = s_box.text_frame
        tf_s.word_wrap = True
        rs = tf_s.paragraphs[0].add_run()
        rs.text = spec["subtitle"][:175]
        rs.font.size = Pt(15)
        rs.font.color.rgb = txt_rgb


def _render_spotlight_quote(
    slide,
    slide_w: int,
    slide_h: int,
    spec: Dict[str, Any],
    card_rgb: RGBColor,
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
    shape_style: str = "rounded",
):
    _add_editorial_header(
        slide,
        slide_w,
        spec.get("eyebrow", "CORE THESIS"),
        spec.get("title", ""),
        "",
        prim_rgb,
        acc_rgb,
        txt_rgb,
    )

    banner = slide.shapes.add_shape(
        _box_shape(shape_style), Inches(0.75), Inches(1.65), slide_w - Inches(1.5), Inches(1.80)
    )
    banner.fill.solid()
    banner.fill.fore_color.rgb = acc_rgb
    banner.line.fill.background()

    tb_q = slide.shapes.add_textbox(Inches(1.10), Inches(1.82), slide_w - Inches(2.2), Inches(1.45))
    tf_q = tb_q.text_frame
    tf_q.word_wrap = True
    tf_q.vertical_anchor = MSO_ANCHOR.MIDDLE
    pq = tf_q.paragraphs[0]
    rq = pq.add_run()
    rq.text = spec.get("subtitle") or "Key insight driving this presentation."
    rq.font.size = Pt(18.5)
    rq.font.bold = True
    rq.font.color.rgb = RGBColor(255, 255, 255)

    items = (spec.get("bullets") or [])[:2]
    col_w = int((slide_w - Inches(1.85)) / 2)
    box_h = Inches(2.35)
    for idx, item in enumerate(items):
        x = Inches(0.75) + idx * (col_w + Inches(0.35))
        y = Inches(3.80)
        box = slide.shapes.add_shape(_box_shape(shape_style), x, y, col_w, box_h)
        box.fill.solid()
        box.fill.fore_color.rgb = card_rgb
        box.line.color.rgb = acc_rgb
        box.line.width = Pt(0.65)

        head, body = _split_heading_and_body(item, f"Takeaway {idx + 1}")
        tb = slide.shapes.add_textbox(x + Inches(0.28), y + Inches(0.28), col_w - Inches(0.56), box_h - Inches(0.50))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.space_after = Pt(8)
        r1 = p1.add_run()
        r1.text = head
        r1.font.size = Pt(16)
        r1.font.bold = True
        r1.font.color.rgb = prim_rgb

        p2 = tf.add_paragraph()
        p2.line_spacing = 1.24
        r2 = p2.add_run()
        r2.text = body
        r2.font.size = Pt(13.5)
        r2.font.color.rgb = txt_rgb
    _ = slide_h


def _render_editorial_split(
    slide,
    slide_w: int,
    slide_h: int,
    spec: Dict[str, Any],
    image_path: Optional[Path],
    card_rgb: RGBColor,
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
    slide_idx: int = 1,
    shape_style: str = "rounded",
):
    has_img = bool(image_path and image_path.exists())
    image_on_left = has_img and (slide_idx % 2 == 0)

    if has_img and image_path is not None:
        if image_on_left:
            _draw_framed_image_card(
                slide,
                left=Inches(0.75),
                top=Inches(1.65),
                box_w=Inches(4.50),
                box_h=slide_h - Inches(2.35),
                image_path=image_path,
                acc_rgb=acc_rgb,
                card_rgb=card_rgb,
                shape_style=shape_style,
            )
            left_x = Inches(5.60)
            left_w = Inches(6.20)
        else:
            left_x = Inches(0.75)
            left_w = Inches(6.80)
            _draw_framed_image_card(
                slide,
                left=Inches(7.85),
                top=Inches(1.65),
                box_w=Inches(4.65),
                box_h=slide_h - Inches(2.35),
                image_path=image_path,
                acc_rgb=acc_rgb,
                card_rgb=card_rgb,
                shape_style=shape_style,
            )
    else:
        left_x = Inches(0.75)
        left_w = slide_w - Inches(2.2)

    _add_editorial_header(
        slide,
        slide_w,
        spec.get("eyebrow", ""),
        spec.get("title", ""),
        spec.get("subtitle", ""),
        prim_rgb,
        acc_rgb,
        txt_rgb,
        max_text_w=left_w if has_img else None,
        left_offset=left_x,
    )

    bullets = list(spec.get("bullets") or [])[:4]
    start_y = Inches(1.95) if spec.get("subtitle") else Inches(1.75)
    avail_h = slide_h - start_y - Inches(0.75)
    gap = Inches(0.20)
    row_h = max(Inches(1.05), int((avail_h - gap * max(0, len(bullets) - 1)) / max(1, len(bullets))))

    for idx, item in enumerate(bullets):
        y = start_y + idx * (row_h + gap)
        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left_x, y + Inches(0.06), Inches(0.06), row_h - Inches(0.16))
        bar.fill.solid()
        bar.fill.fore_color.rgb = acc_rgb
        bar.line.fill.background()

        head, body = _split_heading_and_body(item, f"Point {idx + 1}")
        tb = slide.shapes.add_textbox(left_x + Inches(0.24), y, left_w - Inches(0.28), row_h)
        tf = tb.text_frame
        tf.word_wrap = True

        p_h = tf.paragraphs[0]
        p_h.space_after = Pt(5)
        rh = p_h.add_run()
        rh.text = head
        rh.font.bold = True
        rh.font.size = Pt(15)
        rh.font.color.rgb = prim_rgb

        _append_rich_paragraphs(tf, body, 13.5, txt_rgb, acc_rgb, start_empty=False, max_main_chars=185, max_sub_chars=155)


def _render_feature_list(
    slide,
    slide_w: int,
    slide_h: int,
    spec: Dict[str, Any],
    image_path: Optional[Path],
    card_rgb: RGBColor,
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
    slide_idx: int = 1,
    shape_style: str = "rounded",
):
    """
    Gamma-style numbered list (01, 02, 03, 04) without heavy enclosing boxes so text breathes cleanly.
    """
    has_img = bool(image_path and image_path.exists())
    left_w = Inches(6.80) if has_img else (slide_w - Inches(2.2))

    _add_editorial_header(
        slide,
        slide_w,
        spec.get("eyebrow", ""),
        spec.get("title", ""),
        spec.get("subtitle", ""),
        prim_rgb,
        acc_rgb,
        txt_rgb,
        max_text_w=left_w if has_img else None,
    )

    bullets = list(spec.get("bullets") or [])[:4]
    start_y = Inches(1.90) if spec.get("subtitle") else Inches(1.70)
    avail_h = slide_h - start_y - Inches(0.75)
    gap = Inches(0.18)
    row_h = max(Inches(1.0), int((avail_h - gap * max(0, len(bullets) - 1)) / max(1, len(bullets))))

    for idx, item in enumerate(bullets):
        y = start_y + idx * (row_h + gap)
        num_badge = slide.shapes.add_shape(
            _box_shape(shape_style), Inches(0.75), y + Inches(0.06), Inches(0.58), Inches(0.44)
        )
        num_badge.fill.solid()
        num_badge.fill.fore_color.rgb = acc_rgb
        num_badge.line.fill.background()
        tf_nb = num_badge.text_frame
        tf_nb.vertical_anchor = MSO_ANCHOR.MIDDLE
        pnb = tf_nb.paragraphs[0]
        pnb.alignment = PP_ALIGN.CENTER
        rnb = pnb.add_run()
        rnb.text = f"0{idx + 1}"
        rnb.font.bold = True
        rnb.font.size = Pt(13)
        rnb.font.color.rgb = RGBColor(255, 255, 255)

        head, body = _split_heading_and_body(item, f"Takeaway {idx + 1}")
        tb = slide.shapes.add_textbox(Inches(1.50), y, left_w - Inches(0.75), row_h)
        tf = tb.text_frame
        tf.word_wrap = True

        ph = tf.paragraphs[0]
        ph.space_after = Pt(4)
        rh = ph.add_run()
        rh.text = head
        rh.font.bold = True
        rh.font.size = Pt(15)
        rh.font.color.rgb = prim_rgb

        first_line = body.split(" • ")[0].strip()[:185]
        pb = tf.add_paragraph()
        pb.line_spacing = 1.22
        rb = pb.add_run()
        rb.text = first_line
        rb.font.size = Pt(13)
        rb.font.color.rgb = txt_rgb

    if has_img and image_path is not None:
        _draw_framed_image_card(
            slide,
            left=Inches(7.85),
            top=Inches(1.65),
            box_w=Inches(4.65),
            box_h=slide_h - Inches(2.35),
            image_path=image_path,
            acc_rgb=acc_rgb,
            card_rgb=card_rgb,
            shape_style=shape_style,
        )
    _ = slide_idx


def _render_two_column_editorial(
    slide,
    slide_w: int,
    slide_h: int,
    spec: Dict[str, Any],
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
):
    _add_editorial_header(
        slide,
        slide_w,
        spec.get("eyebrow", ""),
        spec.get("title", ""),
        spec.get("subtitle", ""),
        prim_rgb,
        acc_rgb,
        txt_rgb,
    )

    left_items = list(spec.get("bullets") or [])
    right_items = list(spec.get("right_bullets") or [])
    if not right_items and len(left_items) >= 2:
        mid = len(left_items) // 2
        right_items = left_items[mid:]
        left_items = left_items[:mid]

    top_y = Inches(1.95) if spec.get("subtitle") else Inches(1.75)
    col_h = slide_h - top_y - Inches(0.70)
    col_w = Inches(5.65)

    for col_idx, col_list in enumerate([left_items[:4], right_items[:4]]):
        x = Inches(0.75) + col_idx * Inches(6.15)
        top_rule = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, top_y, col_w, Inches(0.06))
        top_rule.fill.solid()
        top_rule.fill.fore_color.rgb = acc_rgb if col_idx == 0 else prim_rgb
        top_rule.line.fill.background()

        tb = slide.shapes.add_textbox(x, top_y + Inches(0.20), col_w, col_h - Inches(0.2))
        tf = tb.text_frame
        tf.word_wrap = True
        for b_idx, b_txt in enumerate(col_list):
            p = tf.paragraphs[0] if b_idx == 0 else tf.add_paragraph()
            p.space_after = Pt(14)
            p.line_spacing = 1.24
            head, body = _split_heading_and_body(b_txt, "")
            if head:
                rh = p.add_run()
                rh.text = head + " "
                rh.font.bold = True
                rh.font.size = Pt(15)
                rh.font.color.rgb = acc_rgb if col_idx == 0 else prim_rgb
            rb = p.add_run()
            rb.text = body[:175]
            rb.font.size = Pt(13.5)
            rb.font.color.rgb = txt_rgb


def _render_kpi_hero(
    slide,
    slide_w: int,
    slide_h: int,
    bullets: List[str],
    card_rgb: RGBColor,
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
    shape_style: str = "rounded",
):
    items = (bullets or ["92% | Key Metric. Highlight context"])[:3]
    margin_x = Inches(0.75)
    gap = Inches(0.35)
    card_w = int((slide_w - 2 * margin_x - 2 * gap) / 3)
    card_h = Inches(3.55)
    top_y = Inches(2.25)

    for idx, item in enumerate(items):
        x = margin_x + idx * (card_w + gap)
        card = slide.shapes.add_shape(_box_shape(shape_style), x, top_y, card_w, card_h)
        card.fill.solid()
        card.fill.fore_color.rgb = card_rgb
        card.line.color.rgb = acc_rgb if idx == 0 else prim_rgb
        card.line.width = Pt(1.25 if idx == 0 else 0.75)

        stat_val, rest = _split_heading_and_body(item, f"0{idx + 1}")
        st_box = slide.shapes.add_textbox(x + Inches(0.28), top_y + Inches(0.32), card_w - Inches(0.56), Inches(0.85))
        rst = st_box.text_frame.paragraphs[0].add_run()
        rst.text = stat_val
        rst.font.size = Pt(34)
        rst.font.bold = True
        rst.font.color.rgb = acc_rgb

        sub_head, sub_body = _split_heading_and_body(rest, "")
        tb = slide.shapes.add_textbox(x + Inches(0.28), top_y + Inches(1.22), card_w - Inches(0.56), card_h - Inches(1.45))
        tf = tb.text_frame
        tf.word_wrap = True
        if sub_head:
            ph = tf.paragraphs[0]
            ph.space_after = Pt(8)
            rh = ph.add_run()
            rh.text = sub_head
            rh.font.size = Pt(16)
            rh.font.bold = True
            rh.font.color.rgb = prim_rgb
            _append_rich_paragraphs(
                tf, sub_body, 13.5, txt_rgb, acc_rgb, start_empty=False, max_main_chars=165, max_sub_chars=130
            )
        else:
            _append_rich_paragraphs(
                tf, rest, 13.5, txt_rgb, acc_rgb, start_empty=True, max_main_chars=165, max_sub_chars=130
            )
    _ = slide_h


def _render_timeline_steps(
    slide,
    slide_w: int,
    slide_h: int,
    bullets: List[str],
    card_rgb: RGBColor,
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
    shape_style: str = "rounded",
):
    items = (bullets or ["Step 1. Details", "Step 2. Details", "Step 3. Details"])[:4]
    margin_x = Inches(0.75)
    gap = Inches(0.25)
    card_w = int((slide_w - 2 * margin_x - gap * (len(items) - 1)) / len(items))
    top_y = Inches(2.25)
    card_h = Inches(3.25)

    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        margin_x + Inches(0.4),
        top_y + Inches(0.22),
        slide_w - 2 * margin_x - Inches(0.8),
        Inches(0.04),
    )
    line.fill.solid()
    line.fill.fore_color.rgb = acc_rgb
    line.line.fill.background()

    for idx, item in enumerate(items):
        x = margin_x + idx * (card_w + gap)
        badge = slide.shapes.add_shape(_box_shape(shape_style), x + Inches(0.15), top_y, Inches(0.95), Inches(0.44))
        badge.fill.solid()
        badge.fill.fore_color.rgb = acc_rgb
        badge.line.fill.background()
        tf_b = badge.text_frame
        tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
        pb = tf_b.paragraphs[0]
        pb.alignment = PP_ALIGN.CENTER
        rb = pb.add_run()
        rb.text = f"STEP {idx + 1}"
        rb.font.size = Pt(11)
        rb.font.bold = True
        rb.font.color.rgb = RGBColor(255, 255, 255)

        card = slide.shapes.add_shape(_box_shape(shape_style), x, top_y + Inches(0.62), card_w, card_h)
        card.fill.solid()
        card.fill.fore_color.rgb = card_rgb
        card.line.color.rgb = acc_rgb
        card.line.width = Pt(0.75)

        head, body = _split_heading_and_body(item, f"Stage {idx + 1}")
        tb = slide.shapes.add_textbox(x + Inches(0.22), top_y + Inches(0.82), card_w - Inches(0.44), card_h - Inches(0.35))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.space_after = Pt(8)
        r1 = p1.add_run()
        r1.text = head
        r1.font.size = Pt(15)
        r1.font.bold = True
        r1.font.color.rgb = prim_rgb

        p_next = tf.add_paragraph()
        p_next.line_spacing = 1.22
        rn = p_next.add_run()
        rn.text = body[:165]
        rn.font.size = Pt(13)
        rn.font.color.rgb = txt_rgb
    _ = slide_h


def _render_architecture_diagram(
    slide,
    slide_w: int,
    slide_h: int,
    diagram_data: Dict[str, Any],
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
):
    inputs = (diagram_data.get("inputs") or ["Input A", "Input B", "Input C", "Input D"])[:4]
    procs = (diagram_data.get("processors") or ["Encoder A", "Encoder B", "Encoder C", "Encoder D"])[:4]
    fusion_lbl = diagram_data.get("fusion", "Synthesis")
    core_lbl = diagram_data.get("core_node", "Core Engine")
    out_lbl = diagram_data.get("output", "Outcome")

    dark_node_rgb = RGBColor(23, 30, 74)
    white_rgb = RGBColor(255, 255, 255)

    start_y = Inches(1.90)
    row_gap = Inches(0.22)
    row_h = Inches(0.95)

    col1_x, col1_w = Inches(0.75), Inches(1.90)
    col2_x, col2_w = Inches(2.95), Inches(2.75)
    col3_x, col3_w = Inches(6.10), Inches(1.80)
    col4_x, col4_w = Inches(8.25), Inches(2.45)
    col5_x, col5_w = Inches(11.05), Inches(1.65)

    mid_y = start_y + int((4 * row_h + 3 * row_gap) / 2)

    for i in range(4):
        y = start_y + i * (row_h + row_gap)
        n1 = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, col1_x, y, col1_w, row_h)
        n1.fill.solid()
        n1.fill.fore_color.rgb = dark_node_rgb
        n1.line.fill.background()
        tf1 = n1.text_frame
        tf1.word_wrap = True
        tf1.vertical_anchor = MSO_ANCHOR.MIDDLE
        p1 = tf1.paragraphs[0]
        p1.alignment = PP_ALIGN.CENTER
        r1 = p1.add_run()
        r1.text = str(inputs[i % len(inputs)])[:26]
        r1.font.size = Pt(12)
        r1.font.bold = True
        r1.font.color.rgb = white_rgb

        arr1 = slide.shapes.add_shape(
            MSO_SHAPE.RIGHT_ARROW,
            col1_x + col1_w + Inches(0.06),
            y + int(row_h / 2) - Inches(0.07),
            Inches(0.20),
            Inches(0.14),
        )
        arr1.fill.solid()
        arr1.fill.fore_color.rgb = acc_rgb
        arr1.line.fill.background()

        n2 = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, col2_x, y, col2_w, row_h)
        n2.fill.solid()
        n2.fill.fore_color.rgb = dark_node_rgb
        n2.line.fill.background()
        tf2 = n2.text_frame
        tf2.word_wrap = True
        tf2.vertical_anchor = MSO_ANCHOR.MIDDLE
        p2 = tf2.paragraphs[0]
        p2.alignment = PP_ALIGN.CENTER
        r2 = p2.add_run()
        r2.text = str(procs[i % len(procs)])[:34]
        r2.font.size = Pt(12)
        r2.font.bold = True
        r2.font.color.rgb = white_rgb

        stub = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, col2_x + col2_w + Inches(0.05), y + int(row_h / 2), Inches(0.20), Inches(0.03)
        )
        stub.fill.solid()
        stub.fill.fore_color.rgb = acc_rgb
        stub.line.fill.background()

    bus_x = col2_x + col2_w + Inches(0.23)
    bus = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, bus_x, start_y + int(row_h / 2), Inches(0.03), 3 * (row_h + row_gap)
    )
    bus.fill.solid()
    bus.fill.fore_color.rgb = acc_rgb
    bus.line.fill.background()

    n3 = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, col3_x, mid_y - Inches(0.75), col3_w, Inches(1.5))
    n3.fill.solid()
    n3.fill.fore_color.rgb = dark_node_rgb
    n3.line.fill.background()
    tf3 = n3.text_frame
    tf3.word_wrap = True
    tf3.vertical_anchor = MSO_ANCHOR.MIDDLE
    p3 = tf3.paragraphs[0]
    p3.alignment = PP_ALIGN.CENTER
    r3 = p3.add_run()
    r3.text = str(fusion_lbl)[:28]
    r3.font.size = Pt(14)
    r3.font.bold = True
    r3.font.color.rgb = white_rgb

    n4 = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, col4_x, mid_y - Inches(1.05), col4_w, Inches(2.1))
    n4.fill.solid()
    n4.fill.fore_color.rgb = acc_rgb
    n4.line.fill.background()
    tf4 = n4.text_frame
    tf4.word_wrap = True
    tf4.vertical_anchor = MSO_ANCHOR.MIDDLE
    core_text = str(core_lbl).strip()
    p4 = tf4.paragraphs[0]
    p4.alignment = PP_ALIGN.CENTER
    p4.line_spacing = 1.15
    r4 = p4.add_run()
    r4.text = core_text[:32]
    r4.font.size = Pt(13 if len(core_text) > 14 else 15)
    r4.font.bold = True
    r4.font.color.rgb = white_rgb

    n5 = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, col5_x, mid_y - Inches(0.85), col5_w, Inches(1.7))
    n5.fill.solid()
    n5.fill.fore_color.rgb = dark_node_rgb
    n5.line.fill.background()
    tf5 = n5.text_frame
    tf5.word_wrap = True
    tf5.vertical_anchor = MSO_ANCHOR.MIDDLE
    p5 = tf5.paragraphs[0]
    p5.alignment = PP_ALIGN.CENTER
    r5 = p5.add_run()
    r5.text = str(out_lbl)[:26]
    r5.font.size = Pt(13)
    r5.font.bold = True
    r5.font.color.rgb = white_rgb
    _ = slide_w, slide_h, prim_rgb, txt_rgb


def _render_benchmark_chart(
    slide,
    slide_w: int,
    slide_h: int,
    chart_data: Dict[str, Any],
    bullets: List[str],
    prim_rgb: RGBColor,
    acc_rgb: RGBColor,
    txt_rgb: RGBColor,
):
    metric_title = chart_data.get("metric_title", "Benchmark Performance (%)")
    items = (chart_data.get("items") or [])[:5]

    hdr = slide.shapes.add_textbox(Inches(0.75), Inches(1.75), Inches(6.0), Inches(0.35))
    r_h = hdr.text_frame.paragraphs[0].add_run()
    r_h.text = metric_title
    r_h.font.size = Pt(14)
    r_h.font.bold = True
    r_h.font.color.rgb = prim_rgb

    start_y = Inches(2.25)
    row_step = Inches(0.78)
    track_x = Inches(5.35)
    track_w = Inches(6.25)
    bar_h = Inches(0.34)
    muted_bar_rgb = RGBColor(214, 219, 245)
    track_bg_rgb = RGBColor(241, 245, 249)

    for idx, item in enumerate(items):
        y = start_y + idx * row_step
        lbl = str(item.get("label", f"Metric {idx + 1}"))[:36]
        val = float(item.get("value", 80.0))
        is_hi = bool(item.get("highlight", idx == len(items) - 1))

        tb = slide.shapes.add_textbox(Inches(0.75), y - Inches(0.04), Inches(4.4), Inches(0.42))
        p = tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = lbl
        r.font.size = Pt(14)
        r.font.bold = is_hi
        r.font.color.rgb = prim_rgb

        trk = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, track_x, y, track_w, bar_h)
        trk.fill.solid()
        trk.fill.fore_color.rgb = track_bg_rgb
        trk.line.fill.background()

        fill_w = max(Inches(0.4), int(track_w * min(100.0, max(5.0, val)) / 100.0))
        fill_bar = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, track_x, y, fill_w, bar_h)
        fill_bar.fill.solid()
        fill_bar.fill.fore_color.rgb = acc_rgb if is_hi else muted_bar_rgb
        fill_bar.line.fill.background()

        val_tb = slide.shapes.add_textbox(track_x + track_w + Inches(0.18), y - Inches(0.04), Inches(1.1), Inches(0.4))
        rv = val_tb.text_frame.paragraphs[0].add_run()
        rv.text = f"{val:.2f}%" if val % 1 != 0 else f"{int(val)}%"
        rv.font.size = Pt(14)
        rv.font.bold = True
        rv.font.color.rgb = acc_rgb if is_hi else prim_rgb

    if bullets:
        foot_tb = slide.shapes.add_textbox(Inches(0.75), slide_h - Inches(0.95), slide_w - Inches(1.5), Inches(0.45))
        rf = foot_tb.text_frame.paragraphs[0].add_run()
        rf.text = bullets[0][:160]
        rf.font.size = Pt(13)
        rf.font.color.rgb = txt_rgb


def _stamp_custom_template_logos(slide, logos: List[Dict[str, Any]], tmp_dir: Path):
    tmp_dir.mkdir(parents=True, exist_ok=True)
    for idx, lg in enumerate(logos):
        lg_path = tmp_dir / f"tpl_logo_{idx}.{lg['ext']}"
        if not lg_path.exists():
            lg_path.write_bytes(lg["blob"])
        try:
            slide.shapes.add_picture(str(lg_path), lg["left"], lg["top"], width=lg["width"], height=lg["height"])
        except Exception:
            pass


def build_presentation_from_template(
    template_path: Path,
    slides_spec: List[Dict[str, Any]],
    output_pptx_path: Path,
    include_notes: bool = True,
    is_builtin_template: bool = False,
    theme_colors: Optional[Dict[str, str]] = None,
) -> Path:
    prs = Presentation(str(template_path))

    custom_logos, tpl_prim_rgb, tpl_acc_rgb, tpl_txt_rgb = (
        _extract_template_branding_and_logos(prs) if not is_builtin_template else ([], None, None, None)
    )

    xml_slides = prs.slides._sldIdLst
    for sld_id in list(xml_slides):
        rId = sld_id.rId
        prs.part.drop_rel(rId)
        xml_slides.remove(sld_id)

    slide_w = prs.slide_width
    slide_h = prs.slide_height
    total_slides = len(slides_spec)
    shape_style = (theme_colors or {}).get("shape_style", "rounded")

    if is_builtin_template:
        bg_hex = (theme_colors or {}).get("bg", "#FFFFFF")
        prim_rgb = _hex_to_rgb((theme_colors or {}).get("primary", "#0F172A"))
        acc_rgb = _hex_to_rgb((theme_colors or {}).get("accent", "#2563EB"))
        txt_rgb = _hex_to_rgb((theme_colors or {}).get("text", "#334155"))
    else:
        bg_hex = "#FFFFFF"
        prim_rgb = tpl_prim_rgb or RGBColor(15, 23, 42)
        acc_rgb = tpl_acc_rgb or RGBColor(153, 27, 27)
        txt_rgb = tpl_txt_rgb or RGBColor(30, 41, 59)

    card_rgb = _card_surface_rgb(bg_hex)
    logo_tmp_dir = output_pptx_path.parent / "_tpl_assets"

    for slide_idx, spec in enumerate(slides_spec, start=1):
        ltype = spec.get("layout_type", "editorial_split")
        layout = _pick_blank_or_clean_layout(prs, spec.get("layout_index"))
        slide = prs.slides.add_slide(layout)

        _sanitize_slide_background_and_shapes(slide)

        bullets = spec.get("bullets") or []
        table_data = spec.get("table_data")
        chart_data = spec.get("chart_data")
        diagram_data = spec.get("diagram_data")
        image_path_str = spec.get("image_path")
        image_path = Path(image_path_str) if image_path_str else None
        has_valid_image = bool(image_path and image_path.exists())

        if ltype == "title_dark_hero":
            _render_dark_hero_cover(
                slide,
                slide_w,
                slide_h,
                spec,
                image_path if has_valid_image else None,
                prim_rgb,
                acc_rgb,
                shape_style=shape_style,
            )
        elif ltype == "title_split_band":
            _render_split_band_cover(
                slide,
                slide_w,
                slide_h,
                spec,
                image_path if has_valid_image else None,
                prim_rgb,
                acc_rgb,
                txt_rgb,
                shape_style=shape_style,
            )
        elif ltype == "title_centered":
            _render_centered_cover(slide, slide_w, slide_h, spec, prim_rgb, acc_rgb, txt_rgb)
        elif ltype == "title":
            _render_builtin_cover_slide(
                slide,
                slide_w,
                slide_h,
                spec,
                image_path if has_valid_image else None,
                card_rgb,
                prim_rgb,
                acc_rgb,
                txt_rgb,
                slide_idx=slide_idx,
                shape_style=shape_style,
            )
        elif ltype == "spotlight_quote":
            _render_spotlight_quote(
                slide, slide_w, slide_h, spec, card_rgb, prim_rgb, acc_rgb, txt_rgb, shape_style=shape_style
            )
        elif ltype == "editorial_split":
            _render_editorial_split(
                slide,
                slide_w,
                slide_h,
                spec,
                image_path if has_valid_image else None,
                card_rgb,
                prim_rgb,
                acc_rgb,
                txt_rgb,
                slide_idx=slide_idx,
                shape_style=shape_style,
            )
        elif ltype == "feature_list":
            _render_feature_list(
                slide,
                slide_w,
                slide_h,
                spec,
                image_path if has_valid_image else None,
                card_rgb,
                prim_rgb,
                acc_rgb,
                txt_rgb,
                slide_idx=slide_idx,
                shape_style=shape_style,
            )
        elif ltype == "two_column":
            _render_two_column_editorial(slide, slide_w, slide_h, spec, prim_rgb, acc_rgb, txt_rgb)
        elif ltype in ("kpi_hero", "architecture_diagram", "timeline_steps", "benchmark_chart"):
            _add_editorial_header(
                slide,
                slide_w,
                spec.get("eyebrow", ""),
                spec.get("title", ""),
                spec.get("subtitle", ""),
                prim_rgb,
                acc_rgb,
                txt_rgb,
            )
            if ltype == "kpi_hero":
                _render_kpi_hero(
                    slide, slide_w, slide_h, bullets, card_rgb, prim_rgb, acc_rgb, txt_rgb, shape_style=shape_style
                )
            elif ltype == "timeline_steps":
                _render_timeline_steps(
                    slide, slide_w, slide_h, bullets, card_rgb, prim_rgb, acc_rgb, txt_rgb, shape_style=shape_style
                )
            elif ltype == "architecture_diagram":
                _render_architecture_diagram(slide, slide_w, slide_h, diagram_data or {}, prim_rgb, acc_rgb, txt_rgb)
            elif ltype == "benchmark_chart":
                _render_benchmark_chart(slide, slide_w, slide_h, chart_data or {}, bullets, prim_rgb, acc_rgb, txt_rgb)
        elif table_data and table_data.get("headers") and table_data.get("rows"):
            _add_editorial_header(
                slide,
                slide_w,
                spec.get("eyebrow", ""),
                spec.get("title", ""),
                spec.get("subtitle", ""),
                prim_rgb,
                acc_rgb,
                txt_rgb,
            )
            headers = table_data["headers"][:6]
            rows = table_data["rows"][:7]
            n_rows = len(rows) + 1
            n_cols = len(headers)
            t_left, t_top, t_w, t_h = Inches(0.75), Inches(1.85), slide_w - Inches(1.5), slide_h - Inches(2.55)
            table_shape = slide.shapes.add_table(n_rows, n_cols, t_left, t_top, t_w, t_h)
            tbl = table_shape.table
            for c_idx, h_text in enumerate(headers):
                cell = tbl.cell(0, c_idx)
                cell.text = str(h_text)
                cell.fill.solid()
                cell.fill.fore_color.rgb = acc_rgb
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.bold = True
                        run.font.size = Pt(13)
                        run.font.color.rgb = RGBColor(255, 255, 255)
            for r_idx, row in enumerate(rows):
                for c_idx in range(n_cols):
                    val = row[c_idx] if c_idx < len(row) else ""
                    cell = tbl.cell(r_idx + 1, c_idx)
                    cell.text = str(val)
                    for p in cell.text_frame.paragraphs:
                        for run in p.runs:
                            run.font.size = Pt(12)
        else:
            _render_editorial_split(
                slide,
                slide_w,
                slide_h,
                spec,
                image_path if has_valid_image else None,
                card_rgb,
                prim_rgb,
                acc_rgb,
                txt_rgb,
                slide_idx=slide_idx,
                shape_style=shape_style,
            )

        if not is_builtin_template and custom_logos and ltype not in ("title_dark_hero", "title_split_band"):
            _stamp_custom_template_logos(slide, custom_logos[:1], logo_tmp_dir)

        if not ltype.startswith("title"):
            ft = slide.shapes.add_textbox(slide_w - Inches(1.3), slide_h - Inches(0.42), Inches(0.8), Inches(0.28))
            p_ft = ft.text_frame.paragraphs[0]
            p_ft.alignment = PP_ALIGN.RIGHT
            r_ft = p_ft.add_run()
            r_ft.text = f"{slide_idx} / {total_slides}"
            r_ft.font.size = Pt(10)
            r_ft.font.color.rgb = txt_rgb

        notes_parts: List[str] = []
        if include_notes and spec.get("speaker_notes"):
            notes_parts.append(spec["speaker_notes"])
        if spec.get("image_attribution"):
            notes_parts.append(f"Image Credit: {spec['image_attribution']}")
        if spec.get("source_attribution"):
            notes_parts.append(f"Source: {spec['source_attribution']}")

        if notes_parts:
            notes_slide = slide.notes_slide
            notes_slide.notes_text_frame.text = "\n\n".join(notes_parts)

    output_pptx_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_pptx_path))
    return output_pptx_path


def render_pptx_to_pdf_and_images(pptx_path: Path, out_dir: Path) -> Tuple[Optional[Path], List[Path]]:
    out_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = out_dir / f"{pptx_path.stem}.pdf"
    image_paths: List[Path] = []

    soffice = shutil.which(settings.LIBREOFFICE_BIN) or shutil.which("libreoffice")
    if soffice:
        try:
            subprocess.run(
                [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(pptx_path)],
                check=True,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                timeout=60,
            )
        except Exception:
            pass

    if pdf_path.exists():
        try:
            import fitz

            doc = fitz.open(str(pdf_path))
            for idx, page in enumerate(doc):
                pix = page.get_pixmap(dpi=150)
                img_file = out_dir / f"{pptx_path.stem}_slide_{idx + 1}.png"
                pix.save(str(img_file))
                image_paths.append(img_file)
            return pdf_path, image_paths
        except Exception:
            pass

    return (pdf_path if pdf_path.exists() else None), image_paths