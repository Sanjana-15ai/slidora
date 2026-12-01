"""
Design brief: gives every Slidora deck its own visual identity.

A "brief" is a small dict (palette, fonts, shape style, cover style, background
motif, mirrored layout...) that is:
  1. created once per deck (by Claude when ANTHROPIC_API_KEY is set, otherwise by a
     procedural generator that builds colour harmonies from scratch),
  2. checked against the user's recent decks so two decks never look alike,
  3. saved next to the project so edits don't re-roll the look,
  4. applied to the finished .pptx by `apply_design_brief` (fonts, slide background,
     decorative motif, mirrored image/text composition).

Nothing in template_engine.py has to change: the brief feeds the existing
`theme_colors` argument and the post-processor restyles the saved file.
"""
from __future__ import annotations

import colorsys
import hashlib
import json
import logging
import re
import secrets
from pathlib import Path
from typing import Any, Dict, List, Optional

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
from pptx.util import Inches, Pt

from app.config import STORAGE_PATH, settings

log = logging.getLogger("slidora.design_brief")

HEX_RE = re.compile(r"^#[0-9A-Fa-f]{6}$")

SHAPE_STYLES = ["rounded", "sharp", "pill_accent", "editorial_flat"]
COVER_STYLES = ["title_dark_hero", "title_split_band", "title_centered", "title"]
BG_STYLES = ["flat", "top_rule", "side_bar", "corner_block", "tinted_band"]

# (heading font, body font) - all ship with Office / are metric-safe in LibreOffice.
FONT_PAIRS = [
    ("Georgia", "Calibri"),
    ("Cambria", "Calibri"),
    ("Palatino Linotype", "Segoe UI"),
    ("Trebuchet MS", "Georgia"),
    ("Century Gothic", "Calibri"),
    ("Constantia", "Corbel"),
    ("Rockwell", "Calibri"),
    ("Franklin Gothic Medium", "Cambria"),
    ("Segoe UI Semibold", "Segoe UI"),
    ("Candara", "Calibri"),
    ("Garamond", "Gill Sans MT"),
    ("Georgia", "Trebuchet MS"),
    ("Calibri", "Cambria"),
    ("Tahoma", "Georgia"),
]
ALLOWED_FONTS = {f for pair in FONT_PAIRS for f in pair}

_ADJ = ["Quiet", "Bold", "Warm", "Crisp", "Lunar", "Coastal", "Ember", "Alpine", "Velvet", "Solar", "Mineral", "Linen"]
_NOUN = ["Journal", "Atlas", "Studio", "Ledger", "Harbor", "Gallery", "Compass", "Workshop", "Lantern", "Meridian"]

# --------------------------------------------------------------------------- colour helpers


def _rgb(hex_str: str) -> tuple:
    h = hex_str.lstrip("#")
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def _hex(r: float, g: float, b: float) -> str:
    return "#{:02X}{:02X}{:02X}".format(int(round(r)), int(round(g)), int(round(b)))


def _hsl_hex(h: float, s: float, l: float) -> str:
    r, g, b = colorsys.hls_to_rgb((h % 360) / 360.0, max(0, min(1, l)), max(0, min(1, s)))
    return _hex(r * 255, g * 255, b * 255)


def _hue(hex_str: str) -> float:
    r, g, b = [c / 255.0 for c in _rgb(hex_str)]
    return colorsys.rgb_to_hls(r, g, b)[0] * 360.0


def _luminance(hex_str: str) -> float:
    def ch(c: int) -> float:
        v = c / 255.0
        return v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4

    r, g, b = _rgb(hex_str)
    return 0.2126 * ch(r) + 0.7152 * ch(g) + 0.0722 * ch(b)


def _contrast(a: str, b: str) -> float:
    la, lb = _luminance(a), _luminance(b)
    hi, lo = max(la, lb), min(la, lb)
    return (hi + 0.05) / (lo + 0.05)


def _darken_until(hex_str: str, against: str, ratio: float) -> str:
    """Darken a colour (keeping hue/saturation) until it reaches `ratio` contrast vs `against`."""
    r, g, b = [c / 255.0 for c in _rgb(hex_str)]
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    out = hex_str
    for _ in range(40):
        if _contrast(out, against) >= ratio:
            break
        l = max(0.0, l - 0.02)
        rr, gg, bb = colorsys.hls_to_rgb(h, l, s)
        out = _hex(rr * 255, gg * 255, bb * 255)
    return out


def _hue_gap(a: float, b: float) -> float:
    d = abs(a - b) % 360
    return min(d, 360 - d)


# --------------------------------------------------------------------------- brief validation


def _ensure_readable(brief: Dict[str, Any]) -> Dict[str, Any]:
    """Guarantee contrast so any random look is still legible."""
    p = brief["palette"]
    p["text"] = _darken_until(p["text"], p["bg"], 7.0)
    p["primary"] = _darken_until(p["primary"], p["bg"], 8.0)
    p["primary"] = _darken_until(p["primary"], "#FFFFFF", 8.0)  # white text sits on primary covers
    p["accent"] = _darken_until(p["accent"], "#FFFFFF", 3.6)  # white text on accent pills
    p["accent"] = _darken_until(p["accent"], p["bg"], 3.0)
    return brief


def _fingerprint(brief: Dict[str, Any]) -> str:
    p = brief["palette"]
    key = "|".join(
        [
            p["primary"],
            p["accent"],
            p["bg"],
            brief["fonts"]["heading"],
            brief["fonts"]["body"],
            brief["shape_style"],
            brief["cover_style"],
            brief["bg_style"],
            str(brief["mirror"]),
        ]
    )
    return hashlib.sha1(key.encode()).hexdigest()[:12]


def _sanitize_brief(raw: Dict[str, Any]) -> Optional[Dict[str, Any]]:
    """Validate a brief coming from the LLM. Returns None if the palette is unusable."""
    try:
        pal = raw.get("palette") or {}
        palette = {}
        for k in ("primary", "accent", "bg", "text"):
            v = str(pal.get(k, "")).strip()
            if not HEX_RE.match(v):
                return None
            palette[k] = v.upper()
        # Renderers assume a LIGHT background with dark primary/text.
        if _luminance(palette["bg"]) < 0.55:
            return None
        sec = str(pal.get("surface", "")).strip()
        if HEX_RE.match(sec) and _luminance(sec) > 0.6:
            palette["surface"] = sec.upper()
        else:
            palette["surface"] = _hsl_hex(_hue(palette["accent"]), 0.25, 0.92)

        fonts = raw.get("fonts") or {}
        heading = fonts.get("heading") if fonts.get("heading") in ALLOWED_FONTS else None
        body = fonts.get("body") if fonts.get("body") in ALLOWED_FONTS else None
        if not heading or not body:
            heading, body = FONT_PAIRS[secrets.randbelow(len(FONT_PAIRS))]

        brief = {
            "concept": str(raw.get("concept") or "Custom Look")[:60],
            "palette": palette,
            "fonts": {"heading": heading, "body": body},
            "shape_style": raw.get("shape_style") if raw.get("shape_style") in SHAPE_STYLES else secrets.choice(SHAPE_STYLES),
            "cover_style": raw.get("cover_style") if raw.get("cover_style") in COVER_STYLES else secrets.choice(COVER_STYLES),
            "bg_style": raw.get("bg_style") if raw.get("bg_style") in BG_STYLES else secrets.choice(BG_STYLES),
            "mirror": bool(raw.get("mirror", secrets.randbelow(2))),
            "source": "llm",
        }
        return _ensure_readable(brief)
    except Exception:
        return None


# --------------------------------------------------------------------------- procedural generator

_TONE_SAT = {
    "academic": (0.35, 0.60),
    "formal": (0.30, 0.55),
    "professional": (0.35, 0.65),
    "casual": (0.55, 0.80),
    "creative": (0.60, 0.88),
    "playful": (0.65, 0.90),
    "inspirational": (0.55, 0.80),
}
_HARMONIES = [30, 150, 180, 210, 120]  # analogous, split-comp, complement, split-comp, triad


def _procedural_brief(topic: str, tone: str, avoid_hues: List[float]) -> Dict[str, Any]:
    sat_lo, sat_hi = _TONE_SAT.get((tone or "").lower(), (0.40, 0.75))
    topic_bias = int(hashlib.md5((topic or "").encode()).hexdigest()[:4], 16) % 360

    base = (topic_bias + secrets.randbelow(360)) % 360
    for _ in range(16):  # pick a hue that is far from recent decks
        cand = (topic_bias + secrets.randbelow(360)) % 360
        if all(_hue_gap(cand, h) >= 40 for h in avoid_hues):
            base = cand
            break

    def rnd(lo: float, hi: float) -> float:
        return lo + (hi - lo) * (secrets.randbelow(1000) / 999.0)

    accent_h = base + secrets.choice(_HARMONIES)
    primary = _hsl_hex(base, rnd(sat_lo, sat_hi), rnd(0.13, 0.24))
    accent = _hsl_hex(accent_h, rnd(max(sat_lo, 0.55), 0.88), rnd(0.38, 0.50))
    bg = _hsl_hex(base, rnd(0.08, 0.32), rnd(0.95, 0.985))
    text = _hsl_hex(base, rnd(0.10, 0.22), rnd(0.18, 0.27))
    surface = _hsl_hex(accent_h, rnd(0.18, 0.38), rnd(0.89, 0.94))

    heading, body = FONT_PAIRS[secrets.randbelow(len(FONT_PAIRS))]
    brief = {
        "concept": f"{secrets.choice(_ADJ)} {secrets.choice(_NOUN)}",
        "palette": {"primary": primary, "accent": accent, "bg": bg, "text": text, "surface": surface},
        "fonts": {"heading": heading, "body": body},
        "shape_style": secrets.choice(SHAPE_STYLES),
        "cover_style": secrets.choice(COVER_STYLES),
        "bg_style": secrets.choice(BG_STYLES),
        "mirror": bool(secrets.randbelow(2)),
        "source": "procedural",
    }
    return _ensure_readable(brief)


# --------------------------------------------------------------------------- history / similarity


def _history_path(user_id: str) -> Path:
    d = STORAGE_PATH / "design_history"
    d.mkdir(parents=True, exist_ok=True)
    return d / f"{user_id}.json"


def _load_history(user_id: str) -> List[Dict[str, Any]]:
    try:
        return json.loads(_history_path(user_id).read_text(encoding="utf-8"))
    except Exception:
        return []


def _save_history(user_id: str, brief: Dict[str, Any]) -> None:
    hist = _load_history(user_id)
    hist.append(
        {
            "fp": brief["fingerprint"],
            "accent_hue": round(_hue(brief["palette"]["accent"]), 1),
            "primary_hue": round(_hue(brief["palette"]["primary"]), 1),
            "heading": brief["fonts"]["heading"],
            "bg_style": brief["bg_style"],
            "shape_style": brief["shape_style"],
            "cover_style": brief["cover_style"],
            "mirror": brief["mirror"],
            "concept": brief["concept"],
        }
    )
    try:
        _history_path(user_id).write_text(json.dumps(hist[-12:]), encoding="utf-8")
    except Exception:
        log.warning("could not save design history", exc_info=True)


def _too_similar(brief: Dict[str, Any], history: List[Dict[str, Any]]) -> bool:
    ah = _hue(brief["palette"]["accent"])
    ph = _hue(brief["palette"]["primary"])
    for h in history[-6:]:
        if h.get("fp") == brief["fingerprint"]:
            return True
        score = 0
        score += _hue_gap(ph, h.get("primary_hue", -999)) < 30
        score += _hue_gap(ah, h.get("accent_hue", -999)) < 30
        score += brief["fonts"]["heading"] == h.get("heading")
        score += brief["bg_style"] == h.get("bg_style")
        score += brief["shape_style"] == h.get("shape_style")
        score += brief["cover_style"] == h.get("cover_style")
        score += brief["mirror"] == h.get("mirror")
        if score >= 5:
            return True
    return False


# --------------------------------------------------------------------------- LLM brief


def _llm_brief(topic: str, audience: str, tone: str, recent: List[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
    try:
        from app.services.llm_service import _extract_json_block, _get_client
    except Exception:
        return None
    client = _get_client()
    if not client:
        return None

    recent_txt = json.dumps(
        [
            {k: r.get(k) for k in ("concept", "accent_hue", "primary_hue", "heading", "bg_style", "shape_style")}
            for r in recent[-5:]
        ]
    )
    system = (
        "You are an art director. Invent ONE distinctive presentation design concept that suits the topic and "
        "audience. Be specific and unexpected; avoid default corporate blue unless the topic demands it. "
        "Return ONLY JSON."
    )
    user = (
        f"Topic: {topic}\nAudience: {audience}\nTone: {tone}\n"
        f"Recent decks by this user (do NOT resemble these): {recent_txt}\n\n"
        "Rules:\n"
        "- palette hex colours: bg must be LIGHT (a tinted off-white, not pure white every time); primary must be a "
        "DARK saturated colour (white text sits on it); accent is a vivid contrasting colour; text is a dark readable "
        "colour; surface is a pale tint used for bands/cards.\n"
        f"- fonts.heading and fonts.body must come from: {sorted(ALLOWED_FONTS)}\n"
        f"- shape_style in {SHAPE_STYLES}\n- cover_style in {COVER_STYLES}\n- bg_style in {BG_STYLES}\n"
        "- mirror: true or false (flips image/text sides)\n"
        'JSON: {"concept": "2-3 word name", "palette": {"primary":"#","accent":"#","bg":"#","text":"#","surface":"#"}, '
        '"fonts": {"heading":"","body":""}, "shape_style":"", "cover_style":"", "bg_style":"", "mirror": false}'
    )
    try:
        resp = client.messages.create(
            model=settings.CLAUDE_MODEL,
            max_tokens=700,
            system=system,
            messages=[{"role": "user", "content": user}],
        )
        return _sanitize_brief(_extract_json_block(resp.content[0].text))
    except Exception:
        log.info("LLM design brief failed, using procedural fallback", exc_info=True)
        return None


# --------------------------------------------------------------------------- public API


def create_design_brief(
    user_id: str,
    topic: str,
    audience: str = "",
    tone: str = "",
    template_id: Optional[str] = None,
) -> Dict[str, Any]:
    history = _load_history(user_id)
    brief: Optional[Dict[str, Any]] = _llm_brief(topic, audience, tone, history)
    if brief:
        brief["fingerprint"] = _fingerprint(brief)
        if _too_similar(brief, history):
            brief = None

    if brief is None:
        avoid = [h.get("accent_hue", -999) for h in history[-6:]] + [h.get("primary_hue", -999) for h in history[-6:]]
        for _ in range(12):
            brief = _procedural_brief(topic, tone, avoid)
            brief["fingerprint"] = _fingerprint(brief)
            if not _too_similar(brief, history):
                break

    brief["template_id"] = template_id
    _save_history(user_id, brief)
    return brief


def brief_to_theme_colors(brief: Dict[str, Any]) -> Dict[str, str]:
    """Shape expected by template_engine.build_presentation_from_template(theme_colors=...)."""
    p = brief["palette"]
    return {
        "primary": p["primary"],
        "accent": p["accent"],
        "bg": p["bg"],
        "text": p["text"],
        "shape_style": brief["shape_style"],
        "build_seed": brief.get("fingerprint", ""),
    }


def _brief_file(project_id: str) -> Path:
    return STORAGE_PATH / "exports" / project_id / "design_brief.json"


def load_project_brief(project_id: str) -> Optional[Dict[str, Any]]:
    try:
        return json.loads(_brief_file(project_id).read_text(encoding="utf-8"))
    except Exception:
        return None


def save_project_brief(project_id: str, brief: Dict[str, Any]) -> None:
    f = _brief_file(project_id)
    f.parent.mkdir(parents=True, exist_ok=True)
    f.write_text(json.dumps(brief, indent=2), encoding="utf-8")


# --------------------------------------------------------------------------- post-processor

_MIRROR_LAYOUTS = {"editorial_split", "feature_list", "image_text", "two_column"}


def _iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if sh.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _iter_shapes(sh.shapes)


def _apply_fonts(slide, heading: str, body: str) -> None:
    def style_tf(tf) -> None:
        for para in tf.paragraphs:
            for run in para.runs:
                size = run.font.size
                run.font.name = heading if (size is not None and size >= Pt(24)) else body

    for sh in _iter_shapes(slide.shapes):
        try:
            if sh.has_text_frame:
                style_tf(sh.text_frame)
            if getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells:
                        style_tf(cell.text_frame)
        except Exception:
            continue


# Navy shades hard-coded inside template_engine renderers (dark hero cover, diagram nodes).
_HARDCODED_NAVY = {(15, 23, 42), (23, 30, 74)}


def _recolor_hardcoded(slide, primary: str) -> None:
    target = RGBColor(*_rgb(primary))
    for sh in _iter_shapes(slide.shapes):
        try:
            if sh.shape_type == MSO_SHAPE_TYPE.AUTO_SHAPE and sh.fill.type == MSO_FILL.SOLID:
                c = sh.fill.fore_color.rgb
                if (c[0], c[1], c[2]) in _HARDCODED_NAVY:
                    sh.fill.fore_color.rgb = target
        except Exception:
            continue


def _send_to_back(slide, shape) -> None:
    tree = slide.shapes._spTree
    el = shape._element
    tree.remove(el)
    tree.insert(2, el)  # after nvGrpSpPr + grpSpPr => behind everything


def _add_rect(slide, left, top, width, height, rgb: str):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, height)
    shp.fill.solid()
    shp.fill.fore_color.rgb = RGBColor(*_rgb(rgb))
    shp.line.fill.background()
    shp.shadow.inherit = False
    return shp


def _add_motif(slide, style: str, sw: int, sh: int, accent: str, surface: str) -> None:
    if style == "top_rule":
        _send_to_back(slide, _add_rect(slide, 0, 0, sw, Inches(0.09), accent))
    elif style == "side_bar":
        _send_to_back(slide, _add_rect(slide, 0, 0, Inches(0.18), sh, accent))
    elif style == "corner_block":
        _send_to_back(slide, _add_rect(slide, Inches(0.75), sh - Inches(0.14), Inches(1.1), Inches(0.14), accent))
    elif style == "tinted_band":
        _send_to_back(slide, _add_rect(slide, 0, sh - Inches(0.6), sw, Inches(0.6), surface))


def _mirror_slide(slide, sw: int, sh: int) -> None:
    has_side_picture = any(
        s.shape_type == MSO_SHAPE_TYPE.PICTURE and s.width < int(sw * 0.75) for s in slide.shapes
    )
    if not has_side_picture:
        return
    footer_top = sh - Inches(0.6)
    for s in list(slide.shapes):
        if s.width >= int(sw * 0.92) or s.top >= footer_top:
            continue  # full-width bars and the slide-number footer stay put
        s.left = int(sw - s.left - s.width)


def apply_design_brief(pptx_path: Path, brief: Dict[str, Any], layout_types: Optional[List[str]] = None) -> None:
    """Restyle a freshly built deck in place. Never raises: a styling failure must not kill the export."""
    try:
        prs = Presentation(str(pptx_path))
        sw, sh = prs.slide_width, prs.slide_height
        pal = brief["palette"]
        heading, body = brief["fonts"]["heading"], brief["fonts"]["body"]

        for idx, slide in enumerate(prs.slides):
            ltype = layout_types[idx] if layout_types and idx < len(layout_types) else ""
            is_cover = ltype.startswith("title") or (not layout_types and idx == 0)

            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = RGBColor(*_rgb(pal["bg"]))

            if not is_cover:
                if brief.get("mirror") and (not ltype or ltype in _MIRROR_LAYOUTS):
                    _mirror_slide(slide, sw, sh)
                _add_motif(slide, brief.get("bg_style", "flat"), sw, sh, pal["accent"], pal.get("surface", pal["bg"]))

            _recolor_hardcoded(slide, pal["primary"])
            _apply_fonts(slide, heading, body)

        prs.save(str(pptx_path))
    except Exception:
        log.warning("apply_design_brief failed; deck left with default styling", exc_info=True)
