import hashlib
import uuid
from io import BytesIO
from typing import Any, Dict, Optional, Set

import httpx
from PIL import Image, ImageDraw, ImageFont

from app.config import ASSETS_DIR, settings


def _is_bad_image_candidate(url: str, title: str = "") -> bool:
    combined = f"{url} {title}".lower()
    blocked_terms = (
        "template",
        "powerpoint",
        "pptx",
        "keynote",
        "google-slides",
        "slide-design",
        "editable",
        "mockup",
        "dreamstime",
        "shutterstock",
        "istockphoto",
        "alamy",
        "123rf",
        "depositphotos",
    )
    return any(term in combined for term in blocked_terms)


def _download_and_save_image(url: str, prefix: str = "web") -> Optional[Dict[str, Any]]:
    try:
        with httpx.Client(timeout=10.0, follow_redirects=True) as client:
            resp = client.get(url, headers={"User-Agent": "SlidoraBot/1.0"})
            if resp.status_code != 200:
                return None
            content_type = resp.headers.get("content-type", "")
            if "image" not in content_type and not any(
                url.lower().endswith(ext) for ext in (".jpg", ".jpeg", ".png", ".webp")
            ):
                return None
            digest = hashlib.sha1(resp.content).hexdigest()[:12]
            fname = f"{prefix}_{digest}.jpg"
            fpath = ASSETS_DIR / fname
            img = Image.open(BytesIO(resp.content)).convert("RGB")
            w, h = img.size
            if w < 150 or h < 150 or h > int(w * 1.35):
                return None
            img.save(fpath, format="JPEG", quality=88)
            return {"filename": fname, "file_path": str(fpath), "width": w, "height": h}
    except Exception:
        return None


def _generate_procedural_visual(keyword: str) -> Dict[str, Any]:
    w, h = 960, 640
    img = Image.new("RGB", (w, h), "#0F172A")
    draw = ImageDraw.Draw(img)

    for i in range(0, h, 8):
        ratio = i / h
        draw.rectangle(
            [0, i, w, i + 8],
            fill=(int(15 + ratio * 25), int(23 + ratio * 35), int(42 + ratio * 65)),
        )

    draw.ellipse([620, 70, 900, 350], outline="#38BDF8", width=3)
    draw.ellipse([670, 120, 850, 300], outline="#818CF8", width=2)
    draw.rectangle([80, 110, 520, 510], outline="#334155", width=2)

    bars = [140, 220, 180, 290, 250]
    colors = ["#38BDF8", "#6366F1", "#8B5CF6", "#10B981", "#F59E0B"]
    for idx, bh in enumerate(bars):
        x0 = 120 + idx * 72
        draw.rounded_rectangle([x0, 460 - bh, x0 + 48, 460], radius=8, fill=colors[idx])

    try:
        font_lg = ImageFont.truetype("arialbd.ttf", 26)
        font_sm = ImageFont.truetype("arial.ttf", 16)
    except Exception:
        font_lg = font_sm = ImageFont.load_default()

    label = (keyword or "Visual Concept").strip()[:42]
    draw.text((84, 540), f"SLIDORA VISUAL  •  {label.upper()}", fill="#E2E8F0", font=font_sm)
    draw.text((120, 135), label, fill="#F8FAFC", font=font_lg)

    fname = f"visual_{uuid.uuid4().hex[:10]}.png"
    fpath = ASSETS_DIR / fname
    img.save(fpath, format="PNG")
    return {"filename": fname, "file_path": str(fpath), "width": w, "height": h}


def fetch_web_image(keyword: str, exclude_urls: Optional[Set[str]] = None) -> Dict[str, Any]:
    query = (keyword or "presentation diagram").strip()
    excluded = exclude_urls or set()

    if settings.GOOGLE_CSE_API_KEY and settings.GOOGLE_CSE_CX:
        try:
            with httpx.Client(timeout=8.0) as client:
                r = client.get(
                    "https://www.googleapis.com/customsearch/v1",
                    params={
                        "key": settings.GOOGLE_CSE_API_KEY,
                        "cx": settings.GOOGLE_CSE_CX,
                        "q": query,
                        "searchType": "image",
                        "num": 5,
                        "safe": "active",
                    },
                )
                for item in r.json().get("items", []):
                    link = item.get("link", "")
                    title = item.get("title", "")
                    if not link or link in excluded or _is_bad_image_candidate(link, title):
                        continue
                    ctx = item.get("image", {}).get("contextLink", link)
                    saved = _download_and_save_image(link, prefix="gcse")
                    if saved:
                        saved["source_url"] = link
                        saved["attribution"] = f"Web Image via Google Search ({ctx})"
                        return saved
        except Exception:
            pass

    if settings.UNSPLASH_ACCESS_KEY:
        try:
            with httpx.Client(timeout=8.0) as client:
                r = client.get(
                    "https://api.unsplash.com/search/photos",
                    params={"query": query, "per_page": 5, "orientation": "landscape"},
                    headers={"Authorization": f"Client-ID {settings.UNSPLASH_ACCESS_KEY}"},
                )
                for item in r.json().get("results", []):
                    img_url = item.get("urls", {}).get("regular", "")
                    desc = item.get("alt_description") or item.get("description") or ""
                    if not img_url or img_url in excluded or _is_bad_image_candidate(img_url, desc):
                        continue
                    author = item.get("user", {}).get("name", "Unsplash Creator")
                    html_link = item.get("links", {}).get("html", "https://unsplash.com")
                    saved = _download_and_save_image(img_url, prefix="unsplash")
                    if saved:
                        saved["source_url"] = img_url
                        saved["attribution"] = f"Photo by {author} on Unsplash ({html_link})"
                        return saved
        except Exception:
            pass

    if settings.PEXELS_API_KEY:
        try:
            with httpx.Client(timeout=8.0) as client:
                r = client.get(
                    "https://api.pexels.com/v1/search",
                    params={"query": query, "per_page": 5, "orientation": "landscape"},
                    headers={"Authorization": settings.PEXELS_API_KEY},
                )
                for p in r.json().get("photos", []):
                    img_url = p.get("src", {}).get("large", "")
                    alt = p.get("alt") or ""
                    if not img_url or img_url in excluded or _is_bad_image_candidate(img_url, alt):
                        continue
                    author = p.get("photographer", "Pexels Creator")
                    page_url = p.get("url", "https://pexels.com")
                    saved = _download_and_save_image(img_url, prefix="pexels")
                    if saved:
                        saved["source_url"] = img_url
                        saved["attribution"] = f"Photo by {author} on Pexels ({page_url})"
                        return saved
        except Exception:
            pass

    try:
        from ddgs import DDGS

        with DDGS() as ddgs:
            results = list(ddgs.images(query, max_results=8, safesearch="on"))
            for item in results:
                img_url = item.get("image", "")
                title = item.get("title", "Web Image")
                if not img_url or img_url in excluded or _is_bad_image_candidate(img_url, title):
                    continue
                page_url = item.get("url", img_url)
                saved = _download_and_save_image(img_url, prefix="web")
                if saved:
                    saved["source_url"] = img_url
                    saved["attribution"] = f"{title} ({page_url})"
                    return saved
    except Exception:
        pass

    vis = _generate_procedural_visual(query)
    vis["source_url"] = f"slidora://generated-visual/{uuid.uuid4().hex[:8]}"
    vis["attribution"] = f"Slidora Generated Visual for '{query}'"
    return vis