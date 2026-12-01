import hashlib
import io
import re
from pathlib import Path
from typing import Any, Dict, List, Tuple

import fitz
import pdfplumber
from docx import Document as DocxDocument
from PIL import Image
from pptx import Presentation

try:
    import pytesseract
    HAS_TESSERACT = True
except Exception:
    HAS_TESSERACT = False


def chunk_text(text: str, max_chars: int = 2800, overlap: int = 300) -> List[str]:
    clean = re.sub(r"\n{3,}", "\n\n", text).strip()
    if not clean:
        return []
    if len(clean) <= max_chars:
        return [clean]
    chunks: List[str] = []
    start = 0
    while start < len(clean):
        end = min(len(clean), start + max_chars)
        if end < len(clean):
            split_pos = clean.rfind("\n", start + max_chars // 2, end)
            if split_pos != -1:
                end = split_pos
        chunks.append(clean[start:end].strip())
        if end >= len(clean):
            break
        start = max(0, end - overlap)
    return chunks


def _save_extracted_image(
    img_bytes: bytes,
    ext: str,
    out_dir: Path,
    prefix: str,
    caption: str = "",
) -> Dict[str, Any] | None:
    try:
        pil_img = Image.open(io.BytesIO(img_bytes))
        w, h = pil_img.size
        if w < 140 or h < 140:
            return None
        digest = hashlib.sha1(img_bytes).hexdigest()[:12]
        safe_ext = ext.lower().lstrip(".")
        if safe_ext not in ("png", "jpg", "jpeg", "webp"):
            safe_ext = "png"
            buf = io.BytesIO()
            pil_img.convert("RGB").save(buf, format="PNG")
            img_bytes = buf.getvalue()
        fname = f"{prefix}_{digest}.{safe_ext}"
        fpath = out_dir / fname
        fpath.write_bytes(img_bytes)
        return {
            "filename": fname,
            "file_path": str(fpath),
            "width": w,
            "height": h,
            "caption": caption,
        }
    except Exception:
        return None


def parse_pdf(file_path: Path, assets_out_dir: Path) -> Dict[str, Any]:
    doc = fitz.open(str(file_path))
    pages_text: List[str] = []
    headings: List[str] = []
    tables: List[Dict[str, Any]] = []
    extracted_images: List[Dict[str, Any]] = []
    references: List[str] = []

    for page_idx, page in enumerate(doc):
        text = page.get_text("text") or ""
        if len(text.strip()) < 40 and HAS_TESSERACT:
            try:
                pix = page.get_pixmap(dpi=180)
                img = Image.open(io.BytesIO(pix.tobytes("png")))
                text = pytesseract.image_to_string(img)
            except Exception:
                pass

        pages_text.append(f"[Page {page_idx + 1}]\n{text.strip()}")

        blocks = page.get_text("dict").get("blocks", [])
        for b in blocks:
            for line in b.get("lines", []):
                spans = line.get("spans", [])
                if not spans:
                    continue
                line_text = "".join(s.get("text", "") for s in spans).strip()
                max_size = max(s.get("size", 0) for s in spans)
                if 4 <= len(line_text) <= 120 and max_size >= 13.0:
                    if line_text not in headings:
                        headings.append(line_text)

        for img_idx, img_info in enumerate(page.get_images(full=True)):
            xref = img_info[0]
            try:
                base_img = doc.extract_image(xref)
                img_bytes = base_img.get("image")
                ext = base_img.get("ext", "png")
                if img_bytes:
                    caption = f"{file_path.stem} - Page {page_idx + 1} Figure {img_idx + 1}"
                    saved = _save_extracted_image(
                        img_bytes,
                        ext,
                        assets_out_dir,
                        f"pdf_{file_path.stem[:12]}_p{page_idx+1}",
                        caption=caption,
                    )
                    if saved:
                        extracted_images.append(saved)
            except Exception:
                continue

    try:
        with pdfplumber.open(str(file_path)) as pdf:
            for p_idx, p in enumerate(pdf.pages[:25]):
                found_tables = p.extract_tables() or []
                for t in found_tables:
                    cleaned = [
                        [(cell or "").strip().replace("\n", " ") for cell in row]
                        for row in t
                        if any(cell and cell.strip() for cell in row)
                    ]
                    if len(cleaned) >= 2 and len(cleaned[0]) >= 2:
                        tables.append(
                            {
                                "source": f"{file_path.name} (p.{p_idx + 1})",
                                "headers": cleaned[0][:6],
                                "rows": [r[:6] for r in cleaned[1:8]],
                            }
                        )
    except Exception:
        pass

    full_text = "\n\n".join(pages_text)
    ref_match = re.search(r"(?:References|Bibliography)\s*\n([\s\S]{50,4000})$", full_text, re.IGNORECASE)
    if ref_match:
        raw_refs = [r.strip() for r in ref_match.group(1).split("\n") if len(r.strip()) > 15]
        references = raw_refs[:15]

    return {
        "filename": file_path.name,
        "type": "pdf",
        "text": full_text,
        "chunks": chunk_text(full_text),
        "headings": headings[:35],
        "tables": tables[:8],
        "images": extracted_images[:12],
        "references": references,
    }


def parse_pptx(file_path: Path, assets_out_dir: Path) -> Dict[str, Any]:
    prs = Presentation(str(file_path))
    slides_text: List[str] = []
    headings: List[str] = []
    tables: List[Dict[str, Any]] = []
    extracted_images: List[Dict[str, Any]] = []

    for idx, slide in enumerate(prs.slides):
        s_lines: List[str] = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                txt = shape.text_frame.text.strip()
                if txt:
                    s_lines.append(txt)
                    if shape == slide.shapes.title:
                        headings.append(txt)
            if shape.has_table:
                tbl = shape.table
                rows = [[c.text.strip().replace("\n", " ") for c in r.cells] for r in tbl.rows]
                if len(rows) >= 2:
                    tables.append(
                        {
                            "source": f"{file_path.name} (Slide {idx + 1})",
                            "headers": rows[0][:6],
                            "rows": [r[:6] for r in rows[1:8]],
                        }
                    )
            if shape.shape_type == 13:
                try:
                    img = shape.image
                    saved = _save_extracted_image(
                        img.blob,
                        img.ext,
                        assets_out_dir,
                        f"pptx_{file_path.stem[:12]}_s{idx+1}",
                        caption=f"{file_path.name} - Slide {idx + 1}",
                    )
                    if saved:
                        extracted_images.append(saved)
                except Exception:
                    pass
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            notes = slide.notes_slide.notes_text_frame.text.strip()
            if notes:
                s_lines.append(f"[Speaker Notes]: {notes}")
        slides_text.append(f"[Slide {idx + 1}]\n" + "\n".join(s_lines))

    full_text = "\n\n".join(slides_text)
    return {
        "filename": file_path.name,
        "type": "pptx",
        "text": full_text,
        "chunks": chunk_text(full_text),
        "headings": headings[:35],
        "tables": tables[:8],
        "images": extracted_images[:12],
        "references": [],
    }


def parse_docx(file_path: Path, assets_out_dir: Path) -> Dict[str, Any]:
    doc = DocxDocument(str(file_path))
    paras: List[str] = []
    headings: List[str] = []
    tables: List[Dict[str, Any]] = []
    extracted_images: List[Dict[str, Any]] = []

    for p in doc.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        paras.append(t)
        style_name = (p.style.name if p.style else "") or ""
        if style_name.startswith("Heading") or style_name in ("Title", "Subtitle"):
            headings.append(t)
        elif len(t) <= 85 and not t.endswith((".", ",", ";")) and t[0].isupper():
            headings.append(t)

    for idx, t in enumerate(doc.tables):
        rows = [[c.text.strip().replace("\n", " ") for c in r.cells] for r in t.rows]
        if len(rows) >= 2:
            tables.append(
                {
                    "source": f"{file_path.name} (Table {idx + 1})",
                    "headers": rows[0][:6],
                    "rows": [r[:6] for r in rows[1:8]],
                }
            )

    for rel_idx, rel in enumerate(doc.part.rels.values()):
        if "image" in rel.target_ref:
            try:
                blob = rel.target_part.blob
                ext = Path(rel.target_ref).suffix.lstrip(".") or "png"
                saved = _save_extracted_image(
                    blob,
                    ext,
                    assets_out_dir,
                    f"docx_{file_path.stem[:12]}_{rel_idx}",
                    caption=f"{file_path.name} - Embedded Image {rel_idx + 1}",
                )
                if saved:
                    extracted_images.append(saved)
            except Exception:
                pass

    full_text = "\n\n".join(paras)
    return {
        "filename": file_path.name,
        "type": "docx",
        "text": full_text,
        "chunks": chunk_text(full_text),
        "headings": headings[:35],
        "tables": tables[:8],
        "images": extracted_images[:12],
        "references": [],
    }


def parse_txt(file_path: Path) -> Dict[str, Any]:
    text = file_path.read_text(encoding="utf-8", errors="ignore")
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    headings = [ln.lstrip("# ") for ln in lines if len(ln) < 90 and (ln.isupper() or ln.startswith("#"))][:25]
    return {
        "filename": file_path.name,
        "type": "txt",
        "text": text,
        "chunks": chunk_text(text),
        "headings": headings,
        "tables": [],
        "images": [],
        "references": [],
    }


def parse_uploaded_files(
    file_paths: List[Path], assets_out_dir: Path
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    parsed_docs: List[Dict[str, Any]] = []
    all_images: List[Dict[str, Any]] = []

    for fp in file_paths:
        ext = fp.suffix.lower()
        if ext == ".pdf":
            res = parse_pdf(fp, assets_out_dir)
        elif ext in (".pptx", ".potx"):
            res = parse_pptx(fp, assets_out_dir)
        elif ext == ".docx":
            res = parse_docx(fp, assets_out_dir)
        else:
            res = parse_txt(fp)
        parsed_docs.append(res)
        for img in res.get("images", []):
            img["source_doc"] = fp.name
            all_images.append(img)

    return parsed_docs, all_images

