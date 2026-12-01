import json
import re
import secrets
from typing import Any, Dict, List, Optional, Set

import httpx
from anthropic import Anthropic

from app.config import settings

try:
    from ddgs import DDGS
except Exception:
    DDGS = None  # type: ignore


def _get_client() -> Optional[Anthropic]:
    if settings.ANTHROPIC_API_KEY and not settings.ANTHROPIC_API_KEY.startswith("sk-ant-xxx"):
        return Anthropic(api_key=settings.ANTHROPIC_API_KEY)
    return None


def _extract_json_block(raw: str) -> Dict[str, Any]:
    text = (raw or "").strip()
    if text.startswith("```"):
        lines = text.splitlines()
        lines = lines[1:]
        if lines and lines[-1].strip().startswith("```"):
            lines = lines[:-1]
        text = "\n".join(lines).strip()

    brace_start = text.find("{")
    brace_end = text.rfind("}")
    if brace_start != -1 and brace_end != -1 and brace_end >= brace_start:
        text = text[brace_start : brace_end + 1]
    return json.loads(text)


def _is_generic_untitled(text: str) -> bool:
    t = re.sub(r"\s+", " ", (text or "")).strip().lower()
    return not t or t.startswith("untitled") or t in ("presentation", "presentation overview", "new presentation")


def _clean_sentence(text: str, max_len: int = 210) -> str:
    t = re.sub(r"\s+", " ", (text or "")).strip()
    t = re.sub(r"^(?:[A-Z][a-z]{2,8}\s+\d{1,2},\s+\d{4}\s*[·•\-—–:]\s*)", "", t)
    t = re.sub(r"^(?:Summary|Abstract|Overview)\s*[:\-—–]?\s+", "", t, flags=re.IGNORECASE)
    t = re.sub(r"\s*\[\d+\]\s*", " ", t).strip()
    if len(t) <= max_len:
        return t
    cut = t[:max_len].rsplit(" ", 1)[0].strip(" ,;:-—–")
    return cut + "." if cut and not cut.endswith((".", "!", "?")) else cut


def _is_noise_or_metadata_sentence(text: str) -> bool:
    low = text.lower()
    noise_markers = (
        "department of ",
        "university",
        "guide:",
        "guided by",
        "submitted by",
        "roll no",
        "ieee",
        "issn",
        "doi:",
        "et al.",
        "all rights reserved",
        "corresponding author",
        "email:",
        "@",
    )
    if any(m in low for m in noise_markers):
        return True
    alpha = [c for c in text if c.isalpha()]
    if alpha and sum(1 for c in alpha if c.isupper()) / len(alpha) > 0.55:
        return True
    return False


def _normalize_topic_title(raw_topic: str) -> str:
    cleaned = re.sub(
        r"^(?:create\s+(?:a\s+)?)?(?:ppt|pptx|presentation|slides|deck)\s+(?:of|on|about|for)\s+",
        "",
        (raw_topic or "").strip(),
        flags=re.IGNORECASE,
    ).strip()
    if not cleaned:
        return "Presentation Overview"
    return cleaned.title() if cleaned.islower() else cleaned


def _core_subject(topic: str) -> str:
    t = _normalize_topic_title(topic)
    if ":" in t:
        left = t.split(":", 1)[0].strip()
        if len(left) >= 3:
            return left
    return t


def _secure_shuffle(items: List[Any]) -> List[Any]:
    arr = list(items)
    for i in range(len(arr) - 1, 0, -1):
        j = secrets.randbelow(i + 1)
        arr[i], arr[j] = arr[j], arr[i]
    return arr


def _derive_heading_from_sentence(sentence: str, fallback: str) -> str:
    words = re.findall(r"[A-Za-z0-9\-']+", sentence)
    stop = {
        "the",
        "a",
        "an",
        "of",
        "in",
        "on",
        "at",
        "to",
        "for",
        "with",
        "and",
        "or",
        "is",
        "are",
        "was",
        "were",
        "be",
        "been",
        "being",
        "as",
        "by",
        "that",
        "this",
        "it",
        "its",
        "from",
        "into",
        "has",
        "have",
        "had",
        "can",
        "will",
        "their",
        "they",
        "also",
        "then",
        "when",
        "each",
    }
    content_words = [w for w in words if w.lower() not in stop and len(w) > 2]
    if len(content_words) >= 2:
        title = " ".join(w.capitalize() if w.islower() else w for w in content_words[:3])
        return title[:32]
    return fallback[:32]


def _fetch_wikipedia_notes(topic: str) -> Dict[str, Any]:
    subject = _core_subject(topic)
    if not subject or _is_generic_untitled(subject):
        return {"extract": "", "sentences": [], "sections": []}

    headers = {"User-Agent": "SlidoraPresentationBot/1.0 (contact@slidora.local)"}
    ignored_sections = {
        "see also",
        "references",
        "external links",
        "notes",
        "further reading",
        "background",
        "overview",
        "introduction",
        "bibliography",
        "sources",
    }

    try:
        with httpx.Client(timeout=8.0, follow_redirects=True, headers=headers) as client:
            resolve_resp = client.get(
                "https://en.wikipedia.org/w/api.php",
                params={
                    "action": "query",
                    "titles": subject,
                    "redirects": 1,
                    "format": "json",
                },
            )
            page_title = ""
            if resolve_resp.status_code == 200:
                pages = ((resolve_resp.json().get("query") or {}).get("pages")) or {}
                for pid, pinfo in pages.items():
                    if str(pid) != "-1" and pinfo.get("title"):
                        page_title = pinfo["title"]
                        break

            if not page_title:
                os_resp = client.get(
                    "https://en.wikipedia.org/w/api.php",
                    params={
                        "action": "opensearch",
                        "search": subject,
                        "limit": 1,
                        "namespace": 0,
                        "format": "json",
                    },
                )
                if os_resp.status_code == 200:
                    data = os_resp.json()
                    if isinstance(data, list) and len(data) > 1 and data[1]:
                        page_title = data[1][0]

            if not page_title:
                return {"extract": "", "sentences": [], "sections": []}

            ext_resp = client.get(
                "https://en.wikipedia.org/w/api.php",
                params={
                    "action": "query",
                    "prop": "extracts",
                    "exintro": 1,
                    "explaintext": 1,
                    "titles": page_title,
                    "format": "json",
                },
            )
            extract = ""
            if ext_resp.status_code == 200:
                pages = ((ext_resp.json().get("query") or {}).get("pages")) or {}
                for pinfo in pages.values():
                    if pinfo.get("extract"):
                        extract = pinfo["extract"].strip()
                        break

            sec_resp = client.get(
                "https://en.wikipedia.org/w/api.php",
                params={
                    "action": "parse",
                    "page": page_title,
                    "prop": "sections",
                    "format": "json",
                },
            )
            sections: List[str] = []
            if sec_resp.status_code == 200:
                raw_secs = ((sec_resp.json().get("parse") or {}).get("sections")) or []
                for s in raw_secs:
                    if str(s.get("toclevel", "1")) != "1":
                        continue
                    line = re.sub(r"\[[^\]]*\]", "", s.get("line") or "").strip()
                    if line and line.lower() not in ignored_sections and 3 <= len(line) <= 34:
                        sections.append(line)

            sentences = [
                _clean_sentence(part, 200)
                for part in re.split(r"(?<=[.!?])\s+", extract)
                if 38 <= len(part.strip()) <= 280
            ]
            return {"extract": extract, "sentences": sentences[:18], "sections": sections[:10]}
    except Exception:
        return {"extract": "", "sentences": [], "sections": []}


def _research_topic_from_web(topic: str) -> Dict[str, Any]:
    if _is_generic_untitled(topic):
        return {"notes": "", "sentences": [], "subtopics": [], "metrics": []}

    full_topic = _normalize_topic_title(topic)
    subject = _core_subject(topic)

    notes_lines: List[str] = []
    sentences: List[str] = []
    subtopics: List[str] = []
    metrics: List[Dict[str, Any]] = []
    seen_norms: Set[str] = set()
    seen_metrics: Set[str] = set()

    def add_sentence(raw_s: str, source_tag: str = "Web") -> None:
        cleaned = _clean_sentence(raw_s, 195)
        if cleaned.endswith("..."):
            cleaned = cleaned[:-3].rsplit(" ", 1)[0].strip(" ,;:-—–") + "."
        words = cleaned.split()
        if len(words) < 7 or len(cleaned) < 40 or _is_noise_or_metadata_sentence(cleaned):
            return
        norm_prefix = re.sub(r"[^a-z0-9]+", " ", cleaned.lower()).strip()[:65]
        sig = " ".join(re.findall(r"[a-z0-9]+", cleaned.lower())[:6])
        if norm_prefix in seen_norms or sig in seen_norms:
            return
        seen_norms.add(norm_prefix)
        seen_norms.add(sig)
        sentences.append(cleaned)
        notes_lines.append(f"- {cleaned} [{source_tag}]")

    def add_metrics_from_text(raw_t: str, source_tag: str = "Web") -> None:
        for m in re.finditer(
            r"\b([A-Z][A-Za-z0-9\-\(\)/ ]{3,28}?)\s*(?:achieved|reached|scored|accuracy|rate|of|:|=)\s*(\d{2}(?:\.\d{1,2})?)\s*%",
            raw_t,
        ):
            label = re.sub(r"\s+", " ", m.group(1)).strip(" .,:;-—–")
            val = float(m.group(2))
            mkey = f"{label.lower()}_{val}"
            if 10.0 <= val <= 100.0 and len(label) >= 4 and mkey not in seen_metrics and len(metrics) < 5:
                seen_metrics.add(mkey)
                metrics.append({"label": label[:28], "value": val, "highlight": len(metrics) == 0})
                notes_lines.append(f"- Metric: {label} = {val}% [{source_tag}]")

    wiki = _fetch_wikipedia_notes(full_topic)
    for sec in wiki.get("sections") or []:
        if sec not in subtopics:
            subtopics.append(sec)
    for ws in wiki.get("sentences") or []:
        add_sentence(ws, "Wikipedia")
    if wiki.get("extract"):
        add_metrics_from_text(wiki["extract"], "Wikipedia")

    if DDGS is not None:
        queries = [
            f"{subject} definition history milestones",
            f"{subject} key applications real world use cases",
            f"{subject} benefits impact statistics",
            f"{subject} challenges risks future trends",
        ]
        try:
            with DDGS() as ddgs:
                for q in queries:
                    results = list(ddgs.text(q, max_results=5, safesearch="on"))
                    for item in results:
                        body = re.sub(r"\s+", " ", (item.get("body") or "")).strip()
                        for part in re.split(r"(?<=[.!?])\s+", body):
                            add_sentence(part, "Web")
                        add_metrics_from_text(body, "Web")
        except Exception:
            pass

    return {
        "notes": "\n".join(notes_lines[:55]),
        "sentences": sentences[:45],
        "subtopics": subtopics[:10],
        "metrics": metrics[:5],
    }


def _should_include_architecture_diagram(
    topic: str,
    merged_summary: str,
    web_research: Dict[str, Any],
    num_slides: int,
) -> bool:
    if num_slides < 6:
        return False

    combined_text = " ".join(
        [
            topic or "",
            merged_summary[:3000] or "",
            " ".join(web_research.get("subtopics") or []),
        ]
    ).lower()

    diagram_signals = (
        "system architecture",
        "software architecture",
        "data pipeline",
        "ml pipeline",
        "workflow",
        "end-to-end pipeline",
        "microservices",
        "etl",
        "protocol",
    )
    return any(sig in combined_text for sig in diagram_signals)


def _extract_multi_doc_corpus(parsed_docs: List[Dict[str, Any]]) -> Dict[str, Any]:
    if not parsed_docs:
        return {
            "titles": [],
            "merged_title": "",
            "per_doc": [],
            "metrics": [],
            "balanced_sentences": [],
            "headings": [],
            "tables": [],
            "refs": [],
        }

    doc_titles: List[str] = []
    per_doc_info: List[Dict[str, Any]] = []
    all_metrics: List[Dict[str, Any]] = []
    all_headings: List[str] = []
    all_tables: List[Dict[str, Any]] = []
    all_refs: List[str] = []
    seen_metric_keys = set()
    seen_sentences = set()

    for doc in parsed_docs:
        fname = doc["filename"]
        raw_text = doc.get("text", "")
        cleaned_text = re.sub(r"\[(?:Page|Slide)\s+\d+\]\s*", "", raw_text)
        lines = [ln.strip() for ln in cleaned_text.splitlines() if ln.strip()]

        d_title = ""
        for ln in lines[:12]:
            if (
                10 <= len(ln) <= 130
                and not _is_noise_or_metadata_sentence(ln)
                and not ln.lower().startswith(("abstract", "introduction", "keywords", "table of", "i."))
            ):
                d_title = ln
                break
        if not d_title:
            d_title = _normalize_topic_title(fname.rsplit(".", 1)[0])
        doc_titles.append(d_title)

        doc_metrics: List[str] = []
        for m in re.finditer(
            r"\b([A-Z][A-Za-z0-9\-]+(?:\s+[A-Za-z0-9\-]+){0,3})\s+(?:achieved|reached|obtained|scored|accuracy|of|:)\s*(\d{2}(?:\.\d{1,2})?)\s*%",
            cleaned_text,
        ):
            label = re.sub(r"\s+", " ", m.group(1)).strip(" .,:;-—–")
            val = float(m.group(2))
            key = f"{label.lower()}_{val}"
            if 40.0 <= val <= 100.0 and 4 <= len(label) <= 28 and key not in seen_metric_keys:
                seen_metric_keys.add(key)
                all_metrics.append({"label": label, "value": val, "source": fname})
                doc_metrics.append(f"{label}: {val}%")
            if len(all_metrics) >= 6:
                break

        doc_sents: List[str] = []
        for s in re.split(r"(?<=[.!?])\s+", cleaned_text):
            clean_s = re.sub(r"\s+", " ", s).strip()
            norm = clean_s.lower()[:80]
            if (
                42 <= len(clean_s) <= 240
                and not _is_noise_or_metadata_sentence(clean_s)
                and norm not in seen_sentences
            ):
                seen_sentences.add(norm)
                doc_sents.append(clean_s)

        extracted_secs = list(doc.get("headings", []))
        for ln in lines:
            m_sec = re.match(r"^(?:[IVX]+\.|[0-9]+\.)\s+([A-Z][A-Za-z0-9\s\-&]{3,36})$", ln)
            if m_sec:
                sec_name = m_sec.group(1).strip().title()
                if sec_name not in extracted_secs:
                    extracted_secs.append(sec_name)

        doc_headings = [h for h in extracted_secs if 4 <= len(h) <= 45]
        all_headings.extend(doc_headings)
        all_tables.extend(doc.get("tables", []))
        all_refs.extend(doc.get("references", []))

        per_doc_info.append(
            {
                "filename": fname,
                "title": d_title,
                "headings": doc_headings[:10],
                "sentences": doc_sents[:45],
                "metrics": doc_metrics[:5],
                "summary_point": doc_sents[0] if doc_sents else f"Core findings from {d_title}.",
                "method_point": doc_sents[1] if len(doc_sents) > 1 else f"Analytical framework in {fname}.",
                "limitation_point": doc_sents[-1] if len(doc_sents) > 2 else "Scope and dataset considerations.",
            }
        )

    balanced_sentences: List[str] = []
    max_len = max((len(d["sentences"]) for d in per_doc_info), default=0)
    for i in range(max_len):
        for d in per_doc_info:
            if i < len(d["sentences"]):
                tag = f" [{d['filename'].rsplit('.', 1)[0][:18]}]" if len(parsed_docs) >= 2 else ""
                balanced_sentences.append(f"{d['sentences'][i]}{tag}")

    merged_title = (
        doc_titles[0]
        if len(doc_titles) == 1
        else f"Synthesis: {doc_titles[0][:42]} & {len(doc_titles) - 1} More Source(s)"
    )

    return {
        "titles": doc_titles,
        "merged_title": merged_title,
        "per_doc": per_doc_info,
        "metrics": all_metrics,
        "balanced_sentences": balanced_sentences[:100],
        "headings": all_headings[:30],
        "tables": all_tables[:6],
        "refs": all_refs[:12],
    }


def summarize_documents(parsed_docs: List[Dict[str, Any]]) -> str:
    if not parsed_docs:
        return ""

    client = _get_client()
    per_doc_summaries: List[str] = []

    for doc in parsed_docs:
        fname = doc["filename"]
        chunks = doc.get("chunks", [])[:5]
        tables = doc.get("tables", [])[:2]
        refs = doc.get("references", [])[:8]

        if client:
            joined_chunks = "\n---\n".join(chunks)[:12000]
            prompt = (
                f"Summarize the following source document '{fname}' faithfully into structured notes.\n"
                f"Rules:\n"
                f"- Preserve exact metrics, names, facts, findings, and limitations.\n"
                f"- Tag every major point with [{fname}].\n"
                f"- Never invent facts not present in the text.\n\n"
                f"Document text:\n{joined_chunks}\n\n"
                f"Extracted tables: {json.dumps(tables)}\n"
                f"References: {json.dumps(refs)}"
            )
            try:
                resp = client.messages.create(
                    model=settings.CLAUDE_MODEL,
                    max_tokens=1400,
                    messages=[{"role": "user", "content": prompt}],
                )
                per_doc_summaries.append(f"### Source: {fname}\n{resp.content[0].text}")
                continue
            except Exception:
                pass

        corpus = _extract_multi_doc_corpus([doc])
        bullet_summary = "\n".join(f"- {s} [{fname}]" for s in corpus["balanced_sentences"][:20])
        if corpus["metrics"]:
            m_str = ", ".join(f"{m['label']}: {m['value']}%" for m in corpus["metrics"])
            bullet_summary += f"\n- Quantitative Metrics: {m_str} [{fname}]"
        per_doc_summaries.append(f"### Source: {fname}\n{bullet_summary}")

    return "\n\n".join(per_doc_summaries)


def generate_presentation_outline(
    topic: str,
    merged_summary: str,
    num_slides: int,
    audience: str,
    tone: str,
    language: str,
    include_notes: bool,
    doc_names: List[str],
    parsed_docs: Optional[List[Dict[str, Any]]] = None,
    text_density: str = "concise",
) -> Dict[str, Any]:
    has_files = len(doc_names) > 0
    client = _get_client()
    corpus = _extract_multi_doc_corpus(parsed_docs or [])

    if not _is_generic_untitled(topic):
        effective_topic = _normalize_topic_title(topic)
    elif corpus.get("merged_title"):
        effective_topic = corpus["merged_title"]
    elif doc_names:
        effective_topic = _normalize_topic_title(doc_names[0].rsplit(".", 1)[0])
    else:
        effective_topic = "Presentation Overview"

    web_research = (
        _research_topic_from_web(effective_topic)
        if not has_files
        else {"notes": "", "sentences": [], "subtopics": [], "metrics": []}
    )
    build_nonce = secrets.token_hex(4)

    combined_notes = "\n\n".join([part for part in [merged_summary[:14000], web_research.get("notes", "")] if part])

    system_prompt = (
        "You are Slidora's AI presentation designer, matching Gamma's visual variety and scannability. "
        "Create rich, substantive, non-repetitive slides strictly focused on the exact topic and provided source/research notes. "
        "Available layout_type values: 'title_dark_hero', 'title_centered', 'title_split_band', 'title', "
        "'spotlight_quote', 'bento_asymmetric', 'editorial_split', 'feature_list', 'two_column', "
        "'kpi_hero', 'timeline_steps', 'three_cards', 'grid_2x2', 'architecture_diagram', 'benchmark_chart', 'table'. "
        "Use 'architecture_diagram' ONLY when the topic or source notes explicitly describe a system architecture, "
        "data/ML pipeline, or technical workflow."
    )

    user_prompt = (
        f"Create a {num_slides}-slide presentation outline in {language} (Build ID: {build_nonce}).\n"
        f"Topic: {effective_topic}\n"
        f"Audience: {audience} | Tone: {tone} | Text Density: {text_density}\n"
        f"Uploaded Files ({len(doc_names)}): {json.dumps(doc_names)}\n\n"
        f"Research & Source Notes:\n{combined_notes or 'Generate clear, distinct, detailed slides directly about the topic.'}\n\n"
        "Never repeat the same layout_type on consecutive slides, and never copy the same bullet across slides.\n"
        'Return ONLY valid JSON: {"deck_title": "...", "slides": [{"eyebrow": "...", "layout_type": "...", '
        '"title": "...", "subtitle": "...", "bullets": [...], "right_bullets": [...], "table_data": null, '
        '"chart_data": null, "diagram_data": null, "speaker_notes": "...", "image_keyword": "...", '
        '"source_attribution": "..."}]}'
    )

    if client:
        try:
            resp = client.messages.create(
                model=settings.CLAUDE_MODEL,
                max_tokens=4096,
                system=system_prompt,
                messages=[{"role": "user", "content": user_prompt}],
            )
            parsed = _extract_json_block(resp.content[0].text)
            if parsed.get("slides"):
                for s in parsed["slides"]:
                    s["is_ai_generated"] = not has_files
                    if not include_notes:
                        s["speaker_notes"] = ""
                return parsed
        except Exception:
            pass

    return _build_gamma_varied_deck(
        topic=effective_topic,
        corpus=corpus,
        web_research=web_research,
        num_slides=num_slides,
        audience=audience,
        tone=tone,
        include_notes=include_notes,
        doc_names=doc_names,
        text_density=text_density,
        merged_summary=merged_summary,
    )


def _build_gamma_varied_deck(
    topic: str,
    corpus: Dict[str, Any],
    web_research: Dict[str, Any],
    num_slides: int,
    audience: str,
    tone: str,
    include_notes: bool,
    doc_names: List[str],
    text_density: str = "concise",
    merged_summary: str = "",
) -> Dict[str, Any]:
    has_files = len(doc_names) > 0
    is_multi = len(doc_names) >= 2

    if not _is_generic_untitled(topic):
        deck_title = _normalize_topic_title(topic)
    elif corpus.get("merged_title"):
        deck_title = corpus["merged_title"]
    elif doc_names:
        deck_title = _normalize_topic_title(doc_names[0].rsplit(".", 1)[0])
    else:
        deck_title = "Presentation Overview"

    attr_label = ", ".join(doc_names) if has_files else f"Web Research: {deck_title}"
    subject = _core_subject(deck_title)

    density_limits = {
        "minimal": (110, 85),
        "concise": (165, 130),
        "detailed": (205, 165),
        "extensive": (235, 190),
    }
    p_lim, s_lim = density_limits.get((text_density or "concise").lower(), (165, 130))

    doc_sents = list(corpus.get("balanced_sentences") or [])
    web_sents = list(web_research.get("sentences") or [])
    pool = doc_sents if (has_files and doc_sents) else web_sents
    pool_cursor = 0

    fallback_angles = [
        f"{subject} addresses core challenges by combining structured analysis with practical execution.",
        f"Key components of {subject} work together to improve reliability, clarity, and real-world impact.",
        f"Empirical findings demonstrate how {subject} outperforms traditional single-factor approaches.",
        f"Practical deployment of {subject} requires careful validation across diverse real-world conditions.",
        f"Ongoing evaluation ensures {subject} remains accurate, transparent, and aligned with user needs.",
        f"Future enhancements in {subject} expand adaptability, efficiency, and cross-domain applicability.",
    ]
    fallback_cursor = 0

    def next_unique_fact(limit: int) -> str:
        nonlocal pool_cursor, fallback_cursor
        if pool_cursor < len(pool):
            val = _clean_sentence(pool[pool_cursor], limit)
            pool_cursor += 1
            return val
        val = _clean_sentence(fallback_angles[fallback_cursor % len(fallback_angles)], limit)
        fallback_cursor += 1
        return val

    def rich_bullet(limit: int, fallback_head: str, include_subpoint: bool = True) -> str:
        main_sent = next_unique_fact(limit)
        head = _derive_heading_from_sentence(main_sent, fallback_head)
        if include_subpoint and pool_cursor < len(pool):
            sub_sent = next_unique_fact(max(95, limit - 25))
            return f"{head}. {main_sent} • {sub_sent}"
        return f"{head}. {main_sent}"

    raw_subtopics = [
        re.sub(r"\s+", " ", s).strip()[:32]
        for s in (corpus.get("headings") or []) + (web_research.get("subtopics") or [])
        if 3 <= len(s.strip()) <= 34
    ]
    theme_pool = [
        "Core Motivation",
        "System Architecture",
        "Key Methodology",
        "Experimental Results",
        "Comparative Analysis",
        "Real-World Applications",
        "Key Advantages",
        "Limitations & Guardrails",
        "Future Directions",
        "Conclusion & Takeaways",
    ]
    merged_themes: List[str] = []
    for item in raw_subtopics + theme_pool:
        if item.lower() not in {x.lower() for x in merged_themes}:
            merged_themes.append(item)
    theme_cursor = 0

    def next_theme() -> str:
        nonlocal theme_cursor
        t = merged_themes[theme_cursor % len(merged_themes)]
        theme_cursor += 1
        return t

    cover_styles = ["title_dark_hero", "title_split_band", "title_centered", "title"]
    chosen_cover = cover_styles[secrets.randbelow(len(cover_styles))]

    cover_slide = {
        "eyebrow": "DOCUMENT BRIEFING" if has_files else "TOPIC BRIEFING",
        "layout_type": chosen_cover,
        "title": deck_title[:78],
        "subtitle": next_unique_fact(175),
        "bullets": [],
        "right_bullets": [],
        "table_data": None,
        "chart_data": None,
        "diagram_data": None,
        "speaker_notes": f"Introduction to {deck_title} for {audience}.",
        "image_keyword": f"{subject[:32]} research technology",
        "source_attribution": attr_label,
    }

    extracted_metrics = corpus.get("metrics") or web_research.get("metrics") or []
    chart_items = (
        [
            {"label": str(m["label"])[:28], "value": float(m["value"]), "highlight": i == len(extracted_metrics) - 1}
            for i, m in enumerate(extracted_metrics[:5])
        ]
        if len(extracted_metrics) >= 2
        else [
            {"label": f"{subject[:18]} Baseline", "value": 74.0, "highlight": False},
            {"label": "Channel Integration", "value": 82.0, "highlight": False},
            {"label": "Validation Accuracy", "value": 88.0, "highlight": False},
            {"label": "Overall Effectiveness", "value": 93.5, "highlight": True},
        ]
    )

    t_spot = next_theme()
    t_split = next_theme()

    candidates: List[Dict[str, Any]] = [
        {
            "eyebrow": "CORE THESIS",
            "layout_type": "spotlight_quote",
            "title": f"{t_spot}: {subject[:34]}",
            "subtitle": next_unique_fact(p_lim),
            "bullets": [
                rich_bullet(s_lim, next_theme(), include_subpoint=True),
                rich_bullet(s_lim, next_theme(), include_subpoint=True),
            ],
            "right_bullets": [],
            "table_data": None,
            "chart_data": None,
            "diagram_data": None,
            "speaker_notes": f"Discuss {t_spot}.",
            "image_keyword": f"{subject[:24]} {t_spot[:16]}",
            "source_attribution": attr_label,
        },
        {
            "eyebrow": "KEY HIGHLIGHTS",
            "layout_type": "feature_list",
            "title": f"Core components & findings in {subject[:36]}",
            "subtitle": next_unique_fact(s_lim),
            "bullets": [
                rich_bullet(p_lim, next_theme(), include_subpoint=False),
                rich_bullet(p_lim, next_theme(), include_subpoint=False),
                rich_bullet(p_lim, next_theme(), include_subpoint=False),
                rich_bullet(p_lim, next_theme(), include_subpoint=False),
            ],
            "right_bullets": [],
            "table_data": None,
            "chart_data": None,
            "diagram_data": None,
            "speaker_notes": "Walk through the four key highlights.",
            "image_keyword": f"{subject[:24]} science innovation",
            "source_attribution": attr_label,
        },
        {
            "eyebrow": "DEEP DIVE",
            "layout_type": "editorial_split",
            "title": f"{t_split}: {subject[:34]}",
            "subtitle": next_unique_fact(s_lim),
            "bullets": [
                rich_bullet(s_lim, next_theme(), include_subpoint=True),
                rich_bullet(s_lim, next_theme(), include_subpoint=True),
                rich_bullet(s_lim, next_theme(), include_subpoint=True),
            ],
            "right_bullets": [],
            "table_data": None,
            "chart_data": None,
            "diagram_data": None,
            "speaker_notes": "Connect visual context with detailed points.",
            "image_keyword": f"{subject[:24]} monitoring analysis",
            "source_attribution": attr_label,
        },
        {
            "eyebrow": "COMPARATIVE INSIGHTS",
            "layout_type": "two_column",
            "title": f"Key Strengths vs. Considerations in {subject[:32]}",
            "subtitle": f"Detailed breakdown of mechanisms and evaluation for {audience}.",
            "bullets": [
                rich_bullet(s_lim, "Core Mechanism", include_subpoint=False),
                rich_bullet(s_lim, "Signal Integration", include_subpoint=False),
                rich_bullet(s_lim, "Validated Performance", include_subpoint=False),
            ],
            "right_bullets": [
                rich_bullet(s_lim, "Operational Context", include_subpoint=False),
                rich_bullet(s_lim, "Edge-Case Handling", include_subpoint=False),
                rich_bullet(s_lim, "Practical Scope", include_subpoint=False),
            ],
            "table_data": None,
            "chart_data": None,
            "diagram_data": None,
            "speaker_notes": "Compare both columns side by side.",
            "image_keyword": f"{subject[:24]} data analysis",
            "source_attribution": attr_label,
        },
        {
            "eyebrow": "AT A GLANCE",
            "layout_type": "kpi_hero",
            "title": f"Three core pillars of {subject[:36]}",
            "subtitle": f"Key mechanisms and findings tailored for {audience}.",
            "bullets": [
                f"01 | {rich_bullet(s_lim, 'Pillar One', include_subpoint=True)}",
                f"02 | {rich_bullet(s_lim, 'Pillar Two', include_subpoint=True)}",
                f"03 | {rich_bullet(s_lim, 'Pillar Three', include_subpoint=True)}",
            ],
            "right_bullets": [],
            "table_data": None,
            "chart_data": None,
            "diagram_data": None,
            "speaker_notes": "Highlight the three core pillars.",
            "image_keyword": f"{subject[:24]} milestones",
            "source_attribution": attr_label,
        },
        {
            "eyebrow": "METHODOLOGY & FLOW",
            "layout_type": "timeline_steps",
            "title": f"How {subject[:40]} operates end-to-end",
            "subtitle": "Sequential stages from input capture to final evaluation.",
            "bullets": [
                rich_bullet(s_lim, "Stage 1: Input", include_subpoint=False),
                rich_bullet(s_lim, "Stage 2: Analysis", include_subpoint=False),
                rich_bullet(s_lim, "Stage 3: Fusion", include_subpoint=False),
                rich_bullet(s_lim, "Stage 4: Outcome", include_subpoint=False),
            ],
            "right_bullets": [],
            "table_data": None,
            "chart_data": None,
            "diagram_data": None,
            "speaker_notes": "Walk through the four sequential stages.",
            "image_keyword": f"{subject[:24]} workflow",
            "source_attribution": attr_label,
        },
        {
            "eyebrow": "QUANTITATIVE RESULTS",
            "layout_type": "benchmark_chart",
            "title": f"Performance & evaluation metrics for {subject[:34]}",
            "subtitle": "Comparative accuracy and benchmark indicators across channels.",
            "bullets": [next_unique_fact(p_lim)],
            "right_bullets": [],
            "table_data": None,
            "chart_data": {
                "metric_title": f"{subject[:26]} Benchmark Score (%)",
                "items": chart_items,
            },
            "diagram_data": None,
            "speaker_notes": "Discuss the quantitative performance metrics.",
            "image_keyword": f"{subject[:24]} benchmark",
            "source_attribution": attr_label,
        },
    ]

    if _should_include_architecture_diagram(deck_title, merged_summary, web_research, num_slides):
        candidates.append(
            {
                "eyebrow": "FLOW OVERVIEW",
                "layout_type": "architecture_diagram",
                "title": f"System structure of {subject[:38]}",
                "subtitle": "How inputs and stages connect into outcomes.",
                "bullets": [],
                "right_bullets": [],
                "table_data": None,
                "chart_data": None,
                "diagram_data": {
                    "inputs": [next_theme() for _ in range(4)],
                    "processors": ["Ingest", "Process", "Validate", "Deliver"],
                    "fusion": "Synthesis",
                    "core_node": subject[:28],
                    "output": "Outcome",
                },
                "speaker_notes": "Explain how components connect.",
                "image_keyword": f"{subject[:24]} architecture",
                "source_attribution": attr_label,
            }
        )

    shuffled = _secure_shuffle(candidates)
    seq: List[Dict[str, Any]] = []
    for cand in shuffled:
        if not seq or seq[-1]["layout_type"] != cand["layout_type"]:
            seq.append(cand)

    if is_multi:
        per_doc = corpus.get("per_doc") or []
        comp_rows = [
            [
                d["filename"][:24],
                _clean_sentence(d["method_point"], 52),
                _clean_sentence(d["metrics"][0] if d["metrics"] else d["summary_point"], 52),
                _clean_sentence(d["limitation_point"], 46),
            ]
            for d in per_doc[:5]
        ]
        seq.insert(
            1,
            {
                "eyebrow": "SOURCE COMPARISON",
                "layout_type": "table",
                "title": f"Comparing {len(doc_names)} uploaded sources",
                "subtitle": "",
                "bullets": [],
                "right_bullets": [],
                "table_data": {
                    "headers": ["Source", "Focus / Method", "Key Takeaway", "Notes"],
                    "rows": comp_rows,
                },
                "chart_data": None,
                "diagram_data": None,
                "speaker_notes": "Compare uploaded documents.",
                "image_keyword": "comparison",
                "source_attribution": attr_label,
            },
        )

    closing_slide = {
        "eyebrow": "CONCLUSION & OUTLOOK",
        "layout_type": "editorial_split" if seq[-1]["layout_type"] != "editorial_split" else "feature_list",
        "title": f"Key conclusions & future outlook for {subject[:34]}",
        "subtitle": next_unique_fact(p_lim),
        "bullets": [
            rich_bullet(s_lim, "Core Takeaway", include_subpoint=True),
            rich_bullet(s_lim, "Practical Value", include_subpoint=True),
            rich_bullet(s_lim, "Next Horizon", include_subpoint=True),
        ],
        "right_bullets": [],
        "table_data": None,
        "chart_data": None,
        "diagram_data": None,
        "speaker_notes": "Conclude with key takeaways.",
        "image_keyword": f"{subject[:26]} future technology",
        "source_attribution": attr_label,
    }

    needed_middle = max(1, num_slides - 2)
    while len(seq) < needed_middle:
        t_extra = next_theme()
        extra_layout = "editorial_split" if seq[-1]["layout_type"] != "editorial_split" else "feature_list"
        seq.append(
            {
                "eyebrow": t_extra.upper()[:24],
                "layout_type": extra_layout,
                "title": f"{t_extra}: {subject[:34]}",
                "subtitle": next_unique_fact(s_lim),
                "bullets": [
                    rich_bullet(s_lim, "Primary Finding", include_subpoint=True),
                    rich_bullet(s_lim, "Supporting Evidence", include_subpoint=True),
                    rich_bullet(s_lim, "Key Implication", include_subpoint=True),
                ],
                "right_bullets": [],
                "table_data": None,
                "chart_data": None,
                "diagram_data": None,
                "speaker_notes": f"Discuss {t_extra}.",
                "image_keyword": f"{subject[:22]} {t_extra[:18]}",
                "source_attribution": attr_label,
            }
        )

    final_slides = [cover_slide] + seq[:needed_middle] + [closing_slide]

    for s in final_slides:
        s["is_ai_generated"] = not has_files
        if not include_notes:
            s["speaker_notes"] = ""

    return {"deck_title": deck_title, "slides": final_slides[:num_slides]}


def transform_slide_with_ai(
    slide_data: Dict[str, Any],
    action: str,
    tone: str = "academic",
    audience: str = "college students",
) -> Dict[str, Any]:
    client = _get_client()
    if client:
        prompt = (
            f"Perform the action '{action}' on this presentation slide for {audience} in a {tone} tone.\n"
            f"Current slide JSON: {json.dumps(slide_data)}\n"
            "Return ONLY valid JSON with keys: title, subtitle, bullets (list of 3-5 strings), "
            "right_bullets (list), speaker_notes, image_keyword."
        )
        try:
            resp = client.messages.create(
                model=settings.CLAUDE_MODEL,
                max_tokens=1000,
                messages=[{"role": "user", "content": prompt}],
            )
            updated = _extract_json_block(resp.content[0].text)
            return {
                "title": updated.get("title", slide_data["title"]),
                "subtitle": updated.get("subtitle", slide_data.get("subtitle", "")),
                "bullets": updated.get("bullets", slide_data.get("bullets", [])),
                "right_bullets": updated.get("right_bullets", slide_data.get("right_bullets", [])),
                "speaker_notes": updated.get("speaker_notes", slide_data.get("speaker_notes", "")),
                "image_keyword": updated.get("image_keyword", slide_data.get("image_keyword", "")),
            }
        except Exception:
            pass

    bullets = list(slide_data.get("bullets") or [])
    notes = slide_data.get("speaker_notes", "")
    title = slide_data.get("title", "")

    if action == "shorten":
        bullets = [" ".join(b.split()[:11]).rstrip(".,;") + "." for b in bullets[:4]]
    elif action == "expand":
        bullets = [f"{b.rstrip('.')} — adding context and practical relevance for {audience}." for b in bullets]
    elif action == "simplify":
        bullets = [re.sub(r"\b(methodology|empirical|paradigm|synthesis)\b", "approach", b, flags=re.I) for b in bullets]
    elif action == "add_example":
        bullets.append(f"Example: Concrete illustration of '{title}' in practice.")
    elif action == "regenerate_slide":
        bullets = [
            f"Key insight on {title} tailored for {audience}.",
            "Supporting context and practical implications.",
            "Takeaway to keep in mind going forward.",
        ]
        notes = f"Refreshed notes for {title}."

    return {
        "title": title,
        "subtitle": slide_data.get("subtitle", ""),
        "bullets": bullets[:6],
        "right_bullets": slide_data.get("right_bullets", []),
        "speaker_notes": notes,
        "image_keyword": slide_data.get("image_keyword", title),
    }