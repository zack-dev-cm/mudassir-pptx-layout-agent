from __future__ import annotations

import json
import re
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Sequence


@dataclass
class Section:
    heading: str
    summary: str
    bullets: List[str] = field(default_factory=list)
    numbers: List[str] = field(default_factory=list)
    evidence: List[str] = field(default_factory=list)


def build_content_mapping(layout: Dict[str, object], content_path: str | Path) -> Dict[str, object]:
    content_path = Path(content_path)
    raw = content_path.read_text(encoding="utf-8")
    sections = parse_content_source(raw, content_path.suffix.lower())
    slides = layout.get("slides", [])
    mappings = []
    preserved = []

    for slide_index, slide in enumerate(slides):
        section = sections[min(slide_index, len(sections) - 1)] if sections else fallback_section(slide_index)
        metric_idx = 0
        callout_idx = 0
        for shape in sorted(slide.get("shapes", []), key=lambda s: int(s.get("z_order") or 0)):
            if shape.get("has_text"):
                mapping = _map_text_shape(slide, shape, section, metric_idx, callout_idx)
                if shape.get("role") == "metric":
                    metric_idx += 1
                if shape.get("role") in {"callout", "label"}:
                    callout_idx += 1
                mappings.append(mapping)
            elif shape.get("has_table") or shape.get("has_chart") or shape.get("shape_kind") in {"picture", "group", "graphic_frame"}:
                preserved.append(
                    {
                        "slide_number": slide.get("slide_number"),
                        "shape_id": shape.get("shape_id"),
                        "shape_name": shape.get("shape_name"),
                        "shape_kind": shape.get("shape_kind"),
                        "role": shape.get("role"),
                        "action": "preserve_visual_structure",
                        "reason": "Non-text object is retained natively to avoid flattening and preserve editability/relationships.",
                    }
                )

    return {
        "schema": "pptx_layout_agent.content_mapping.v1",
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "source_layout_sha256": layout.get("source_sha256"),
        "content_source": str(content_path),
        "content_strategy": {
            "mode": "deterministic_section_to_slide_mapping",
            "rules": [
                "Slides are processed dynamically in source order.",
                "Text roles are inferred from placeholder, coordinate, size, font, and text density.",
                "Replacement text is trimmed to the original container capacity to reduce overflow risk.",
                "Non-text visuals are preserved as native PowerPoint objects; the deck is not flattened to images.",
            ],
        },
        "section_count": len(sections),
        "mappings": mappings,
        "preserved_visual_elements": preserved,
    }


def write_mapping_json(mapping: Dict[str, object], output_path: str | Path) -> None:
    Path(output_path).write_text(json.dumps(mapping, indent=2, ensure_ascii=False), encoding="utf-8")


def parse_content_source(raw: str, suffix: str = "") -> List[Section]:
    if suffix == ".json":
        data = json.loads(raw)
        if isinstance(data, dict) and isinstance(data.get("slides"), list):
            sections: List[Section] = []
            for idx, slide in enumerate(data["slides"]):
                title = str(slide.get("title") or f"Slide {idx + 1}")
                summary = str(slide.get("summary") or slide.get("subtitle") or "")
                bullets = [str(x) for x in slide.get("bullets", [])]
                evidence = [summary] + bullets
                sections.append(Section(title, summary, bullets, _numbers("\n".join(evidence)), evidence))
            return sections

    sections: List[Section] = []
    current_heading = ""
    body_lines: List[str] = []

    def flush() -> None:
        nonlocal body_lines, current_heading
        cleaned = [line.strip() for line in body_lines if line.strip()]
        if not cleaned:
            return
        bullets = [line[2:].strip() for line in cleaned if line.startswith("- ")]
        prose = [line for line in cleaned if not line.startswith("- ")]
        summary = prose[0] if prose else (bullets[0] if bullets else current_heading)
        evidence = prose + bullets
        sections.append(Section(current_heading.strip("# ") or "Mapped narrative", summary, bullets or prose[1:5], _numbers("\n".join(evidence)), evidence))
        body_lines = []

    for line in raw.splitlines():
        if line.startswith("#"):
            flush()
            current_heading = line.strip("# ").strip()
        else:
            body_lines.append(line)
    flush()

    return sections or [fallback_section(0)]


def fallback_section(idx: int) -> Section:
    return Section(
        heading=f"Generated slide {idx + 1}",
        summary="Mapped replacement content for the extracted PowerPoint layout.",
        bullets=["Editable output", "Layout-preserving rewrite", "Validation-first build"],
        numbers=["3"],
        evidence=["Fallback content generated because no source section was available."],
    )


def _map_text_shape(slide: Dict[str, object], shape: Dict[str, object], section: Section, metric_idx: int, callout_idx: int) -> Dict[str, object]:
    original = ((shape.get("text") or {}).get("full_text") or "").strip()
    role = str(shape.get("role") or "body")
    capacity = _capacity_chars(shape)
    paragraph_count = int(((shape.get("text") or {}).get("font_profile") or {}).get("paragraph_count") or 1)
    max_lines = max(1, min(paragraph_count, 6))

    if role == "title":
        lines = [_trim(section.heading, capacity)]
    elif role == "subtitle":
        lines = [_trim(section.summary, capacity)]
    elif role == "metric":
        value = section.numbers[metric_idx % len(section.numbers)] if section.numbers else str(metric_idx + 1)
        lines = [_trim(value, max(8, min(capacity, 28)))]
    elif role == "footer":
        lines = [_trim("Generated by editable PPTX layout agent", capacity)]
    elif role == "label":
        label_pool = [section.heading] + section.bullets + ["Validation gate", "Editable output", "Mapped content"]
        lines = [_trim(label_pool[callout_idx % len(label_pool)], capacity)]
    elif role == "callout":
        pool = section.bullets or section.evidence or [section.summary]
        lines = [_trim(pool[callout_idx % len(pool)], capacity)]
    else:
        bullets = section.bullets or section.evidence or [section.summary]
        per_line = max(24, int(capacity / max_lines))
        lines = [_trim(item, per_line) for item in bullets[:max_lines]]
        if not lines:
            lines = [_trim(section.summary, capacity)]

    lines = [line if line else "Mapped content" for line in lines]
    replacement = "\n".join(lines).strip()
    if _norm(replacement) == _norm(original) and original:
        replacement = _trim("Updated: " + replacement, capacity)
        lines = replacement.split("\n")

    return {
        "slide_number": slide.get("slide_number"),
        "slide_path": slide.get("slide_path"),
        "shape_id": shape.get("shape_id"),
        "shape_name": shape.get("shape_name"),
        "shape_path": shape.get("shape_path"),
        "role": role,
        "action": "replace_text",
        "original_text": original,
        "replacement_text": replacement,
        "replacement_lines": lines,
        "capacity_chars": capacity,
        "source_section_heading": section.heading,
        "source_evidence": section.evidence[:4],
    }


def _capacity_chars(shape: Dict[str, object]) -> int:
    text = (shape.get("text") or {}).get("full_text") or ""
    geom = shape.get("geometry") or {}
    profile = (shape.get("text") or {}).get("font_profile") or {}
    w_in = float(geom.get("w_in") or 1)
    h_in = float(geom.get("h_in") or 0.4)
    font = float(profile.get("max_size_pt") or 14)
    area_capacity = int((w_in * h_in * 85) / max(font / 14, 0.8))
    original_capacity = int(max(len(text), 18) * 1.12) + 8
    return max(12, min(max(area_capacity, 16), max(original_capacity, 24)))


def _trim(text: str, capacity: int) -> str:
    cleaned = " ".join(str(text).split())
    if len(cleaned) <= capacity:
        return cleaned
    words = cleaned.split()
    out: List[str] = []
    for word in words:
        candidate = (" ".join(out + [word])).strip()
        if len(candidate) + 3 > capacity:
            break
        out.append(word)
    return ((" ".join(out)).rstrip(".,;:") + "...") if out else cleaned[: max(0, capacity - 3)] + "..."


def _numbers(text: str) -> List[str]:
    return re.findall(r"(?:\$)?\b\d+(?:\.\d+)?(?:%|x|M|K)?\b", text)


def _norm(text: str) -> str:
    return re.sub(r"\s+", " ", text.strip().lower())
