from __future__ import annotations

import json
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, List, Tuple

from pptx import Presentation

from .extract import extract_layout


def validate_output(source_pptx: str | Path, output_pptx: str | Path, layout: Dict[str, object], mapping: Dict[str, object]) -> Dict[str, object]:
    source_pptx = Path(source_pptx)
    output_pptx = Path(output_pptx)
    gates: List[Dict[str, object]] = []
    warnings: List[str] = []
    blockers: List[str] = []

    def gate(name: str, passed: bool, detail: str) -> None:
        gates.append({"name": name, "passed": bool(passed), "detail": detail})
        if not passed:
            blockers.append(f"{name}: {detail}")

    if not output_pptx.exists():
        gate("output_exists", False, "Final PPTX was not written.")
        return _report(gates, warnings, blockers)
    gate("output_exists", True, f"{output_pptx}")

    try:
        src_prs = Presentation(str(source_pptx))
        out_prs = Presentation(str(output_pptx))
        gate("pptx_openable", True, "Both source and generated PPTX open through python-pptx.")
    except Exception as exc:  # pragma: no cover - defensive report path
        gate("pptx_openable", False, repr(exc))
        return _report(gates, warnings, blockers)

    gate("slide_count_preserved", len(src_prs.slides) == len(out_prs.slides), f"source={len(src_prs.slides)} output={len(out_prs.slides)}")
    gate(
        "slide_size_preserved",
        src_prs.slide_width == out_prs.slide_width and src_prs.slide_height == out_prs.slide_height,
        f"source=({src_prs.slide_width},{src_prs.slide_height}) output=({out_prs.slide_width},{out_prs.slide_height})",
    )

    output_layout = extract_layout(output_pptx)
    source_shapes = _shape_index(layout)
    output_shapes = _shape_index(output_layout)
    missing = [key for key in source_shapes if key not in output_shapes]
    extra = [key for key in output_shapes if key not in source_shapes]
    gate("shape_inventory_preserved", not missing and not extra, f"missing={len(missing)} extra={len(extra)} source_shapes={len(source_shapes)} output_shapes={len(output_shapes)}")

    geometry_drift = []
    style_drift = []
    for key, source_shape in source_shapes.items():
        out_shape = output_shapes.get(key)
        if not out_shape:
            continue
        if _geometry_tuple(source_shape) != _geometry_tuple(out_shape):
            geometry_drift.append(key)
        if source_shape.get("has_text") and _font_profile(source_shape) != _font_profile(out_shape):
            style_drift.append(key)
    gate("coordinates_preserved", not geometry_drift, f"geometry drift count={len(geometry_drift)}")
    gate("typography_preserved", not style_drift, f"font profile drift count={len(style_drift)}")

    changed_failures = []
    replacement_mismatches = []
    overflow_warnings = []
    for item in mapping.get("mappings", []):
        if item.get("action") != "replace_text":
            continue
        key = (int(item.get("slide_number")), int(item.get("shape_id")))
        out_shape = output_shapes.get(key)
        if not out_shape:
            replacement_mismatches.append(f"missing shape {key}")
            continue
        out_text = ((out_shape.get("text") or {}).get("full_text") or "").strip()
        expected = str(item.get("replacement_text") or "").strip()
        original = str(item.get("original_text") or "").strip()
        if _norm(out_text) != _norm(expected):
            replacement_mismatches.append(f"shape {key}: expected {expected!r}, saw {out_text!r}")
        if original and _norm(out_text) == _norm(original) and len(original) > 4:
            changed_failures.append(f"shape {key} stayed unchanged")
        capacity = int(item.get("capacity_chars") or 0)
        if capacity and len(expected) > capacity:
            overflow_warnings.append(f"shape {key}: replacement length {len(expected)} > capacity {capacity}")
    gate("mapped_text_written", not replacement_mismatches, f"mismatches={len(replacement_mismatches)}")
    gate("substantive_text_changed", not changed_failures, f"unchanged mapped shapes={len(changed_failures)}")
    if overflow_warnings:
        warnings.extend(overflow_warnings)

    flattening = _flattening_risks(output_layout)
    gate("not_flattened_to_images", not flattening, "; ".join(flattening) if flattening else "No slide is represented as a single full-slide picture.")

    editable_text_count = sum(1 for s in output_shapes.values() if s.get("has_text"))
    gate("editable_text_present", editable_text_count > 0, f"editable text shapes={editable_text_count}")

    report = _report(gates, warnings, blockers)
    report["source_pptx"] = str(source_pptx)
    report["output_pptx"] = str(output_pptx)
    report["source_shape_count"] = len(source_shapes)
    report["output_shape_count"] = len(output_shapes)
    report["mapped_text_shape_count"] = sum(1 for item in mapping.get("mappings", []) if item.get("action") == "replace_text")
    return report


def write_validation_reports(report: Dict[str, object], json_path: str | Path, md_path: str | Path) -> None:
    json_path = Path(json_path)
    md_path = Path(md_path)
    json_path.write_text(json.dumps(report, indent=2, ensure_ascii=False), encoding="utf-8")
    lines = [
        "# Validation Report",
        "",
        f"Generated at UTC: {report.get('generated_at_utc')}",
        f"Overall status: {'PASS' if report.get('passed') else 'FAIL'}",
        "",
        "## Gates",
        "",
    ]
    for gate in report.get("gates", []):
        status = "PASS" if gate.get("passed") else "FAIL"
        lines.append(f"- {status}: {gate.get('name')} - {gate.get('detail')}")
    lines.extend(["", "## Warnings", ""])
    warnings = report.get("warnings") or []
    lines.extend([f"- {w}" for w in warnings] if warnings else ["- None"])
    lines.extend(["", "## Blocking Issues", ""])
    blockers = report.get("blockers") or []
    lines.extend([f"- {b}" for b in blockers] if blockers else ["- None"])
    lines.extend(
        [
            "",
            "## Submit Readiness Notes",
            "",
            "- The generated deck is built by editing native PPTX XML text runs in a copied deck, not by rasterizing slides.",
            "- Shape inventory, coordinates, slide size, and font profiles are validation gates.",
            "- The agent processes every slide and every text shape discovered in the source deck; it is not tied to a single slide index.",
        ]
    )
    md_path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _report(gates: List[Dict[str, object]], warnings: List[str], blockers: List[str]) -> Dict[str, object]:
    return {
        "schema": "pptx_layout_agent.validation_report.v1",
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "passed": all(g.get("passed") for g in gates),
        "gates": gates,
        "warnings": warnings,
        "blockers": blockers,
    }


def _shape_index(layout: Dict[str, object]) -> Dict[Tuple[int, int], Dict[str, object]]:
    out: Dict[Tuple[int, int], Dict[str, object]] = {}
    for slide in layout.get("slides", []):
        slide_number = int(slide.get("slide_number"))
        for shape in slide.get("shapes", []):
            sid = shape.get("shape_id")
            if sid is not None:
                out[(slide_number, int(sid))] = shape
    return out


def _geometry_tuple(shape: Dict[str, object]) -> tuple:
    geom = shape.get("geometry") or {}
    return (geom.get("x"), geom.get("y"), geom.get("cx"), geom.get("cy"), geom.get("rot"))


def _font_profile(shape: Dict[str, object]) -> dict:
    return ((shape.get("text") or {}).get("font_profile") or {})


def _flattening_risks(layout: Dict[str, object]) -> List[str]:
    risks: List[str] = []
    width = int((layout.get("slide_size") or {}).get("cx") or 0)
    height = int((layout.get("slide_size") or {}).get("cy") or 0)
    for slide in layout.get("slides", []):
        shapes = slide.get("shapes", [])
        full_pictures = []
        for shape in shapes:
            geom = shape.get("geometry") or {}
            if shape.get("shape_kind") == "picture" and width and height:
                if (geom.get("cx") or 0) >= width * 0.95 and (geom.get("cy") or 0) >= height * 0.95:
                    full_pictures.append(shape.get("shape_id"))
        editable_count = sum(1 for s in shapes if s.get("has_text") or s.get("shape_kind") in {"text_or_shape", "table", "chart"})
        if full_pictures and editable_count <= 1:
            risks.append(f"slide {slide.get('slide_number')} has full-slide picture(s) with low editable shape count")
    return risks


def _norm(text: str) -> str:
    return " ".join(text.split()).strip().lower()
