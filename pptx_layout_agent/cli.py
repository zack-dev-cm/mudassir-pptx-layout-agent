from __future__ import annotations

import argparse
import json
from pathlib import Path

from .demo import create_demo_source_deck
from .extract import extract_layout, write_layout_json
from .mapper import build_content_mapping, write_mapping_json
from .validate import validate_output, write_validation_reports
from .writer import build_mapped_pptx


def main() -> int:
    parser = argparse.ArgumentParser(description="Extract a PPTX layout, map new content, rebuild editable PPTX, and validate it.")
    sub = parser.add_subparsers(dest="command", required=True)

    p_demo = sub.add_parser("demo", help="Create demo source deck and run the full package pipeline.")
    p_demo.add_argument("--root", default=Path(__file__).resolve().parents[1], type=Path)

    p_extract = sub.add_parser("extract", help="Extract source deck structure to JSON.")
    p_extract.add_argument("--source", required=True, type=Path)
    p_extract.add_argument("--layout-json", required=True, type=Path)

    p_map = sub.add_parser("map", help="Map content into extracted layout slots.")
    p_map.add_argument("--layout-json", required=True, type=Path)
    p_map.add_argument("--content", required=True, type=Path)
    p_map.add_argument("--mapping-json", required=True, type=Path)

    p_build = sub.add_parser("build", help="Build editable output PPTX by applying a mapping.")
    p_build.add_argument("--source", required=True, type=Path)
    p_build.add_argument("--mapping-json", required=True, type=Path)
    p_build.add_argument("--output", required=True, type=Path)

    p_validate = sub.add_parser("validate", help="Validate output deck against source layout and mapping.")
    p_validate.add_argument("--source", required=True, type=Path)
    p_validate.add_argument("--output", required=True, type=Path)
    p_validate.add_argument("--layout-json", required=True, type=Path)
    p_validate.add_argument("--mapping-json", required=True, type=Path)
    p_validate.add_argument("--report-json", required=True, type=Path)
    p_validate.add_argument("--report-md", required=True, type=Path)

    args = parser.parse_args()
    if args.command == "demo":
        run_demo(args.root)
        return 0
    if args.command == "extract":
        layout = extract_layout(args.source)
        write_layout_json(layout, args.layout_json)
        return 0
    if args.command == "map":
        layout = json.loads(args.layout_json.read_text(encoding="utf-8"))
        mapping = build_content_mapping(layout, args.content)
        write_mapping_json(mapping, args.mapping_json)
        return 0
    if args.command == "build":
        mapping = json.loads(args.mapping_json.read_text(encoding="utf-8"))
        result = build_mapped_pptx(args.source, mapping, args.output)
        print(json.dumps(result, indent=2))
        return 0
    if args.command == "validate":
        layout = json.loads(args.layout_json.read_text(encoding="utf-8"))
        mapping = json.loads(args.mapping_json.read_text(encoding="utf-8"))
        report = validate_output(args.source, args.output, layout, mapping)
        write_validation_reports(report, args.report_json, args.report_md)
        print(json.dumps({"passed": report["passed"], "blockers": report["blockers"]}, indent=2))
        return 0
    return 2


def run_demo(root: Path) -> None:
    root = root.resolve()
    outputs = root / "outputs"
    examples = root / "examples"
    outputs.mkdir(parents=True, exist_ok=True)
    source = outputs / "demo_source_unseen_like.pptx"
    layout_json = outputs / "extracted_layout.json"
    mapping_json = outputs / "content_mapping.json"
    final = outputs / "mudassir_screening_mapped_deck.pptx"
    report_json = outputs / "validation_report.json"
    report_md = outputs / "validation_report.md"
    content = examples / "new_content_brief.md"

    create_demo_source_deck(source)
    layout = extract_layout(source)
    write_layout_json(layout, layout_json)
    mapping = build_content_mapping(layout, content)
    write_mapping_json(mapping, mapping_json)
    build_mapped_pptx(source, mapping, final)
    report = validate_output(source, final, layout, mapping)
    write_validation_reports(report, report_json, report_md)
    print(json.dumps({"final_pptx": str(final), "passed": report["passed"], "blockers": report["blockers"]}, indent=2))


if __name__ == "__main__":
    raise SystemExit(main())
