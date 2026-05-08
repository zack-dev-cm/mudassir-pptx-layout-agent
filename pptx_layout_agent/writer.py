from __future__ import annotations

import shutil
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple

from .pptx_xml import find_shape_by_id, parse_xml, replace_shape_text, serialize_xml


def build_mapped_pptx(source_pptx: str | Path, mapping: Dict[str, object], output_pptx: str | Path) -> Dict[str, object]:
    source_pptx = Path(source_pptx)
    output_pptx = Path(output_pptx)
    output_pptx.parent.mkdir(parents=True, exist_ok=True)

    replacements: Dict[Tuple[str, int], List[str]] = {}
    for item in mapping.get("mappings", []):
        if item.get("action") != "replace_text":
            continue
        slide_path = item.get("slide_path")
        shape_id = item.get("shape_id")
        if not slide_path or shape_id is None:
            continue
        replacements[(str(slide_path), int(shape_id))] = [str(x) for x in item.get("replacement_lines") or [item.get("replacement_text", "")]]

    tmp_path = output_pptx.with_suffix(output_pptx.suffix + ".tmp")
    changed = 0
    with zipfile.ZipFile(source_pptx, "r") as zin, zipfile.ZipFile(tmp_path, "w", compression=zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename.startswith("ppt/slides/slide") and info.filename.endswith(".xml"):
                root = parse_xml(data)
                for (slide_path, shape_id), lines in replacements.items():
                    if slide_path != info.filename:
                        continue
                    shape = find_shape_by_id(root, shape_id)
                    if shape is not None and replace_shape_text(shape, lines):
                        changed += 1
                data = serialize_xml(root)
            zout.writestr(info, data)
    shutil.move(str(tmp_path), str(output_pptx))
    return {"output_pptx": str(output_pptx), "text_shapes_changed": changed, "requested_replacements": len(replacements)}
