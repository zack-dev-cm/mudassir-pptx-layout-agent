from __future__ import annotations

import hashlib
import json
import re
import zipfile
from datetime import datetime, timezone
from pathlib import Path
from typing import Dict, Iterable, List, Optional

from lxml import etree

from .pptx_xml import NS, get_cnvpr, get_geometry, get_slide_size, iter_slide_paths, parse_xml, read_xml, shape_id_and_name


def extract_layout(pptx_path: str | Path) -> Dict[str, object]:
    path = Path(pptx_path)
    with zipfile.ZipFile(path, "r") as zf:
        slide_size = get_slide_size(zf)
        slide_paths = iter_slide_paths(zf)
        slides = []
        for idx, slide_path in enumerate(slide_paths, start=1):
            root = read_xml(zf, slide_path)
            slides.append(
                {
                    "slide_number": idx,
                    "slide_path": slide_path,
                    "shape_count": 0,
                    "text_shape_count": 0,
                    "shapes": _extract_slide_shapes(root, slide_size),
                }
            )
            slides[-1]["shape_count"] = len(slides[-1]["shapes"])
            slides[-1]["text_shape_count"] = sum(1 for s in slides[-1]["shapes"] if s.get("has_text"))

    return {
        "schema": "pptx_layout_agent.layout.v1",
        "source_file": str(path),
        "source_sha256": _sha256(path),
        "generated_at_utc": datetime.now(timezone.utc).isoformat(),
        "slide_size": slide_size,
        "slide_count": len(slides),
        "slides": slides,
    }


def write_layout_json(layout: Dict[str, object], output_path: str | Path) -> None:
    Path(output_path).write_text(json.dumps(layout, indent=2, ensure_ascii=False), encoding="utf-8")


def _extract_slide_shapes(slide_root: etree._Element, slide_size: Dict[str, float]) -> List[Dict[str, object]]:
    sp_tree = slide_root.find(".//p:cSld/p:spTree", NS)
    if sp_tree is None:
        return []
    shapes: List[Dict[str, object]] = []
    z = 0
    for child in sp_tree:
        shapes.extend(_extract_shape_recursive(child, slide_size, z_order=z, parent_path=""))
        z += 1
    return shapes


def _extract_shape_recursive(node: etree._Element, slide_size: Dict[str, float], z_order: int, parent_path: str) -> List[Dict[str, object]]:
    if node.tag not in _shape_tags():
        return []

    sid, name, descr = shape_id_and_name(node)
    local = etree.QName(node).localname
    shape_path = f"{parent_path}/{sid or local}" if parent_path else str(sid or local)
    geom = get_geometry(node)
    tx_body = node.find("./p:txBody", NS)
    text_info = _extract_text_info(tx_body) if tx_body is not None else None
    table_info = _extract_table_info(node)
    has_chart = node.find(".//c:chart", NS) is not None

    info: Dict[str, object] = {
        "shape_id": sid,
        "shape_name": name,
        "description": descr,
        "shape_path": shape_path,
        "xml_kind": local,
        "shape_kind": _classify_kind(node),
        "z_order": z_order,
        "geometry": geom,
        "placeholder": _placeholder(node),
        "style": _style_summary(node),
        "has_text": bool(text_info and text_info.get("full_text", "").strip()),
        "text": text_info,
        "has_table": table_info is not None,
        "table": table_info,
        "has_chart": has_chart,
        "role": "visual",
    }
    if info["has_text"]:
        info["role"] = infer_text_role(info, slide_size)
    elif table_info is not None:
        info["role"] = "table"
    elif has_chart:
        info["role"] = "chart"

    out = [info]
    if local == "grpSp":
        child_z = 0
        for child in node:
            out.extend(_extract_shape_recursive(child, slide_size, z_order=child_z, parent_path=shape_path))
            child_z += 1
    return out


def infer_text_role(shape: Dict[str, object], slide_size: Dict[str, float]) -> str:
    text = (shape.get("text") or {}).get("full_text", "").strip()
    geom = shape.get("geometry") or {}
    style = (shape.get("text") or {}).get("font_profile") or {}
    name = str(shape.get("shape_name") or "").lower()
    placeholder = (shape.get("placeholder") or {}).get("type", "")
    y = geom.get("y") or 0
    h = geom.get("cy") or 0
    cy = slide_size.get("cy") or 1
    max_pt = float(style.get("max_size_pt") or 0)
    line_count = max(1, len((shape.get("text") or {}).get("paragraphs") or []))

    if placeholder in {"title", "ctrTitle"} or "title" in name:
        return "title"
    if y < cy * 0.22 and max_pt >= 23:
        return "title"
    if line_count >= 2 or len(text) > 80:
        return "body"
    if y < cy * 0.34 and max_pt >= 15 and len(text) <= 180:
        return "subtitle"
    if y > cy * 0.86 or (max_pt and max_pt <= 9 and len(text) <= 80):
        return "footer"
    if re.search(r"\d", text) and len(text) <= 32 and max_pt >= 20:
        return "metric"
    if max_pt <= 12 and len(text) <= 60:
        return "label"
    return "callout"


def _extract_text_info(tx_body: Optional[etree._Element]) -> Optional[Dict[str, object]]:
    if tx_body is None:
        return None
    paragraphs: List[Dict[str, object]] = []
    font_sizes = []
    fonts = set()
    colors = set()
    bold_values = set()
    italic_values = set()
    for para in tx_body.findall("./a:p", NS):
        ppr = para.find("./a:pPr", NS)
        runs = []
        texts = []
        for run in para.findall("./a:r", NS):
            rpr = run.find("./a:rPr", NS)
            t = run.find("./a:t", NS)
            run_text = t.text if t is not None and t.text is not None else ""
            texts.append(run_text)
            rinfo = _run_style(rpr)
            runs.append({"text": run_text, "style": rinfo})
            if rinfo.get("size_pt") is not None:
                font_sizes.append(float(rinfo["size_pt"]))
            if rinfo.get("font"):
                fonts.add(str(rinfo["font"]))
            if rinfo.get("color"):
                colors.add(str(rinfo["color"]))
            if rinfo.get("bold") is not None:
                bold_values.add(str(rinfo["bold"]))
            if rinfo.get("italic") is not None:
                italic_values.add(str(rinfo["italic"]))
        paragraphs.append(
            {
                "text": "".join(texts),
                "level": ppr.get("lvl") if ppr is not None else None,
                "alignment": ppr.get("algn") if ppr is not None else None,
                "run_count": len(runs),
                "runs": runs,
            }
        )
    full_text = "\n".join(p["text"] for p in paragraphs).strip()
    profile = {
        "fonts": sorted(fonts),
        "colors": sorted(colors),
        "bold_values": sorted(bold_values),
        "italic_values": sorted(italic_values),
        "min_size_pt": min(font_sizes) if font_sizes else None,
        "max_size_pt": max(font_sizes) if font_sizes else None,
        "paragraph_count": len(paragraphs),
    }
    return {"full_text": full_text, "paragraphs": paragraphs, "font_profile": profile}


def _run_style(rpr: Optional[etree._Element]) -> Dict[str, object]:
    if rpr is None:
        return {"size_pt": None, "font": None, "bold": None, "italic": None, "color": None}
    size = rpr.get("sz")
    latin = rpr.find("./a:latin", NS)
    color = None
    srgb = rpr.find(".//a:srgbClr", NS)
    scheme = rpr.find(".//a:schemeClr", NS)
    if srgb is not None:
        color = "#" + srgb.get("val", "")
    elif scheme is not None:
        color = "scheme:" + scheme.get("val", "")
    return {
        "size_pt": round(int(size) / 100, 2) if size and size.isdigit() else None,
        "font": latin.get("typeface") if latin is not None else None,
        "bold": rpr.get("b"),
        "italic": rpr.get("i"),
        "color": color,
    }


def _extract_table_info(node: etree._Element) -> Optional[Dict[str, object]]:
    tbl = node.find(".//a:tbl", NS)
    if tbl is None:
        return None
    rows = []
    for tr in tbl.findall("./a:tr", NS):
        row = []
        for tc in tr.findall("./a:tc", NS):
            row.append("\n".join(t.text or "" for t in tc.findall(".//a:t", NS)).strip())
        rows.append(row)
    return {"rows": rows, "row_count": len(rows), "col_count": max((len(r) for r in rows), default=0)}


def _placeholder(node: etree._Element) -> Optional[Dict[str, str]]:
    ph = node.find(".//p:nvPr/p:ph", NS)
    if ph is None:
        return None
    return {k: v for k, v in ph.attrib.items()}


def _style_summary(node: etree._Element) -> Dict[str, object]:
    fill = None
    solid = node.find(".//a:solidFill", NS)
    if solid is not None:
        srgb = solid.find("./a:srgbClr", NS)
        scheme = solid.find("./a:schemeClr", NS)
        if srgb is not None:
            fill = "#" + srgb.get("val", "")
        elif scheme is not None:
            fill = "scheme:" + scheme.get("val", "")
    line = None
    ln = node.find(".//a:ln", NS)
    if ln is not None:
        line = {"width": ln.get("w")}
    return {"fill": fill, "line": line}


def _classify_kind(node: etree._Element) -> str:
    local = etree.QName(node).localname
    if local == "pic":
        return "picture"
    if local == "graphicFrame":
        if node.find(".//a:tbl", NS) is not None:
            return "table"
        if node.find(".//c:chart", NS) is not None:
            return "chart"
        return "graphic_frame"
    if local == "grpSp":
        return "group"
    return "text_or_shape"


def _shape_tags() -> set:
    return {
        "{%s}sp" % NS["p"],
        "{%s}pic" % NS["p"],
        "{%s}graphicFrame" % NS["p"],
        "{%s}grpSp" % NS["p"],
    }


def _sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()
