from __future__ import annotations

import posixpath
import zipfile
from copy import deepcopy
from typing import Dict, Iterable, List, Optional, Tuple

from lxml import etree

NS = {
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "c": "http://schemas.openxmlformats.org/drawingml/2006/chart",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}

R_ID = "{%s}id" % NS["r"]
A_TEXT = "{%s}t" % NS["a"]


def parse_xml(blob: bytes) -> etree._Element:
    return etree.fromstring(blob)


def serialize_xml(root: etree._Element) -> bytes:
    return etree.tostring(
        root,
        xml_declaration=True,
        encoding="UTF-8",
        standalone=True,
    )


def read_xml(zf: zipfile.ZipFile, path: str) -> etree._Element:
    return parse_xml(zf.read(path))


def rels_path_for(part_path: str) -> str:
    folder = posixpath.dirname(part_path)
    name = posixpath.basename(part_path)
    return posixpath.join(folder, "_rels", name + ".rels")


def resolve_target(source_part: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(source_part), target))


def load_rels(zf: zipfile.ZipFile, part_path: str) -> Dict[str, str]:
    rels_path = rels_path_for(part_path)
    if rels_path not in zf.namelist():
        return {}
    rels = read_xml(zf, rels_path)
    out: Dict[str, str] = {}
    for rel in rels.findall("rel:Relationship", NS):
        rid = rel.get("Id")
        target = rel.get("Target")
        if rid and target:
            out[rid] = resolve_target(part_path, target)
    return out


def iter_slide_paths(zf: zipfile.ZipFile) -> List[str]:
    presentation_path = "ppt/presentation.xml"
    root = read_xml(zf, presentation_path)
    rels = load_rels(zf, presentation_path)
    paths: List[str] = []
    for sld_id in root.findall(".//p:sldIdLst/p:sldId", NS):
        rid = sld_id.get(R_ID)
        if rid and rid in rels:
            paths.append(rels[rid])
    return paths


def get_slide_size(zf: zipfile.ZipFile) -> Dict[str, float]:
    root = read_xml(zf, "ppt/presentation.xml")
    size = root.find(".//p:sldSz", NS)
    if size is None:
        return {"cx": 0, "cy": 0, "width_in": 0, "height_in": 0}
    cx = int(size.get("cx", "0"))
    cy = int(size.get("cy", "0"))
    return {"cx": cx, "cy": cy, "width_in": emu_to_in(cx), "height_in": emu_to_in(cy)}


def emu_to_in(value: int) -> float:
    return round(value / 914400, 4)


def get_cnvpr(node: etree._Element) -> Optional[etree._Element]:
    for path in (
        "./p:nvSpPr/p:cNvPr",
        "./p:nvPicPr/p:cNvPr",
        "./p:nvGraphicFramePr/p:cNvPr",
        "./p:nvGrpSpPr/p:cNvPr",
    ):
        hit = node.find(path, NS)
        if hit is not None:
            return hit
    return None


def shape_id_and_name(node: etree._Element) -> Tuple[Optional[int], str, str]:
    cnvpr = get_cnvpr(node)
    if cnvpr is None:
        return None, "", ""
    sid = cnvpr.get("id")
    return int(sid) if sid and sid.isdigit() else None, cnvpr.get("name", ""), cnvpr.get("descr", "")


def get_xfrm(node: etree._Element) -> Optional[etree._Element]:
    for path in (
        "./p:spPr/a:xfrm",
        "./p:picPr/a:xfrm",
        "./p:grpSpPr/a:xfrm",
        "./p:xfrm",
    ):
        hit = node.find(path, NS)
        if hit is not None:
            return hit
    return None


def get_geometry(node: etree._Element) -> Dict[str, object]:
    xfrm = get_xfrm(node)
    if xfrm is None:
        return {"x": None, "y": None, "cx": None, "cy": None, "x_in": None, "y_in": None, "w_in": None, "h_in": None, "rot": None}
    off = xfrm.find("a:off", NS)
    ext = xfrm.find("a:ext", NS)
    x = int(off.get("x", "0")) if off is not None else None
    y = int(off.get("y", "0")) if off is not None else None
    cx = int(ext.get("cx", "0")) if ext is not None else None
    cy = int(ext.get("cy", "0")) if ext is not None else None
    return {
        "x": x,
        "y": y,
        "cx": cx,
        "cy": cy,
        "x_in": emu_to_in(x) if x is not None else None,
        "y_in": emu_to_in(y) if y is not None else None,
        "w_in": emu_to_in(cx) if cx is not None else None,
        "h_in": emu_to_in(cy) if cy is not None else None,
        "rot": xfrm.get("rot"),
    }


def direct_text_body(node: etree._Element) -> Optional[etree._Element]:
    return node.find("./p:txBody", NS)


def paragraph_texts(tx_body: etree._Element) -> List[str]:
    out: List[str] = []
    for para in tx_body.findall("./a:p", NS):
        out.append("".join(t.text or "" for t in para.findall(".//a:t", NS)))
    return out


def replace_shape_text(node: etree._Element, replacement_lines: Iterable[str]) -> bool:
    tx_body = direct_text_body(node)
    if tx_body is None:
        return False

    lines = [str(line) for line in replacement_lines]
    if not lines:
        lines = [""]

    template_paragraphs = [deepcopy(p) for p in tx_body.findall("./a:p", NS)]
    if not template_paragraphs:
        template_paragraphs = [etree.Element("{%s}p" % NS["a"])]

    for p in list(tx_body.findall("./a:p", NS)):
        tx_body.remove(p)

    for idx, line in enumerate(lines):
        template = template_paragraphs[min(idx, len(template_paragraphs) - 1)]
        para = deepcopy(template)
        set_paragraph_text(para, line)
        tx_body.append(para)
    return True


def set_paragraph_text(para: etree._Element, text: str) -> None:
    text_nodes = para.findall(".//a:t", NS)
    if text_nodes:
        text_nodes[0].text = text
        for extra in text_nodes[1:]:
            extra.text = ""
        return

    run = etree.Element("{%s}r" % NS["a"])
    rpr = etree.SubElement(run, "{%s}rPr" % NS["a"])
    rpr.set("lang", "en-US")
    t = etree.SubElement(run, "{%s}t" % NS["a"])
    t.text = text

    end = para.find("./a:endParaRPr", NS)
    if end is not None:
        para.insert(list(para).index(end), run)
    else:
        para.append(run)


def iter_top_level_shapes(slide_root: etree._Element) -> Iterable[etree._Element]:
    sp_tree = slide_root.find(".//p:cSld/p:spTree", NS)
    if sp_tree is None:
        return []
    return [child for child in sp_tree if child.tag in shape_tags()]


def shape_tags() -> set:
    return {
        "{%s}sp" % NS["p"],
        "{%s}pic" % NS["p"],
        "{%s}graphicFrame" % NS["p"],
        "{%s}grpSp" % NS["p"],
    }


def find_shape_by_id(slide_root: etree._Element, shape_id: int) -> Optional[etree._Element]:
    for node in slide_root.iter():
        if node.tag not in shape_tags():
            continue
        sid, _, _ = shape_id_and_name(node)
        if sid == shape_id:
            return node
    return None
