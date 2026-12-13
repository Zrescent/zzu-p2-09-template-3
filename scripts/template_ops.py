"""Template inheritance, slot mapping and non-destructive PPTX adaptation.

All implementation is original to this submission. It uses python-pptx for object
access and small OOXML operations for relationships not exposed by its public API.
"""
from __future__ import annotations

import copy
import hashlib
import io
import math
import os
import posixpath
import re
import uuid
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.util import Pt

from common import available_font_families, case_value, choose_fonts, sha256_text, target_page_count


REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EMU_PER_PT = 12700
LATENT = {PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER}
TITLE_TYPES = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
BODY_TYPES = {
    PP_PLACEHOLDER.BODY,
    PP_PLACEHOLDER.OBJECT,
    PP_PLACEHOLDER.SUBTITLE,
}
VISUAL_TYPES = {
    PP_PLACEHOLDER.PICTURE,
    PP_PLACEHOLDER.CHART,
    PP_PLACEHOLDER.TABLE,
    PP_PLACEHOLDER.MEDIA_CLIP,
    PP_PLACEHOLDER.OBJECT,
    PP_PLACEHOLDER.BODY,
    PP_PLACEHOLDER.ORG_CHART,
}


def ph_name(value: Any) -> str:
    return getattr(value, "name", str(value))


def rels_name(part_name: str) -> str:
    return posixpath.join(posixpath.dirname(part_name), "_rels", posixpath.basename(part_name) + ".rels")


def resolve_target(part_name: str, target: str) -> str:
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join(posixpath.dirname(part_name), target))


def relative_target(part_name: str, target: str) -> str:
    return posixpath.relpath(target, posixpath.dirname(part_name))


def parse_xml(data: bytes) -> etree._Element:
    return etree.fromstring(data)


def xml_bytes(root: etree._Element) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def zip_replace(path: Path, replacements: dict[str, bytes], destination: Path | None = None) -> None:
    destination = destination or path
    with zipfile.ZipFile(path) as archive:
        items = [(item, archive.read(item.filename)) for item in archive.infolist()]
    names = {item.filename for item, _ in items}
    with zipfile.ZipFile(destination, "w", zipfile.ZIP_DEFLATED) as archive:
        for item, data in items:
            archive.writestr(item, replacements.get(item.filename, data))
        for name, data in replacements.items():
            if name not in names:
                archive.writestr(name, data)


class TemplateMerger:
    """Copy OPC part graphs with collision-safe names and relationship redirects."""

    def __init__(self, source: Path, template: Path):
        with zipfile.ZipFile(source) as archive:
            self.destination = {item.filename: archive.read(item.filename) for item in archive.infolist() if not item.is_dir()}
        with zipfile.ZipFile(template) as archive:
            self.template = {item.filename: archive.read(item.filename) for item in archive.infolist() if not item.is_dir()}
        self.mapping: dict[str, str] = {}
        self.relationship_redirects: dict[str, str] = {}
        self.copied_layouts: dict[str, str] = {}
        self.masters: list[dict[str, str]] = []

    def next_name(self, source_name: str) -> str:
        if source_name not in self.destination:
            return source_name
        folder = posixpath.dirname(source_name)
        base = posixpath.basename(source_name)
        match = re.match(r"^(.*?)(\d+)(\.[^.]+)$", base)
        if match:
            prefix, _, suffix = match.groups()
            index = 1
            while f"{folder}/{prefix}{index}{suffix}" in self.destination:
                index += 1
            return f"{folder}/{prefix}{index}{suffix}"
        stem, suffix = posixpath.splitext(base)
        index = 1
        while f"{folder}/{stem}_template_{index}{suffix}" in self.destination:
            index += 1
        return f"{folder}/{stem}_template_{index}{suffix}"

    def clone_part(self, source_name: str) -> str:
        source_name = source_name.lstrip("/")
        if source_name in self.mapping:
            return self.mapping[source_name]
        if source_name not in self.template:
            raise ValueError(f"template relationship target missing: {source_name}")
        destination_name = self.next_name(source_name)
        # Set before following relationships: layout and master reference each other.
        self.mapping[source_name] = destination_name
        self.destination[destination_name] = self.template[source_name]
        source_rels = rels_name(source_name)
        if source_rels in self.template:
            root = parse_xml(self.template[source_rels])
            for rel in root:
                if rel.get("TargetMode") == "External":
                    continue
                target = resolve_target(source_name, rel.get("Target", ""))
                if rel.get("Type") in self.relationship_redirects:
                    cloned = self.relationship_redirects[rel.get("Type")]
                else:
                    cloned = self.clone_part(target)
                rel.set("Target", relative_target(destination_name, cloned))
            self.destination[rels_name(destination_name)] = xml_bytes(root)
        return destination_name

    def merge_content_types(self) -> None:
        name = "[Content_Types].xml"
        dest_root = parse_xml(self.destination[name])
        source_root = parse_xml(self.template[name])
        defaults = {el.get("Extension", "").lower(): el for el in dest_root.findall(f"{{{CT_NS}}}Default")}
        overrides = {el.get("PartName"): el for el in dest_root.findall(f"{{{CT_NS}}}Override")}
        source_defaults = {el.get("Extension", "").lower(): el for el in source_root.findall(f"{{{CT_NS}}}Default")}
        source_overrides = {el.get("PartName", "").lstrip("/"): el for el in source_root.findall(f"{{{CT_NS}}}Override")}
        for old, new in self.mapping.items():
            extension = posixpath.splitext(old)[1].lstrip(".").lower()
            if extension not in defaults and extension in source_defaults:
                copied = copy.deepcopy(source_defaults[extension])
                dest_root.append(copied)
                defaults[extension] = copied
            if old in source_overrides:
                part_name = "/" + new
                if part_name not in overrides:
                    copied = copy.deepcopy(source_overrides[old])
                    copied.set("PartName", part_name)
                    dest_root.append(copied)
                    overrides[part_name] = copied
        self.destination[name] = xml_bytes(dest_root)

def merge_template(source: Path, template: Path, output: Path) -> dict[str, Any]:
    """Build from the real template package and clone source slide graphs.

    Template masters/layouts/themes remain the original template parts. Source slideLayout and
    notesMaster relationships are redirected to presentation-level template parts;
    all other internal relationships are recursively cloned with new part names.
    """
    if source.resolve() == template.resolve():
        prs = Presentation(str(source))
        layouts = [str(layout.part.partname).lstrip("/") for master in prs.slide_masters for layout in master.slide_layouts]
        return {"merged": False, "layout_parts": layouts, "masters": [], "part_mapping": {}, "strategy": "in_place"}

    # destination=template, source graph=source
    merger = TemplateMerger(template, source)
    source_prs = Presentation(str(source))
    template_prs = Presentation(str(template))
    template_layouts = [str(layout.part.partname).lstrip("/") for master in template_prs.slide_masters for layout in master.slide_layouts]
    if not template_layouts:
        raise ValueError("template has no slide layouts")
    pres_name = "ppt/presentation.xml"
    pres_rels_name = rels_name(pres_name)

    def related_part(package: dict[str, bytes], relationship_type: str) -> str | None:
        root = parse_xml(package[pres_rels_name])
        for rel in root:
            if rel.get("Type") == relationship_type and rel.get("TargetMode") != "External":
                return resolve_target(pres_name, rel.get("Target", ""))
        return None

    template_notes = related_part(merger.destination, RT.NOTES_MASTER)
    source_notes = related_part(merger.template, RT.NOTES_MASTER)
    merger.relationship_redirects[RT.SLIDE_LAYOUT] = template_layouts[0]

    pres_root = parse_xml(merger.destination[pres_name])
    pres_rels = parse_xml(merger.destination[pres_rels_name])
    slide_list = pres_root.find(qn("p:sldIdLst"))
    if slide_list is None:
        slide_list = OxmlElement("p:sldIdLst")
        slide_size = pres_root.find(qn("p:sldSz"))
        pres_root.insert(pres_root.index(slide_size) if slide_size is not None else len(pres_root), slide_list)
    # Template sample slides are not source content. Remove only their presentation
    # references; unreachable parts are discarded by the subsequent python-pptx save.
    for slide_ref in list(slide_list):
        slide_list.remove(slide_ref)
    for rel in list(pres_rels):
        if rel.get("Type") == RT.SLIDE:
            pres_rels.remove(rel)
    used_rids = {rel.get("Id") for rel in pres_rels}

    def next_rid() -> str:
        index = 1
        while f"rId{index}" in used_rids:
            index += 1
        rid = f"rId{index}"
        used_rids.add(rid)
        return rid

    if template_notes is None and source_notes is not None:
        template_notes = merger.clone_part(source_notes)
        notes_list = pres_root.find(qn("p:notesMasterIdLst"))
        if notes_list is None:
            notes_list = OxmlElement("p:notesMasterIdLst")
            master_list = pres_root.find(qn("p:sldMasterIdLst"))
            pres_root.insert(pres_root.index(master_list) + 1 if master_list is not None else 0, notes_list)
        notes_ref = OxmlElement("p:notesMasterId")
        notes_rid = next_rid()
        notes_ref.set(qn("r:id"), notes_rid)
        notes_list.append(notes_ref)
        rel = etree.Element(f"{{{REL_NS}}}Relationship")
        rel.set("Id", notes_rid)
        rel.set("Type", RT.NOTES_MASTER)
        rel.set("Target", relative_target(pres_name, template_notes))
        pres_rels.append(rel)
    if template_notes is not None:
        merger.relationship_redirects[RT.NOTES_MASTER] = template_notes

    used_slide_ids = [256]
    slide_mapping = []
    for number, slide in enumerate(source_prs.slides, 1):
        old_slide = str(slide.part.partname).lstrip("/")
        new_slide = merger.clone_part(old_slide)
        rid = next_rid()
        rel = etree.Element(f"{{{REL_NS}}}Relationship")
        rel.set("Id", rid)
        rel.set("Type", RT.SLIDE)
        rel.set("Target", relative_target(pres_name, new_slide))
        pres_rels.append(rel)
        slide_id = max(used_slide_ids) + 1
        used_slide_ids.append(slide_id)
        slide_ref = OxmlElement("p:sldId")
        slide_ref.set("id", str(slide_id))
        slide_ref.set(qn("r:id"), rid)
        slide_list.append(slide_ref)
        slide_mapping.append({"slide": number, "source": old_slide, "output": new_slide, "rId": rid})

    merger.destination[pres_name] = xml_bytes(pres_root)
    merger.destination[pres_rels_name] = xml_bytes(pres_rels)
    merger.merge_content_types()
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, data in merger.destination.items():
            archive.writestr(name, data)
    return {
        "merged": True,
        "layout_parts": template_layouts,
        "masters": [{"output": str(master.part.partname).lstrip("/"), "preserved_from_template": True} for master in template_prs.slide_masters],
        "part_mapping": merger.mapping,
        "slides": slide_mapping,
        "notes_master": template_notes,
        "strategy": "template_base_clone_source_slides",
    }


def shape_text(shape: Any) -> str:
    if getattr(shape, "has_text_frame", False):
        return shape.text_frame.text
    if getattr(shape, "has_table", False):
        return "\n".join(cell.text for row in shape.table.rows for cell in row.cells)
    return ""


def is_picture(shape: Any) -> bool:
    return shape.element.tag == qn("p:pic")


def is_visual(shape: Any) -> bool:
    return is_picture(shape) or shape.element.tag == qn("p:graphicFrame")


def is_latent(shape: Any) -> bool:
    return bool(shape.is_placeholder and shape.placeholder_format.type in LATENT)


def content_shapes(slide: Any) -> tuple[Any | None, list[Any], list[Any]]:
    text_shapes = [
        shape for shape in slide.shapes
        if getattr(shape, "has_text_frame", False) and shape.text_frame.text.strip() and not is_latent(shape)
    ]
    title = slide.shapes.title
    if title is not None and (not title.text_frame.text.strip() or is_latent(title)):
        title = None
    if title is None and text_shapes:
        candidates = sorted(text_shapes, key=lambda shape: (shape.top or 0, -(shape.width or 0), shape.shape_id))
        title = candidates[0]
    bodies = [shape for shape in text_shapes if shape != title]
    visuals = [shape for shape in slide.shapes if is_visual(shape) and not is_latent(shape)]
    return title, bodies, visuals


def snapshot(path: Path) -> dict[str, Any]:
    prs = Presentation(str(path))
    slides = []
    for number, slide in enumerate(prs.slides, 1):
        objects = []
        for shape in slide.shapes:
            record = {
                "shape_id": shape.shape_id,
                "name": shape.name,
                "tag": etree.QName(shape.element).localname,
                "text": shape_text(shape),
                "placeholder": ph_name(shape.placeholder_format.type) if shape.is_placeholder else None,
                "idx": shape.placeholder_format.idx if shape.is_placeholder else None,
            }
            if is_picture(shape):
                try:
                    record["image_sha256"] = hashlib.sha256(shape.image.blob).hexdigest()
                except Exception:
                    record["image_sha256"] = None
            objects.append(record)
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        slides.append({
            "slide": number,
            "part": str(slide.part.partname).lstrip("/"),
            "layout": slide.slide_layout.name,
            "layout_part": str(slide.slide_layout.part.partname).lstrip("/"),
            "master_part": str(slide.slide_layout.slide_master.part.partname).lstrip("/"),
            "objects": objects,
            "notes": notes,
            "notes_sha256": sha256_text(notes),
        })
    return {"slide_width": int(prs.slide_width), "slide_height": int(prs.slide_height), "slides": slides}


def template_inventory(path: Path) -> dict[str, Any]:
    """Read the actual template inheritance and theme without modifying it."""
    prs = Presentation(str(path))
    masters = []
    for master_number, master in enumerate(prs.slide_masters, 1):
        theme_fonts: dict[str, str] = {}
        theme_colors: dict[str, str] = {}
        try:
            theme = parse_xml(master.part.part_related_by(RT.THEME).blob)
            for prefix, tag in [("major", "a:majorFont"), ("minor", "a:minorFont")]:
                font_node = theme.find(f".//{qn('a:fontScheme')}/{qn(tag)}")
                if font_node is not None:
                    for script, child_name in [("latin", "a:latin"), ("ea", "a:ea")]:
                        child = font_node.find(qn(child_name))
                        if child is not None:
                            theme_fonts[f"{prefix}_{script}"] = child.get("typeface") or ""
            color_scheme = theme.find(f".//{qn('a:clrScheme')}")
            if color_scheme is not None:
                for color_node in color_scheme:
                    value_node = next(iter(color_node), None)
                    if value_node is not None:
                        theme_colors[etree.QName(color_node).localname] = value_node.get("val") or value_node.get("lastClr") or "unknown"
        except Exception as exc:
            theme_fonts["read_error"] = str(exc)
        tx_styles = master.element.find(qn("p:txStyles"))
        text_styles: dict[str, Any] = {}
        for role, tag in [("title", "p:titleStyle"), ("body", "p:bodyStyle"), ("other", "p:otherStyle")]:
            style = tx_styles.find(qn(tag)) if tx_styles is not None else None
            levels = []
            if style is not None:
                for level_node in style:
                    match = re.fullmatch(r"lvl(\d+)pPr", etree.QName(level_node).localname)
                    if not match:
                        continue
                    default_run = level_node.find(qn("a:defRPr"))
                    levels.append({
                        "level": int(match.group(1)) - 1,
                        "size_pt": int(default_run.get("sz")) / 100 if default_run is not None and default_run.get("sz") else None,
                        "line_spacing_xml": etree.tostring(level_node.find(qn("a:lnSpc")), encoding="unicode") if level_node.find(qn("a:lnSpc")) is not None else None,
                        "space_before_xml": etree.tostring(level_node.find(qn("a:spcBef")), encoding="unicode") if level_node.find(qn("a:spcBef")) is not None else None,
                        "space_after_xml": etree.tostring(level_node.find(qn("a:spcAft")), encoding="unicode") if level_node.find(qn("a:spcAft")) is not None else None,
                    })
            text_styles[role] = levels

        def placeholders(container: Any) -> list[dict[str, Any]]:
            result = []
            for placeholder in container.placeholders:
                result.append({
                    "shape_id": placeholder.shape_id,
                    "name": placeholder.name,
                    "type": ph_name(placeholder.placeholder_format.type),
                    "idx": placeholder.placeholder_format.idx,
                    "box_emu": [int(placeholder.left), int(placeholder.top), int(placeholder.width), int(placeholder.height)] if None not in (placeholder.left, placeholder.top, placeholder.width, placeholder.height) else None,
                })
            return result

        layouts = [{
            "name": layout.name,
            "part": str(layout.part.partname).lstrip("/"),
            "placeholders": placeholders(layout),
        } for layout in master.slide_layouts]
        masters.append({
            "master": master_number,
            "part": str(master.part.partname).lstrip("/"),
            "placeholders": placeholders(master),
            "layouts": layouts,
            "theme_fonts": theme_fonts,
            "theme_colors": theme_colors,
            "text_styles": text_styles,
        })
    return {"path": str(path), "slide_width": int(prs.slide_width), "slide_height": int(prs.slide_height), "masters": masters}


def apply_slide_plan(path: Path, case: dict[str, Any]) -> list[dict[str, Any]]:
    plan = case_value(case, {"slide_plan"})
    if plan is None:
        return []
    if not isinstance(plan, list) or not all(isinstance(item, dict) for item in plan):
        raise ValueError("slide_plan must be an array of objects")
    prs = Presentation(str(path))
    ids = list(prs.slides._sldIdLst)
    selected: list[Any] = []
    changes = []
    seen: set[int] = set()
    for index, item in enumerate(plan, 1):
        source_slide = item.get("source_slide", index)
        if not isinstance(source_slide, int) or not 1 <= source_slide <= len(ids):
            raise ValueError(f"invalid slide_plan source_slide at item {index}")
        if source_slide in seen:
            raise ValueError("duplicate source_slide in slide_plan is not supported")
        seen.add(source_slide)
        selected.append(ids[source_slide - 1])
        changes.append({"output_slide": index, "source_slide": source_slide, "layout": item.get("layout"), "purpose": item.get("purpose")})
    for slide_id in ids:
        prs.slides._sldIdLst.remove(slide_id)
        if slide_id not in selected:
            prs.part.drop_rel(slide_id.rId)
    for slide_id in selected:
        prs.slides._sldIdLst.append(slide_id)
    prs.save(str(path))
    return changes


def all_layouts(prs: Any, allowed_parts: set[str] | None = None) -> list[Any]:
    layouts = []
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            part = str(layout.part.partname).lstrip("/")
            if allowed_parts is None or part in allowed_parts:
                layouts.append(layout)
    return layouts


def layout_score(slide: Any, layout: Any) -> tuple[float, list[str]]:
    title, bodies, visuals = content_shapes(slide)
    slots = [shape for shape in layout.placeholders if shape.placeholder_format.type not in LATENT]
    title_slots = [s for s in slots if s.placeholder_format.type in TITLE_TYPES]
    body_slots = [s for s in slots if s.placeholder_format.type in BODY_TYPES]
    visual_slots = [s for s in slots if s.placeholder_format.type in VISUAL_TYPES]
    score = 0.0
    reasons = []
    if title:
        score += 8 if title_slots else -10
        reasons.append("title_slot" if title_slots else "missing_title_slot")
    score += 4 * min(len(bodies), len(body_slots)) - 3 * max(0, len(bodies) - len(body_slots))
    score += 3 * min(len(visuals), len(visual_slots)) - 2 * max(0, len(visuals) - len(visual_slots))
    if len(visuals) >= 2 and len(visual_slots) >= 2:
        score += 5
        reasons.append("multiple_visual_slots")
    if len(slots) > len(bodies) + len(visuals) + (1 if title else 0) + 2:
        score -= 0.5
    return score, reasons


def assign_layouts(path: Path, case: dict[str, Any], allowed_parts: Iterable[str]) -> list[dict[str, Any]]:
    prs = Presentation(str(path))
    layouts = all_layouts(prs, set(allowed_parts))
    if not layouts:
        raise ValueError("template has no usable slide layouts")
    plan = case_value(case, {"slide_plan"}) or []
    replacements: dict[str, bytes] = {}
    assignments = []
    for number, slide in enumerate(prs.slides, 1):
        requested = plan[number - 1].get("layout") if number <= len(plan) else None
        selected = None
        status = "content_scored"
        reasons: list[str] = []
        if requested:
            selected = next((layout for layout in layouts if layout.name.lower() == str(requested).lower()), None)
            if selected is None:
                status = "requested_layout_missing_fallback"
                reasons.append(str(requested))
            else:
                status = "explicit_plan"
        if selected is None:
            ranked = sorted(((layout_score(slide, layout)[0], -index, layout) for index, layout in enumerate(layouts)), key=lambda row: (row[0], row[1]), reverse=True)
            selected = ranked[0][2]
            reasons.extend(layout_score(slide, selected)[1])
        layout_part = str(selected.part.partname).lstrip("/")
        slide_part = str(slide.part.partname).lstrip("/")
        slide_rels_name = rels_name(slide_part)
        with zipfile.ZipFile(path) as archive:
            rels_root = parse_xml(archive.read(slide_rels_name))
        found = False
        for rel in rels_root:
            if rel.get("Type") == RT.SLIDE_LAYOUT:
                rel.set("Target", relative_target(slide_part, layout_part))
                found = True
        if not found:
            raise ValueError(f"slide has no layout relationship: {slide_part}")
        replacements[slide_rels_name] = xml_bytes(rels_root)
        assignments.append({
            "slide": number,
            "source_layout": slide.slide_layout.name,
            "target_layout": selected.name,
            "target_layout_part": layout_part,
            "target_master_part": str(selected.slide_master.part.partname).lstrip("/"),
            "status": status,
            "reasons": reasons,
        })
    zip_replace(path, replacements)
    return assignments


@dataclass
class TextStyle:
    size_pt: float
    level_properties: Any | None
    run_properties: Any | None
    origin: str


class StyleResolver:
    def __init__(self, layout: Any, role: str):
        self.layout = layout
        self.master = layout.slide_master
        self.role = role
        self.theme = self.read_theme()

    def read_theme(self) -> dict[str, str]:
        result: dict[str, str] = {}
        try:
            root = parse_xml(self.master.part.part_related_by(RT.THEME).blob)
            for prefix, tag in [("major", "a:majorFont"), ("minor", "a:minorFont")]:
                node = root.find(f".//{qn('a:fontScheme')}/{qn(tag)}")
                if node is not None:
                    for script, child_name in [("latin", "a:latin"), ("ea", "a:ea")]:
                        child = node.find(qn(child_name))
                        if child is not None and child.get("typeface"):
                            result[f"{prefix}_{script}"] = child.get("typeface")
        except Exception:
            pass
        return result

    def master_level(self, level: int) -> Any | None:
        tx_styles = self.master.element.find(qn("p:txStyles"))
        if tx_styles is None:
            return None
        style_name = {"title": "p:titleStyle", "body": "p:bodyStyle", "other": "p:otherStyle"}[self.role]
        style = tx_styles.find(qn(style_name))
        return style.find(qn(f"a:lvl{min(9, level + 1)}pPr")) if style is not None else None

    def layout_level(self, slot: Any, level: int) -> Any | None:
        if slot is None or not getattr(slot, "has_text_frame", False):
            return None
        list_style = slot.text_frame._txBody.find(qn("a:lstStyle"))
        return list_style.find(qn(f"a:lvl{min(9, level + 1)}pPr")) if list_style is not None else None

    def resolve(self, slot: Any, level: int) -> TextStyle:
        layout_level = self.layout_level(slot, level)
        master_level = self.master_level(level)
        level_properties = layout_level if layout_level is not None else master_level
        origin = "layout" if layout_level is not None else "master"
        run_properties = level_properties.find(qn("a:defRPr")) if level_properties is not None else None
        default_size = {"title": 30.0, "body": 18.0, "other": 16.0}[self.role]
        size = default_size
        if run_properties is not None and run_properties.get("sz"):
            size = int(run_properties.get("sz")) / 100
            origin += "_defRPr"
        else:
            origin += "_fallback_size"
        if self.role == "body":
            size = max(12.0, size - 2.0 * level)
        return TextStyle(size, level_properties, run_properties, origin)


def set_geometry(shape: Any, box: tuple[int, int, int, int]) -> None:
    left, top, width, height = [int(value) for value in box]
    shape.left, shape.top, shape.width, shape.height = left, top, max(1, width), max(1, height)


def slot_box(slot: Any) -> tuple[int, int, int, int]:
    return int(slot.left), int(slot.top), int(slot.width), int(slot.height)


def map_to_slot(shape: Any, slot: Any) -> None:
    nv_pr = shape.element.find(f".//{qn('p:nvPr')}")
    if nv_pr is None:
        raise ValueError(f"shape has no non-visual properties: {shape.name}")
    for old in list(nv_pr.findall(qn("p:ph"))):
        nv_pr.remove(old)
    placeholder = OxmlElement("p:ph")
    placeholder.set("type", slot.element.ph_type.xml_value)
    placeholder.set("idx", str(slot.placeholder_format.idx))
    nv_pr.insert(0, placeholder)


def contain_box(image_size: tuple[int, int], box: tuple[int, int, int, int]) -> tuple[int, int, int, int]:
    left, top, width, height = box
    image_width, image_height = image_size
    if image_width <= 0 or image_height <= 0:
        return box
    scale = min(width / image_width, height / image_height)
    new_width = max(1, round(image_width * scale))
    new_height = max(1, round(image_height * scale))
    return left + (width - new_width) // 2, top + (height - new_height) // 2, new_width, new_height


def fit_picture(shape: Any, box: tuple[int, int, int, int]) -> dict[str, Any]:
    before = [float(shape.crop_left), float(shape.crop_right), float(shape.crop_top), float(shape.crop_bottom)]
    shape.crop_left = shape.crop_right = shape.crop_top = shape.crop_bottom = 0.0
    try:
        with Image.open(io.BytesIO(shape.image.blob)) as image:
            image_size = image.size
        final_box = contain_box(image_size, box)
        status = "contain"
    except Exception:
        final_box = box
        image_size = None
        status = "unknown_image_aspect_box_fit"
    set_geometry(shape, final_box)
    return {"mode": status, "image_px": image_size, "crop_before": before, "crop_after": [0, 0, 0, 0], "box_emu": list(final_box)}


def estimate_line_count(text: str, width_pt: float, size_pt: float) -> int:
    if not text:
        return 1
    capacity = max(1.0, width_pt / max(1.0, size_pt))
    lines = 0
    for paragraph in text.splitlines() or [text]:
        units = 0.0
        current = 0
        for char in paragraph:
            weight = 1.0 if ord(char) > 0x2E7F else (0.34 if char == " " else 0.56)
            if units + weight > capacity and units:
                current += 1
                units = weight
            else:
                units += weight
        lines += max(1, current + 1)
    return lines


def set_run_typefaces(run_properties: Any, latin: str, east_asian: str) -> None:
    latin_el = run_properties.find(qn("a:latin"))
    if latin_el is None:
        latin_el = OxmlElement("a:latin")
        run_properties.append(latin_el)
    latin_el.set("typeface", latin)
    ea_el = run_properties.find(qn("a:ea"))
    if ea_el is None:
        ea_el = OxmlElement("a:ea")
        latin_el.addnext(ea_el)
    ea_el.set("typeface", east_asian or latin)
    cs_el = run_properties.find(qn("a:cs"))
    if cs_el is None:
        cs_el = OxmlElement("a:cs")
        ea_el.addnext(cs_el)
    cs_el.set("typeface", latin)


def replace_paragraph_spacing(paragraph: Any, level_properties: Any | None) -> list[str]:
    if level_properties is None:
        return []
    p_pr = paragraph._p.get_or_add_pPr()
    changed = []
    for tag in ["a:lnSpc", "a:spcBef", "a:spcAft"]:
        source = level_properties.find(qn(tag))
        if source is None:
            continue
        for old in list(p_pr.findall(qn(tag))):
            p_pr.remove(old)
        copied = copy.deepcopy(source)
        # These are the first three children in the DrawingML paragraph schema.
        position = {"a:lnSpc": 0, "a:spcBef": 1, "a:spcAft": 2}[tag]
        p_pr.insert(min(position, len(p_pr)), copied)
        changed.append(tag)
    return changed


def apply_text_style(shape: Any, resolver: StyleResolver, slot: Any, fonts: dict[str, str], minimum_pt: float) -> dict[str, Any]:
    text_frame = shape.text_frame
    text_frame.word_wrap = True
    text_frame.auto_size = MSO_AUTO_SIZE.NONE
    width_pt = max(1.0, (shape.width - text_frame.margin_left - text_frame.margin_right) / EMU_PER_PT)
    height_pt = max(1.0, (shape.height - text_frame.margin_top - text_frame.margin_bottom) / EMU_PER_PT)
    initial_sizes: list[float] = []
    final_sizes: list[float] = []
    origins: set[str] = set()
    overflow_before = False
    overflow_after = False
    for paragraph in text_frame.paragraphs:
        style = resolver.resolve(slot, paragraph.level)
        origins.add(style.origin)
        size = style.size_pt
        lines = estimate_line_count(paragraph.text, width_pt, size)
        if lines * size * 1.2 > height_pt:
            overflow_before = True
        while size > minimum_pt and lines * size * 1.2 > height_pt:
            size = max(minimum_pt, size - 1.0)
            lines = estimate_line_count(paragraph.text, width_pt, size)
        if lines * size * 1.2 > height_pt + 0.5:
            overflow_after = True
        initial_sizes.append(style.size_pt)
        final_sizes.append(size)
        replace_paragraph_spacing(paragraph, style.level_properties)
        targets = [run._r.get_or_add_rPr() for run in paragraph.runs]
        targets.append(paragraph._p.get_or_add_endParaRPr())
        for run_properties in targets:
            run_properties.set("sz", str(round(size * 100)))
            set_run_typefaces(run_properties, fonts["title_latin"] if resolver.role == "title" else fonts["latin"], fonts["ea"])
            if style.run_properties is not None and run_properties.find(qn("a:hlinkClick")) is None:
                color = style.run_properties.find(qn("a:solidFill"))
                if color is not None:
                    for old in list(run_properties.findall(qn("a:solidFill"))):
                        run_properties.remove(old)
                    latin = run_properties.find(qn("a:latin"))
                    run_properties.insert(run_properties.index(latin) if latin is not None else 0, copy.deepcopy(color))
    return {
        "style_origins": sorted(origins),
        "template_sizes_pt": initial_sizes,
        "applied_sizes_pt": final_sizes,
        "minimum_pt": minimum_pt,
        "estimated_overflow_before": overflow_before,
        "estimated_overflow_after": overflow_after,
        "estimation_only": True,
    }


def next_shape_id(slide: Any) -> int:
    return max([shape.shape_id for shape in slide.shapes] + [1]) + 1


def clone_latent_placeholder(slide: Any, slot: Any) -> Any:
    element = copy.deepcopy(slot.element)
    new_id = next_shape_id(slide)
    c_nv_pr = element.find(f".//{qn('p:cNvPr')}")
    if c_nv_pr is not None:
        c_nv_pr.set("id", str(new_id))
    slide.shapes._spTree.append(element)
    return next(shape for shape in slide.shapes if shape.shape_id == new_id)


def add_page_number(slide: Any, number: int, box: tuple[int, int, int, int], fonts: dict[str, str]) -> Any:
    shape = slide.shapes.add_textbox(*box)
    shape.name = "Fallback Slide Number"
    text_frame = shape.text_frame
    text_frame.clear()
    paragraph = text_frame.paragraphs[0]
    field = OxmlElement("a:fld")
    field.set("id", "{" + str(uuid.uuid4()).upper() + "}")
    field.set("type", "slidenum")
    run_properties = OxmlElement("a:rPr")
    run_properties.set("lang", "en-US")
    run_properties.set("sz", "1200")
    set_run_typefaces(run_properties, fonts["latin"], fonts["ea"])
    field.append(run_properties)
    text = OxmlElement("a:t")
    text.text = str(number)
    field.append(text)
    paragraph._p.append(field)
    return shape


def ensure_footer_and_number(slide: Any, number: int, footer_text: str | None, fonts: dict[str, str]) -> list[dict[str, Any]]:
    events = []
    slots = {shape.placeholder_format.type: shape for shape in slide.slide_layout.placeholders if shape.placeholder_format.type in LATENT}
    for kind in [PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER]:
        existing = [shape for shape in slide.shapes if shape.is_placeholder and shape.placeholder_format.type == kind]
        if len(existing) > 1:
            events.append({"event": "duplicate_placeholder", "type": ph_name(kind), "count": len(existing)})
        shape = existing[0] if existing else None
        if shape is None and kind in slots:
            shape = clone_latent_placeholder(slide, slots[kind])
            events.append({"event": "cloned_latent_placeholder", "type": ph_name(kind), "idx": slots[kind].placeholder_format.idx})
        if shape is None and kind == PP_PLACEHOLDER.SLIDE_NUMBER:
            width, height = int(slide.part.package.presentation_part.presentation.slide_width), int(slide.part.package.presentation_part.presentation.slide_height)
            shape = add_page_number(slide, number, (int(width * 0.88), int(height * 0.92), int(width * 0.08), int(height * 0.045)), fonts)
            events.append({"event": "missing_slot", "type": "SLIDE_NUMBER", "fallback": "editable_textbox_with_slidenum_field"})
        if shape is None and kind == PP_PLACEHOLDER.FOOTER and footer_text:
            width, height = int(slide.part.package.presentation_part.presentation.slide_width), int(slide.part.package.presentation_part.presentation.slide_height)
            shape = slide.shapes.add_textbox(int(width * 0.06), int(height * 0.92), int(width * 0.65), int(height * 0.045))
            shape.name = "Fallback Footer"
            events.append({"event": "missing_slot", "type": "FOOTER", "fallback": "editable_textbox"})
        if shape is not None and kind == PP_PLACEHOLDER.FOOTER and footer_text is not None:
            shape.text_frame.text = footer_text
            events.append({"event": "footer_text_set", "source": "case_or_source"})
        if shape is not None:
            events.append({"event": "special_placeholder_present", "type": ph_name(kind), "shape_id": shape.shape_id})
    return events


def fallback_regions(prs: Any, title: Any | None) -> tuple[tuple[int, int, int, int], tuple[int, int, int, int]]:
    width, height = int(prs.slide_width), int(prs.slide_height)
    title_box = (int(width * 0.06), int(height * 0.05), int(width * 0.88), int(height * 0.13))
    content_top = int(height * 0.22)
    if title is not None:
        content_top = max(content_top, int(title.top + title.height + height * 0.025))
    content_box = (int(width * 0.06), content_top, int(width * 0.88), max(1, int(height * 0.88) - content_top))
    return title_box, content_box


def adapt_presentation(path: Path, assignments: list[dict[str, Any]], case: dict[str, Any], original_snapshot: dict[str, Any]) -> dict[str, Any]:
    prs = Presentation(str(path))
    available = available_font_families()
    evidence = []
    all_font_events = []
    footer_text = case_value(case, {"footer", "footer_text"})
    if footer_text is not None and not isinstance(footer_text, str):
        footer_text = str(footer_text)
    slide_plan = case_value(case, {"slide_plan"}) or []
    for number, slide in enumerate(prs.slides, 1):
        source_number = slide_plan[number - 1].get("source_slide", number) if number <= len(slide_plan) else number
        original = original_snapshot["slides"][source_number - 1] if isinstance(source_number, int) and 1 <= source_number <= len(original_snapshot["slides"]) else None
        original_objects = {obj["shape_id"]: obj for obj in original["objects"]} if original else {}
        layout = slide.slide_layout
        slots = [shape for shape in layout.placeholders if shape.placeholder_format.type not in LATENT]
        used_slots: set[int] = set()
        title, bodies, visuals = content_shapes(slide)
        title_box_fallback, content_fallback = fallback_regions(prs, title)
        page_events: list[dict[str, Any]] = []
        mappings: list[dict[str, Any]] = []
        font_cache: dict[str, tuple[StyleResolver, dict[str, str]]] = {}

        def style_for(role: str) -> tuple[StyleResolver, dict[str, str]]:
            if role not in font_cache:
                resolver = StyleResolver(layout, role)
                fonts, events = choose_fonts(resolver.theme, available)
                for event in events:
                    all_font_events.append({"slide": number, **event})
                font_cache[role] = resolver, fonts
            return font_cache[role]

        def register_mapping(shape: Any, role: str, slot: Any | None, box: tuple[int, int, int, int]) -> None:
            if slot is not None:
                map_to_slot(shape, slot)
                used_slots.add(slot.placeholder_format.idx)
                set_geometry(shape, box)
                target = {"layout": layout.name, "idx": slot.placeholder_format.idx, "type": ph_name(slot.placeholder_format.type)}
                status = "mapped"
            else:
                set_geometry(shape, box)
                target = None
                status = "missing_slot_fallback"
                page_events.append({"event": "missing_slot", "role": role, "shape_id": shape.shape_id, "fallback": "original_object_retained_repositioned"})
            source_object = original_objects.get(shape.shape_id)
            source_text_hash = source_object and sha256_text(source_object["text"])
            record = {"shape_id": shape.shape_id, "shape_name": shape.name, "role": role, "status": status, "slot": target, "source_text_sha256": source_text_hash, "text_sha256": sha256_text(shape_text(shape)), "text_preserved": bool(source_object and source_text_hash == sha256_text(shape_text(shape)))}
            if is_picture(shape):
                try:
                    output_image_hash = hashlib.sha256(shape.image.blob).hexdigest()
                except Exception:
                    output_image_hash = None
                record["source_image_sha256"] = source_object.get("image_sha256") if source_object else None
                record["output_image_sha256"] = output_image_hash
                record["image_preserved"] = bool(source_object and source_object.get("image_sha256") == output_image_hash)
            mappings.append(record)

        if title is not None:
            slot = next((s for s in slots if s.placeholder_format.type in TITLE_TYPES and s.placeholder_format.idx not in used_slots), None)
            box = slot_box(slot) if slot is not None else title_box_fallback
            register_mapping(title, "title", slot, box)
            resolver, fonts = style_for("title")
            minimum = max(18.0, resolver.resolve(slot, 0).size_pt * 0.55)
            text_result = apply_text_style(title, resolver, slot, fonts, minimum)
            if text_result["estimated_overflow_after"]:
                following_tops = [int(s.top) for s in slots if s.placeholder_format.type not in TITLE_TYPES and int(s.top) > int(title.top)]
                available_bottom = min(following_tops) - int(prs.slide_height * 0.02) if following_tops else int(prs.slide_height * 0.38)
                needed_pt = 0.0
                for paragraph, size in zip(title.text_frame.paragraphs, text_result["applied_sizes_pt"]):
                    width_pt = max(1.0, (title.width - title.text_frame.margin_left - title.text_frame.margin_right) / EMU_PER_PT)
                    needed_pt += estimate_line_count(paragraph.text, width_pt, size) * size * 1.2
                needed_height = int((needed_pt * EMU_PER_PT) + title.text_frame.margin_top + title.text_frame.margin_bottom)
                expanded_height = min(max(int(title.height), needed_height), max(int(title.height), available_bottom - int(title.top)))
                if expanded_height > int(title.height):
                    old_height = int(title.height)
                    title.height = expanded_height
                    text_result = apply_text_style(title, resolver, slot, fonts, minimum)
                    page_events.append({"event": "title_box_expanded", "shape_id": title.shape_id, "old_height_emu": old_height, "new_height_emu": int(title.height)})
            page_events.append({"event": "long_title_policy" if len(title.text) > 45 else "title_style", "shape_id": title.shape_id, **text_result})
            if text_result["estimated_overflow_after"]:
                page_events.append({"event": "overflow_risk", "shape_id": title.shape_id, "action": "full_text_retained_visual_review_required"})
        elif any(s.placeholder_format.type in TITLE_TYPES for s in slots):
            page_events.append({"event": "empty_title_source", "action": "no_title_invented"})

        generic_slots = [s for s in slots if s.placeholder_format.type in BODY_TYPES]
        reserved_for_text = len(bodies)
        leftover_visuals = []
        for visual in visuals:
            exact_type = PP_PLACEHOLDER.PICTURE if is_picture(visual) else (PP_PLACEHOLDER.TABLE if getattr(visual, "has_table", False) else PP_PLACEHOLDER.CHART)
            slot = next((s for s in slots if s.placeholder_format.type == exact_type and s.placeholder_format.idx not in used_slots), None)
            if slot is None:
                available_generic = [s for s in generic_slots if s.placeholder_format.idx not in used_slots]
                if len(available_generic) > reserved_for_text:
                    slot = available_generic[0]
            if slot is None:
                leftover_visuals.append(visual)
                continue
            box = slot_box(slot)
            register_mapping(visual, "picture" if is_picture(visual) else "native_graphic", slot, box)
            if is_picture(visual):
                page_events.append({"event": "picture_fit", "shape_id": visual.shape_id, **fit_picture(visual, box)})
            else:
                set_geometry(visual, box)
                page_events.append({"event": "native_graphic_fit", "shape_id": visual.shape_id, "editable": True, "box_emu": list(box)})

        fallback_body_total = max(0, len(bodies) - len([s for s in generic_slots if s.placeholder_format.idx not in used_slots]))
        fallback_body_index = 0
        body_zone_height = int(content_fallback[3] * (0.38 if leftover_visuals and fallback_body_total else 1.0))
        for body in bodies:
            slot = next((s for s in generic_slots if s.placeholder_format.idx not in used_slots), None)
            if slot is not None:
                box = slot_box(slot)
            else:
                share = body_zone_height // max(1, fallback_body_total)
                box = (content_fallback[0], content_fallback[1] + fallback_body_index * share, content_fallback[2], share)
                fallback_body_index += 1
            register_mapping(body, "body", slot, box)
            resolver, fonts = style_for("body")
            minimum = max(12.0, resolver.resolve(slot, 0).size_pt - 6.0)
            text_result = apply_text_style(body, resolver, slot, fonts, minimum)
            page_events.append({"event": "body_style", "shape_id": body.shape_id, **text_result})
            if text_result["estimated_overflow_after"]:
                page_events.append({"event": "overflow_risk", "shape_id": body.shape_id, "action": "full_text_retained_visual_review_required"})

        if leftover_visuals:
            visual_region = content_fallback
            if fallback_body_total:
                offset = body_zone_height + int(content_fallback[3] * 0.03)
                visual_region = (content_fallback[0], content_fallback[1] + offset, content_fallback[2], max(1, content_fallback[3] - offset))
            count = len(leftover_visuals)
            columns = 2 if count >= 2 else 1
            gap = int(visual_region[2] * 0.04)
            cell_width = (visual_region[2] - gap * (columns - 1)) // columns
            rows = math.ceil(count / columns)
            cell_height = (visual_region[3] - gap * (rows - 1)) // rows
            for index, visual in enumerate(leftover_visuals):
                col, row = index % columns, index // columns
                box = (visual_region[0] + col * (cell_width + gap), visual_region[1] + row * (cell_height + gap), cell_width, cell_height)
                register_mapping(visual, "picture" if is_picture(visual) else "native_graphic", None, box)
                if is_picture(visual):
                    page_events.append({"event": "picture_fit", "shape_id": visual.shape_id, **fit_picture(visual, box)})
                else:
                    page_events.append({"event": "native_graphic_fit", "shape_id": visual.shape_id, "editable": True, "box_emu": list(box)})
            if count >= 2:
                page_events.append({"event": "double_visual_fallback", "count": count, "layout": "side_by_side_contain"})

        # Empty placeholders from the former layout carry no content and would conflict with new idx values.
        mapped_ids = {record["shape_id"] for record in mappings}
        for shape in list(slide.shapes):
            if shape.shape_id not in mapped_ids and shape.is_placeholder and not is_latent(shape) and not shape_text(shape).strip() and not is_visual(shape):
                shape.element.getparent().remove(shape.element)
                page_events.append({"event": "empty_former_placeholder_removed", "shape_id": shape.shape_id})

        _, fonts = style_for("body")
        page_events.extend(ensure_footer_and_number(slide, number, footer_text, fonts))
        notes = slide.notes_slide.notes_text_frame.text if slide.has_notes_slide else ""
        evidence.append({
            "slide": number,
            "source_slide": original["slide"] if original else None,
            "source_part": original["part"] if original else None,
            "output_part": str(slide.part.partname).lstrip("/"),
            "layout": layout.name,
            "layout_part": str(layout.part.partname).lstrip("/"),
            "master_part": str(layout.slide_master.part.partname).lstrip("/"),
            "layout_assignment": assignments[number - 1] if number - 1 < len(assignments) else None,
            "objects": mappings,
            "events": page_events,
            "source_notes_sha256": original["notes_sha256"] if original else None,
            "output_notes_sha256": sha256_text(notes),
            "notes_preserved": bool(original and original["notes_sha256"] == sha256_text(notes)),
            "visual_review": "pending",
        })
    prs.save(str(path))
    expected = target_page_count(case)
    page_deviation = None
    if expected is not None and expected != len(prs.slides):
        page_deviation = {"expected": expected, "actual": len(prs.slides), "status": "requires_human_confirmation", "action": "content_not_deleted_or_invented"}
    return {"slides": evidence, "font_events": all_font_events, "page_deviation": page_deviation, "slide_count": len(prs.slides)}
