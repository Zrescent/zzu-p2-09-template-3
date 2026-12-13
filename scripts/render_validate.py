"""Structural validation and deterministic rendering helpers for PPTX decks.

The renderer deliberately does not perform or claim visual review.  Every page
that is successfully rasterized is marked ``pending_visual_review``.
"""

from __future__ import annotations

import hashlib
import json
import os
import posixpath
import re
import shutil
import subprocess
import zipfile
from pathlib import Path
from typing import Any
from urllib.parse import unquote, urlsplit
from xml.etree import ElementTree as ET

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE


_RELATIONSHIP_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_PRESENTATION_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
_DOCUMENT_RELATIONSHIP_NS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
)
_COMMAND_TIMEOUT_SECONDS = 180
_EDGE_TOLERANCE_POINTS = 1.0


def _file_record(path: Path) -> dict[str, Any]:
    """Return a small, JSON-serializable file existence/size record."""
    path = Path(path)
    try:
        is_file = path.is_file()
        size = path.stat().st_size if is_file else 0
    except OSError:
        is_file = False
        size = 0
    return {"path": str(path), "exists": is_file, "bytes": size}


def _write_json(path: Path, payload: dict[str, Any]) -> None:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as stream:
        json.dump(payload, stream, ensure_ascii=False, indent=2)
        stream.write("\n")


def _issue(code: str, summary: str, **details: Any) -> dict[str, Any]:
    result: dict[str, Any] = {"code": code, "message": summary}
    # Exception details are often naturally named ``message`` at call sites;
    # retain both that detail and the stable human-readable issue summary.
    if "message" in details:
        result["detail"] = details.pop("message")
    result.update(details)
    return result


def _local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _relationship_source(rels_name: str) -> tuple[str, str]:
    """Return (source part, source directory) for a .rels package part."""
    if rels_name == "_rels/.rels":
        return "", ""
    match = re.fullmatch(r"(.+)/_rels/([^/]+)\.rels", rels_name)
    if not match:
        return "", ""
    directory, source_filename = match.groups()
    return f"{directory}/{source_filename}", directory


def _resolve_target(source_directory: str, target: str) -> str:
    # Fragments and queries identify a location within a part, not a ZIP name.
    target_path = unquote(urlsplit(target).path).replace("\\", "/")
    if target_path.startswith("/"):
        resolved = posixpath.normpath(target_path.lstrip("/"))
    else:
        resolved = posixpath.normpath(posixpath.join(source_directory, target_path))
    return "" if resolved == "." else resolved


def _natural_slide_key(part_name: str) -> tuple[int, str]:
    match = re.search(r"slide(\d+)\.xml$", part_name)
    return (int(match.group(1)) if match else 2**31 - 1, part_name)


def _shape_text_chunks(shapes: Any) -> list[str]:
    chunks: list[str] = []
    for shape in shapes:
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            chunks.extend(_shape_text_chunks(shape.shapes))
        if getattr(shape, "has_text_frame", False):
            chunks.append(shape.text)
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    chunks.append(cell.text)
    return chunks


def _slide_text(slide: Any) -> str:
    return "\n".join(_shape_text_chunks(slide.shapes))


def _slide_notes(slide: Any) -> str:
    if not slide.has_notes_slide:
        return ""
    notes_frame = slide.notes_slide.notes_text_frame
    return notes_frame.text if notes_frame is not None else ""


def _text_digest(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def _inspect_slide_shapes(slide: Any, slide_width: int, slide_height: int) -> dict[str, Any]:
    outside: list[dict[str, Any]] = []
    cropped: list[dict[str, Any]] = []
    geometry_warnings: list[dict[str, Any]] = []

    for index, shape in enumerate(slide.shapes, start=1):
        descriptor = {
            "shape_index": index,
            "shape_name": getattr(shape, "name", ""),
            "shape_type": str(getattr(shape, "shape_type", "")),
        }
        try:
            left = int(shape.left)
            top = int(shape.top)
            width = int(shape.width)
            height = int(shape.height)
            right = left + width
            bottom = top + height
            overflow = {
                "left": max(0, -left),
                "top": max(0, -top),
                "right": max(0, right - slide_width),
                "bottom": max(0, bottom - slide_height),
            }
            if any(overflow.values()):
                outside.append(
                    {
                        **descriptor,
                        "bounds_emu": {
                            "left": left,
                            "top": top,
                            "right": right,
                            "bottom": bottom,
                        },
                        "overflow_emu": overflow,
                    }
                )
        except (AttributeError, TypeError, ValueError) as exc:
            geometry_warnings.append({**descriptor, "message": str(exc)})

        if shape.element.tag.endswith("}pic"):
            try:
                crop = {
                    "left": float(shape.crop_left),
                    "top": float(shape.crop_top),
                    "right": float(shape.crop_right),
                    "bottom": float(shape.crop_bottom),
                }
                if any(abs(value) > 1e-9 for value in crop.values()):
                    cropped.append({**descriptor, "crop": crop})
            except (AttributeError, TypeError, ValueError) as exc:
                geometry_warnings.append(
                    {**descriptor, "message": f"Unable to read picture crop: {exc}"}
                )

    return {
        "shape_count": len(slide.shapes),
        "out_of_slide_shapes": outside,
        "cropped_pictures": cropped,
        "geometry_warnings": geometry_warnings,
    }


def _read_package(
    pptx_path: Path, report: dict[str, Any]
) -> tuple[list[str], dict[str, list[dict[str, str]]]]:
    """Check ZIP/OPC integrity and return slide order and internal relationships."""
    slide_parts: list[str] = []
    relationships_by_source: dict[str, list[dict[str, str]]] = {}
    checks = report["checks"]

    try:
        with zipfile.ZipFile(pptx_path, "r") as archive:
            names = set(archive.namelist())
            bad_member = archive.testzip()
            if bad_member is not None:
                message = f"CRC check failed for ZIP member: {bad_member}"
                report["errors"].append(_issue("zip_crc_error", message, member=bad_member))
                checks["zip_integrity"] = {"status": "failed", "bad_member": bad_member}
            else:
                checks["zip_integrity"] = {
                    "status": "passed",
                    "member_count": len(names),
                }

            relationship_count = 0
            missing_targets: list[dict[str, Any]] = []
            invalid_relationship_parts: list[dict[str, str]] = []
            presentation_relationships: dict[str, str] = {}

            for name in sorted(names):
                if not name.endswith(".rels"):
                    continue
                source_part, source_directory = _relationship_source(name)
                try:
                    root = ET.fromstring(archive.read(name))
                except (ET.ParseError, KeyError, OSError) as exc:
                    invalid_relationship_parts.append({"part": name, "message": str(exc)})
                    continue

                for relationship in root:
                    if _local_name(relationship.tag) != "Relationship":
                        continue
                    relationship_id = relationship.attrib.get("Id", "")
                    relationship_type = relationship.attrib.get("Type", "")
                    target = relationship.attrib.get("Target", "")
                    target_mode = relationship.attrib.get("TargetMode", "Internal")
                    if target_mode.lower() == "external":
                        continue
                    relationship_count += 1
                    resolved = _resolve_target(source_directory, target)
                    record = {
                        "id": relationship_id,
                        "type": relationship_type,
                        "target": target,
                        "resolved_target": resolved,
                    }
                    relationships_by_source.setdefault(source_part, []).append(record)
                    if not resolved or resolved.startswith("../") or resolved not in names:
                        missing_targets.append(
                            {
                                "rels_part": name,
                                "source_part": source_part,
                                **record,
                            }
                        )
                    if source_part == "ppt/presentation.xml":
                        presentation_relationships[relationship_id] = resolved

            checks["relationships"] = {
                "status": "failed" if missing_targets or invalid_relationship_parts else "passed",
                "internal_relationships_checked": relationship_count,
                "missing_targets": missing_targets,
                "invalid_relationship_parts": invalid_relationship_parts,
            }
            for missing in missing_targets:
                report["errors"].append(
                    _issue(
                        "missing_relationship_target",
                        "An internal OPC relationship target does not resolve.",
                        **missing,
                    )
                )
            for invalid in invalid_relationship_parts:
                report["errors"].append(
                    _issue(
                        "invalid_relationship_xml",
                        "A relationship part could not be parsed.",
                        **invalid,
                    )
                )

            presentation_part = "ppt/presentation.xml"
            if presentation_part in names:
                try:
                    presentation_root = ET.fromstring(archive.read(presentation_part))
                    slide_id_list = presentation_root.find(
                        f"{{{_PRESENTATION_NS}}}sldIdLst"
                    )
                    if slide_id_list is not None:
                        for slide_id in slide_id_list:
                            relationship_id = slide_id.attrib.get(
                                f"{{{_DOCUMENT_RELATIONSHIP_NS}}}id", ""
                            )
                            target = presentation_relationships.get(relationship_id)
                            if target:
                                slide_parts.append(target)
                            else:
                                report["errors"].append(
                                    _issue(
                                        "unresolved_presentation_slide",
                                        "A presentation slide ID has no internal slide target.",
                                        relationship_id=relationship_id,
                                    )
                                )
                except (ET.ParseError, KeyError, OSError) as exc:
                    report["errors"].append(
                        _issue(
                            "invalid_presentation_xml",
                            "ppt/presentation.xml could not be parsed.",
                            message=str(exc),
                        )
                    )
            else:
                report["errors"].append(
                    _issue(
                        "missing_presentation_part",
                        "The package does not contain ppt/presentation.xml.",
                    )
                )

            if not slide_parts:
                slide_parts = sorted(
                    (
                        name
                        for name in names
                        if re.fullmatch(r"ppt/slides/slide\d+\.xml", name)
                    ),
                    key=_natural_slide_key,
                )
    except (OSError, zipfile.BadZipFile, zipfile.LargeZipFile) as exc:
        checks["zip_integrity"] = {"status": "failed", "message": str(exc)}
        checks["relationships"] = {"status": "not_run"}
        report["errors"].append(
            _issue("invalid_zip", "The PPTX is not a readable ZIP package.", message=str(exc))
        )

    return slide_parts, relationships_by_source


def _record_source_comparison(
    report: dict[str, Any], output_presentation: Any, expected_source: Path
) -> None:
    try:
        source_presentation = Presentation(str(expected_source))
    except Exception as exc:  # python-pptx exposes several format-related exceptions.
        report["errors"].append(
            _issue(
                "source_reopen_failed",
                "The expected source presentation could not be opened.",
                path=str(expected_source),
                message=str(exc),
            )
        )
        return

    source_count = len(source_presentation.slides)
    output_count = len(output_presentation.slides)
    report["source_slide_count"] = source_count
    report["source_count_match"] = source_count == output_count
    if source_count != output_count:
        report["warnings"].append(
            _issue(
                "source_slide_count_mismatch",
                "Source and output slide counts differ; only corresponding slides are compared.",
                source_slide_count=source_count,
                output_slide_count=output_count,
                compared_slide_count=min(source_count, output_count),
            )
        )

    for index in range(output_count):
        page = report["per_page"][index]
        if index >= source_count:
            page["source_comparison"] = {
                "compared": False,
                "reason": "no_corresponding_source_slide",
            }
            continue

        source_slide = source_presentation.slides[index]
        output_slide = output_presentation.slides[index]
        try:
            source_text = _slide_text(source_slide)
            output_text = _slide_text(output_slide)
            source_notes = _slide_notes(source_slide)
            output_notes = _slide_notes(output_slide)
        except Exception as exc:
            page["source_comparison"] = {
                "compared": False,
                "reason": "text_or_notes_extraction_failed",
                "message": str(exc),
            }
            page["warnings"].append(
                _issue(
                    "source_comparison_extraction_failed",
                    "Text or speaker notes could not be extracted for comparison.",
                    message=str(exc),
                )
            )
            continue

        source_objects = {
            shape.shape_id: shape
            for shape in source_slide.shapes
            if _shape_text_chunks([shape]) or shape.element.tag.endswith("}pic")
        }
        output_objects = {shape.shape_id: shape for shape in output_slide.shapes}
        changed_objects: list[dict[str, Any]] = []
        for shape_id, source_shape in source_objects.items():
            output_shape = output_objects.get(shape_id)
            if output_shape is None:
                changed_objects.append({"shape_id": shape_id, "reason": "missing_output_object"})
                continue
            if _shape_text_chunks([source_shape]) != _shape_text_chunks([output_shape]):
                changed_objects.append({"shape_id": shape_id, "reason": "text_changed"})
            if source_shape.element.tag.endswith("}pic"):
                try:
                    if hashlib.sha256(source_shape.image.blob).digest() != hashlib.sha256(output_shape.image.blob).digest():
                        changed_objects.append({"shape_id": shape_id, "reason": "image_changed"})
                except Exception as exc:
                    changed_objects.append({"shape_id": shape_id, "reason": f"image_comparison_unavailable: {exc}"})
        # Added footer/page-number objects are allowed; every original content
        # object must retain its stable shape ID, text and image payload.
        text_preserved = not changed_objects
        notes_preserved = source_notes == output_notes
        comparison = {
            "compared": True,
            "source_slide": index + 1,
            "text_preserved": text_preserved,
            "notes_preserved": notes_preserved,
            "source_text_characters": len(source_text),
            "output_text_characters": len(output_text),
            "source_notes_characters": len(source_notes),
            "output_notes_characters": len(output_notes),
            "source_text_sha256": _text_digest(source_text),
            "output_text_sha256": _text_digest(output_text),
            "source_notes_sha256": _text_digest(source_notes),
            "output_notes_sha256": _text_digest(output_notes),
            "original_object_count": len(source_objects),
            "changed_or_missing_objects": changed_objects,
            "additional_output_objects_allowed": ["footer", "slide_number"],
        }
        page["source_comparison"] = comparison
        page["text_preserved"] = text_preserved
        page["notes_preserved"] = notes_preserved

        if not text_preserved:
            issue = _issue(
                "slide_text_not_preserved",
                "Output slide text differs from its corresponding source slide.",
                slide=index + 1,
            )
            page["errors"].append(issue)
            report["errors"].append(issue)
        if not notes_preserved:
            issue = _issue(
                "speaker_notes_not_preserved",
                "Output speaker notes differ from their corresponding source slide.",
                slide=index + 1,
            )
            page["errors"].append(issue)
            report["errors"].append(issue)


def validate_presentation(
    pptx_path: Path, output_json: Path, expected_source: Path | None = None
) -> dict:
    """Validate a PPTX and write a detailed JSON report.

    Validation problems are reported in the returned dictionary.  The input is
    never modified.  Source comparison is positional only for slides that exist
    in both presentations.
    """
    pptx_path = Path(pptx_path)
    output_json = Path(output_json)
    expected_source = Path(expected_source) if expected_source is not None else None
    report: dict[str, Any] = {
        "status": "failed",
        "valid": False,
        "pptx": _file_record(pptx_path),
        "expected_source": _file_record(expected_source) if expected_source else None,
        "errors": [],
        "warnings": [],
        "checks": {
            "zip_integrity": {"status": "pending"},
            "relationships": {"status": "pending"},
            "python_pptx_reopen": {"status": "pending"},
            "slide_layout_master_chains": {"status": "pending"},
        },
        "slide_count": 0,
        "source_slide_count": None,
        "source_count_match": None,
        "per_page": [],
    }

    try:
        slide_parts, relationships_by_source = _read_package(pptx_path, report)

        presentation = None
        try:
            presentation = Presentation(str(pptx_path))
            report["checks"]["python_pptx_reopen"] = {"status": "passed"}
        except Exception as exc:
            report["checks"]["python_pptx_reopen"] = {
                "status": "failed",
                "message": str(exc),
            }
            report["errors"].append(
                _issue(
                    "python_pptx_reopen_failed",
                    "python-pptx could not reopen the output presentation.",
                    message=str(exc),
                )
            )

        pptx_count = len(presentation.slides) if presentation is not None else 0
        report["slide_count"] = pptx_count
        if presentation is not None and len(slide_parts) != pptx_count:
            report["warnings"].append(
                _issue(
                    "package_python_pptx_slide_count_mismatch",
                    "The package slide order and python-pptx slide count differ.",
                    package_slide_count=len(slide_parts),
                    python_pptx_slide_count=pptx_count,
                )
            )

        page_count = max(pptx_count, len(slide_parts))
        for index in range(page_count):
            report["per_page"].append(
                {
                    "slide": index + 1,
                    "slide_part": slide_parts[index] if index < len(slide_parts) else None,
                    "layout_part": None,
                    "master_part": None,
                    "chain_valid": False,
                    "errors": [],
                    "warnings": [],
                    "out_of_slide_shapes": [],
                    "cropped_pictures": [],
                    "text_preserved": None,
                    "notes_preserved": None,
                    "source_comparison": {
                        "compared": False,
                        "reason": "not_requested" if expected_source is None else "not_run",
                    },
                }
            )

        chain_failures = 0
        for index, page in enumerate(report["per_page"]):
            slide_part = page["slide_part"]
            if not slide_part:
                chain_failures += 1
                issue = _issue(
                    "missing_slide_part",
                    "No package slide part corresponds to this python-pptx slide.",
                    slide=index + 1,
                )
                page["errors"].append(issue)
                report["errors"].append(issue)
                continue

            slide_relationships = relationships_by_source.get(slide_part, [])
            layout_links = [
                item for item in slide_relationships if item["type"].endswith("/slideLayout")
            ]
            layout_part = layout_links[0]["resolved_target"] if len(layout_links) == 1 else None
            page["layout_part"] = layout_part
            if layout_part:
                master_links = [
                    item
                    for item in relationships_by_source.get(layout_part, [])
                    if item["type"].endswith("/slideMaster")
                ]
                master_part = (
                    master_links[0]["resolved_target"] if len(master_links) == 1 else None
                )
                page["master_part"] = master_part
            else:
                master_part = None

            page["chain_valid"] = bool(layout_part and master_part)
            if not page["chain_valid"]:
                chain_failures += 1
                issue = _issue(
                    "invalid_slide_layout_master_chain",
                    "The slide must resolve to exactly one layout and that layout to one master.",
                    slide=index + 1,
                    slide_part=slide_part,
                    layout_part=layout_part,
                    master_part=master_part,
                )
                page["errors"].append(issue)
                report["errors"].append(issue)

        report["checks"]["slide_layout_master_chains"] = {
            "status": "passed" if chain_failures == 0 else "failed",
            "slides_checked": page_count,
            "failures": chain_failures,
        }

        if presentation is not None:
            slide_width = int(presentation.slide_width)
            slide_height = int(presentation.slide_height)
            report["slide_size_emu"] = {"width": slide_width, "height": slide_height}
            for index, slide in enumerate(presentation.slides):
                page = report["per_page"][index]
                shape_result = _inspect_slide_shapes(slide, slide_width, slide_height)
                page.update(shape_result)
                if shape_result["out_of_slide_shapes"]:
                    page["warnings"].append(
                        _issue(
                            "out_of_slide_shapes",
                            "One or more shapes extend beyond the slide bounds.",
                            count=len(shape_result["out_of_slide_shapes"]),
                        )
                    )
                if shape_result["cropped_pictures"]:
                    page["warnings"].append(
                        _issue(
                            "nonzero_picture_crop",
                            "One or more pictures have nonzero crop values.",
                            count=len(shape_result["cropped_pictures"]),
                        )
                    )
                for warning in shape_result["geometry_warnings"]:
                    page["warnings"].append(
                        _issue("shape_geometry_unreadable", "Shape geometry could not be read.", **warning)
                    )

            if expected_source is not None:
                _record_source_comparison(report, presentation, expected_source)

        report["valid"] = not report["errors"]
        report["status"] = "passed" if report["valid"] else "failed"
    except Exception as exc:
        # Keep the report useful even if an unusual package triggers an unexpected
        # parser/python-pptx exception.
        report["errors"].append(
            _issue("validation_exception", "Validation could not be completed.", message=str(exc))
        )
        report["valid"] = False
        report["status"] = "failed"

    _write_json(output_json, report)
    return report


def _which_any(names: list[str], common_paths: list[str]) -> str | None:
    for name in names:
        located = shutil.which(name)
        if located:
            return str(Path(located).resolve())
    for candidate in common_paths:
        path = Path(candidate).expanduser()
        if path.is_file():
            return str(path.resolve())
    return None


def _discover_render_tools() -> dict[str, str | None]:
    program_files = os.environ.get("ProgramFiles", r"C:\Program Files")
    program_files_x86 = os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)")
    soffice_paths = [
        str(Path(program_files) / "LibreOffice" / "program" / "soffice.exe"),
        str(Path(program_files_x86) / "LibreOffice" / "program" / "soffice.exe"),
        "/usr/bin/soffice",
        "/usr/bin/libreoffice",
        "/usr/local/bin/soffice",
        "/usr/local/bin/libreoffice",
        "/opt/libreoffice/program/soffice",
        "/opt/homebrew/bin/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    ]
    poppler_paths = [
        "/usr/bin",
        "/usr/local/bin",
        "/opt/homebrew/bin",
        str(Path(program_files) / "poppler" / "Library" / "bin"),
        str(Path(program_files) / "Poppler" / "Library" / "bin"),
        str(Path(program_files_x86) / "poppler" / "Library" / "bin"),
    ]
    executable_suffix = ".exe" if os.name == "nt" else ""
    pdftoppm_paths = [
        str(Path(directory) / f"pdftoppm{executable_suffix}") for directory in poppler_paths
    ]
    pdftotext_paths = [
        str(Path(directory) / f"pdftotext{executable_suffix}") for directory in poppler_paths
    ]
    return {
        "soffice": _which_any(["soffice", "libreoffice"], soffice_paths),
        "powerpoint": _which_any([], [str(Path(program_files) / "Microsoft Office" / "root" / "Office16" / "POWERPNT.EXE"), str(Path(program_files_x86) / "Microsoft Office" / "root" / "Office16" / "POWERPNT.EXE")]) if os.name == "nt" else None,
        "powershell": _which_any(["pwsh", "powershell"], []) if os.name == "nt" else None,
        "pdftoppm": _which_any(["pdftoppm"], pdftoppm_paths),
        "pdftotext": _which_any(["pdftotext"], pdftotext_paths),
    }


def _new_render_reports(
    pptx_path: Path, output_dir: Path, work_dir: Path, dpi: int
) -> tuple[dict[str, Any], dict[str, Any]]:
    slide_count: int | None = None
    count_error: str | None = None
    try:
        slide_count = len(Presentation(str(pptx_path)).slides)
    except Exception as exc:
        count_error = str(exc)

    report: dict[str, Any] = {
        "status": "pending",
        "pptx": _file_record(pptx_path),
        "output_dir": str(output_dir),
        "work_dir": str(work_dir),
        "dpi": dpi,
        "pptx_slide_count": slide_count,
        "pdf_page_count": None,
        "rendered_page_count": 0,
        "page_count_match": None,
        "tools": {},
        "commands": {},
        "errors": [],
        "warnings": [],
        "edge_overflow_tolerance_points": _EDGE_TOLERANCE_POINTS,
        "outputs": {},
        "per_page": [],
    }
    if count_error:
        report["errors"].append(
            _issue(
                "pptx_slide_count_failed",
                "The PPTX slide count could not be determined.",
                message=count_error,
            )
        )
    review: dict[str, Any] = {
        "status": "pending",
        "visual_review_required": True,
        "visual_approval": None,
        "pages": [],
    }
    return report, review


def _finalize_render_reports(
    output_dir: Path,
    report: dict[str, Any],
    review: dict[str, Any],
    pdf_path: Path,
    contact_sheet_path: Path,
    bbox_path: Path,
    preview_paths: list[Path],
) -> None:
    report["outputs"] = {
        "pdf": _file_record(pdf_path),
        "contact_sheet": _file_record(contact_sheet_path),
        "bbox_xhtml": _file_record(bbox_path),
        "previews": [_file_record(path) for path in preview_paths],
    }
    for page in report.get("per_page", []):
        preview = page.get("preview_path")
        if preview:
            page["preview"] = _file_record(Path(preview))
    _write_json(output_dir / "render_report.json", report)
    _write_json(output_dir / "render_review.json", review)


def _run_command(
    argv: list[str], timeout: int = _COMMAND_TIMEOUT_SECONDS
) -> dict[str, Any]:
    try:
        completed = subprocess.run(
            argv,
            shell=False,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=timeout,
            check=False,
        )
        return {
            "argv": argv,
            "returncode": completed.returncode,
            "stdout": completed.stdout[-8000:],
            "stderr": completed.stderr[-8000:],
            "timed_out": False,
        }
    except subprocess.TimeoutExpired as exc:
        stdout = exc.stdout.decode("utf-8", "replace") if isinstance(exc.stdout, bytes) else exc.stdout
        stderr = exc.stderr.decode("utf-8", "replace") if isinstance(exc.stderr, bytes) else exc.stderr
        return {
            "argv": argv,
            "returncode": None,
            "stdout": (stdout or "")[-8000:],
            "stderr": (stderr or "")[-8000:],
            "timed_out": True,
            "timeout_seconds": timeout,
        }
    except OSError as exc:
        return {
            "argv": argv,
            "returncode": None,
            "stdout": "",
            "stderr": str(exc),
            "timed_out": False,
            "launch_error": True,
        }


def _collect_previews(preview_dir: Path) -> list[Path]:
    numbered: dict[int, Path] = {}
    for path in preview_dir.glob("slide-*.png"):
        match = re.fullmatch(r"slide-(\d+)\.png", path.name)
        if not match or not path.is_file():
            continue
        number = int(match.group(1))
        canonical = preview_dir / f"slide-{number}.png"
        if path != canonical:
            if canonical.exists():
                canonical.unlink()
            path.replace(canonical)
        # If a tool unexpectedly produced duplicate numbering, retain the file
        # at the canonical path rather than silently counting it twice.
        numbered[number] = canonical
    return [numbered[number] for number in sorted(numbered)]


def _make_contact_sheet(preview_paths: list[Path], destination: Path) -> None:
    if not preview_paths:
        raise ValueError("No rendered pages are available for a contact sheet.")

    columns = min(3, len(preview_paths))
    cell_width = 360
    cell_height = 300
    margin = 16
    label_height = 26
    rows = (len(preview_paths) + columns - 1) // columns
    sheet = Image.new(
        "RGB",
        (
            margin + columns * (cell_width + margin),
            margin + rows * (cell_height + margin),
        ),
        "white",
    )
    draw = ImageDraw.Draw(sheet)
    font = ImageFont.load_default()

    for index, preview_path in enumerate(preview_paths):
        row, column = divmod(index, columns)
        cell_x = margin + column * (cell_width + margin)
        cell_y = margin + row * (cell_height + margin)
        with Image.open(preview_path) as source:
            image = source.convert("RGB")
            image.thumbnail((cell_width, cell_height - label_height), Image.Resampling.LANCZOS)
            image_x = cell_x + (cell_width - image.width) // 2
            image_y = cell_y + label_height + (cell_height - label_height - image.height) // 2
            sheet.paste(image, (image_x, image_y))
        draw.text((cell_x + 4, cell_y + 5), f"Slide {index + 1}", fill="black", font=font)
        draw.rectangle(
            (cell_x, cell_y, cell_x + cell_width, cell_y + cell_height),
            outline="#b0b0b0",
            width=1,
        )

    destination.parent.mkdir(parents=True, exist_ok=True)
    sheet.save(destination, format="PNG")


def _float_attribute(element: ET.Element, name: str) -> float:
    return float(element.attrib[name])


def _parse_bbox_xhtml(bbox_path: Path) -> tuple[list[dict[str, Any]], int]:
    """Return per-page edge/overflow word boxes and the PDF page count."""
    root = ET.parse(bbox_path).getroot()
    pages = [element for element in root.iter() if _local_name(element.tag) == "page"]
    results: list[dict[str, Any]] = []

    for page_number, page in enumerate(pages, start=1):
        try:
            page_width = _float_attribute(page, "width")
            page_height = _float_attribute(page, "height")
        except (KeyError, TypeError, ValueError) as exc:
            results.append(
                {
                    "page": page_number,
                    "parse_error": f"Invalid page dimensions: {exc}",
                    "edge_overflows": [],
                }
            )
            continue

        flagged: list[dict[str, Any]] = []
        for word in (element for element in page.iter() if _local_name(element.tag) == "word"):
            try:
                x_min = _float_attribute(word, "xMin")
                y_min = _float_attribute(word, "yMin")
                x_max = _float_attribute(word, "xMax")
                y_max = _float_attribute(word, "yMax")
            except (KeyError, TypeError, ValueError):
                continue
            reasons: list[str] = []
            if x_min <= _EDGE_TOLERANCE_POINTS:
                reasons.append("left_page_edge")
            if y_min <= _EDGE_TOLERANCE_POINTS:
                reasons.append("top_page_edge")
            if x_max >= page_width - _EDGE_TOLERANCE_POINTS:
                reasons.append("right_page_edge")
            if y_max >= page_height - _EDGE_TOLERANCE_POINTS:
                reasons.append("bottom_page_edge")
            if not reasons:
                continue
            beyond_page = x_min < 0 or y_min < 0 or x_max > page_width or y_max > page_height
            flagged.append(
                {
                    "word": "".join(word.itertext()),
                    "box_points": {
                        "xMin": x_min,
                        "yMin": y_min,
                        "xMax": x_max,
                        "yMax": y_max,
                    },
                    "page_size_points": {"width": page_width, "height": page_height},
                    "reasons": reasons,
                    "beyond_page": beyond_page,
                }
            )
        results.append(
            {
                "page": page_number,
                "page_size_points": {"width": page_width, "height": page_height},
                "edge_overflows": flagged,
            }
        )
    return results, len(pages)


def render_deck(
    pptx_path: Path, output_dir: Path, work_dir: Path, dpi: int = 120
) -> dict:
    """Render a PPTX to PDF/PNG and emit machine-readable review reports.

    Missing executables and process failures produce reports and a structured
    return value rather than an exception.  No visual approval is inferred.
    """
    pptx_path = Path(pptx_path)
    output_dir = Path(output_dir)
    work_dir = Path(work_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    work_dir.mkdir(parents=True, exist_ok=True)
    pdf_path = output_dir / "adapted.pdf"
    preview_dir = output_dir / "preview"
    contact_sheet_path = output_dir / "contact-sheet.png"
    bbox_path = work_dir / "adapted_bbox.xhtml"
    preview_paths: list[Path] = []

    try:
        dpi = int(dpi)
    except (TypeError, ValueError):
        dpi = 0
    report, review = _new_render_reports(pptx_path, output_dir, work_dir, dpi)

    if dpi <= 0:
        report["status"] = "failed"
        report["errors"].append(_issue("invalid_dpi", "dpi must be a positive integer.", dpi=dpi))
        _finalize_render_reports(
            output_dir, report, review, pdf_path, contact_sheet_path, bbox_path, preview_paths
        )
        return report

    tools = _discover_render_tools()
    report["tools"] = tools
    missing_tools = [name for name in ("pdftoppm", "pdftotext") if not tools.get(name)]
    powerpoint_helper = Path(__file__).resolve().with_name("export_powerpoint.ps1")
    can_use_powerpoint = bool(tools.get("powerpoint") and tools.get("powershell") and powerpoint_helper.is_file())
    if not tools.get("soffice") and not can_use_powerpoint:
        missing_tools.append("soffice_or_powerpoint")
    if missing_tools:
        report["status"] = "skipped"
        report["skip_reason"] = "missing_render_tools"
        report["missing_tools"] = missing_tools
        review["status"] = "pending"
        review["reason"] = "rendering_skipped_missing_tools"
        _finalize_render_reports(
            output_dir, report, review, pdf_path, contact_sheet_path, bbox_path, preview_paths
        )
        return report

    try:
        preview_dir.mkdir(parents=True, exist_ok=True)
        # Avoid treating stale raster files as pages from this invocation.
        for stale in preview_dir.glob("slide-*.png"):
            if stale.is_file() and re.fullmatch(r"slide-\d+\.png", stale.name):
                stale.unlink()

        profile_dir = work_dir / "libreoffice_profile"
        profile_dir.mkdir(parents=True, exist_ok=True)
        conversion_input = work_dir / "adapted.pptx"
        if pptx_path.resolve() != conversion_input.resolve():
            shutil.copyfile(pptx_path, conversion_input)

        if pdf_path.exists():
            pdf_path.unlink()
        conversion = None
        if can_use_powerpoint:
            convert_argv = [
                str(tools["powershell"]),
                "-NoProfile",
                "-NonInteractive",
                "-ExecutionPolicy", "Bypass",
                "-File", str(powerpoint_helper),
                "-InputPptx", str(conversion_input.resolve()),
                "-OutputPdf", str(pdf_path.resolve()),
            ]
            conversion = _run_command(convert_argv)
            report["commands"]["powerpoint"] = conversion
            report["render_engine"] = "Microsoft PowerPoint (read-only, macros disabled)"
        if (conversion is None or conversion["timed_out"] or conversion["returncode"] != 0 or not pdf_path.is_file()) and tools.get("soffice"):
            convert_argv = [
                str(tools["soffice"]),
                "--headless",
                "--nologo",
                "--nodefault",
                "--nolockcheck",
                "--norestore",
                f"-env:UserInstallation={profile_dir.resolve().as_uri()}",
                "--convert-to",
                "pdf:impress_pdf_Export",
                "--outdir",
                str(output_dir.resolve()),
                str(conversion_input.resolve()),
            ]
            conversion = _run_command(convert_argv)
            report["commands"]["libreoffice"] = conversion
            report["render_engine"] = "LibreOffice Impress"
        if conversion is None or conversion["timed_out"] or conversion["returncode"] != 0 or not pdf_path.is_file():
            report["status"] = "failed"
            report["errors"].append(
                _issue(
                    "pdf_export_failed",
                    "Neither the available native PowerPoint helper nor LibreOffice produced output_dir/adapted.pdf successfully.",
                    timed_out=conversion["timed_out"] if conversion else None,
                    returncode=conversion["returncode"] if conversion else None,
                )
            )
            _finalize_render_reports(
                output_dir, report, review, pdf_path, contact_sheet_path, bbox_path, preview_paths
            )
            return report

        pdftoppm_argv = [
            str(tools["pdftoppm"]),
            "-png",
            "-r",
            str(dpi),
            str(pdf_path.resolve()),
            str((preview_dir / "slide").resolve()),
        ]
        rasterization = _run_command(pdftoppm_argv)
        report["commands"]["pdftoppm"] = rasterization
        if rasterization["timed_out"] or rasterization["returncode"] != 0:
            report["errors"].append(
                _issue(
                    "rasterization_failed",
                    "pdftoppm did not complete successfully.",
                    timed_out=rasterization["timed_out"],
                    returncode=rasterization["returncode"],
                )
            )
        preview_paths = _collect_previews(preview_dir)
        report["rendered_page_count"] = len(preview_paths)

        pdftotext_argv = [
            str(tools["pdftotext"]),
            "-bbox-layout",
            str(pdf_path.resolve()),
            str(bbox_path.resolve()),
        ]
        text_extraction = _run_command(pdftotext_argv)
        report["commands"]["pdftotext"] = text_extraction
        bbox_pages: list[dict[str, Any]] = []
        if text_extraction["timed_out"] or text_extraction["returncode"] != 0:
            report["errors"].append(
                _issue(
                    "bbox_extraction_failed",
                    "pdftotext -bbox-layout did not complete successfully.",
                    timed_out=text_extraction["timed_out"],
                    returncode=text_extraction["returncode"],
                )
            )
        else:
            try:
                bbox_pages, pdf_page_count = _parse_bbox_xhtml(bbox_path)
                report["pdf_page_count"] = pdf_page_count
            except (ET.ParseError, OSError, ValueError) as exc:
                report["errors"].append(
                    _issue(
                        "bbox_parse_failed",
                        "The pdftotext XHTML word boxes could not be parsed.",
                        message=str(exc),
                    )
                )

        if report["pdf_page_count"] is None:
            # The raster count is a fallback only; the report records that the
            # independent bbox page count was unavailable.
            report["warnings"].append(
                _issue(
                    "pdf_page_count_fallback",
                    "PDF page count is based on rendered PNGs because bbox parsing was unavailable.",
                )
            )
            report["pdf_page_count"] = len(preview_paths)

        expected_count = report["pptx_slide_count"]
        actual_count = report["pdf_page_count"]
        if expected_count is not None:
            report["page_count_match"] = actual_count == expected_count
            if actual_count != expected_count:
                report["errors"].append(
                    _issue(
                        "page_count_mismatch",
                        "The PDF page count does not equal the PPTX slide count.",
                        pptx_slide_count=expected_count,
                        pdf_page_count=actual_count,
                    )
                )
        if len(preview_paths) != actual_count:
            report["errors"].append(
                _issue(
                    "rendered_page_count_mismatch",
                    "The number of preview PNGs differs from the reported PDF page count.",
                    pdf_page_count=actual_count,
                    rendered_page_count=len(preview_paths),
                )
            )

        if preview_paths:
            try:
                _make_contact_sheet(preview_paths, contact_sheet_path)
            except (OSError, ValueError) as exc:
                report["errors"].append(
                    _issue(
                        "contact_sheet_failed",
                        "The PNG contact sheet could not be created.",
                        message=str(exc),
                    )
                )
        else:
            report["errors"].append(
                _issue("no_rendered_pages", "No slide preview PNGs were produced.")
            )

        page_total = max(
            actual_count,
            len(preview_paths),
            expected_count if expected_count is not None else 0,
        )
        for index in range(page_total):
            bbox = bbox_pages[index] if index < len(bbox_pages) else None
            preview_path = preview_paths[index] if index < len(preview_paths) else None
            edge_overflows = bbox["edge_overflows"] if bbox else []
            page: dict[str, Any] = {
                "slide": index + 1,
                "status": "rendered" if preview_path else "missing",
                "preview_path": str(preview_path) if preview_path else None,
                "preview": _file_record(preview_path) if preview_path else None,
                "page_edge_overflows": edge_overflows,
            }
            if bbox and bbox.get("parse_error"):
                page["bbox_parse_error"] = bbox["parse_error"]
            report["per_page"].append(page)
            if edge_overflows:
                report["warnings"].append(
                    _issue(
                        "page_edge_text",
                        "One or more PDF word boxes touch or extend beyond a page edge.",
                        page=index + 1,
                        count=len(edge_overflows),
                        beyond_page_count=sum(
                            1 for item in edge_overflows if item.get("beyond_page")
                        ),
                    )
                )
            if preview_path:
                review["pages"].append(
                    {
                        "page": index + 1,
                        "status": "pending_visual_review",
                        "preview": _file_record(preview_path),
                        "page_edge_overflow_count": len(edge_overflows),
                    }
                )

        report["status"] = "failed" if report["errors"] else "rendered"
        review["status"] = "pending"
        review["rendered_page_count"] = len(review["pages"])
    except Exception as exc:
        report["status"] = "failed"
        report["errors"].append(
            _issue("render_exception", "Rendering could not be completed.", message=str(exc))
        )
        review["status"] = "pending"

    _finalize_render_reports(
        output_dir, report, review, pdf_path, contact_sheet_path, bbox_path, preview_paths
    )
    return report
