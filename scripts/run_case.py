#!/usr/bin/env python3
"""Installed runtime entry point for academic PPT template adaptation."""
from __future__ import annotations

import argparse
import copy
import importlib.metadata
import os
import shutil
import sys
import traceback
from pathlib import Path
from typing import Any

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from common import (  # noqa: E402
    base_result,
    case_value,
    discover_presentations,
    file_record,
    inventory,
    read_json,
    target_page_count,
    utc_now,
    write_json,
)
from render_validate import render_deck, validate_presentation  # noqa: E402
from template_ops import (  # noqa: E402
    adapt_presentation,
    apply_slide_plan,
    assign_layouts,
    merge_template,
    snapshot,
    template_inventory,
)


def dependency_versions() -> dict[str, str]:
    versions = {"python": sys.version.split()[0]}
    for package in ["python-pptx", "Pillow", "lxml", "fonttools"]:
        try:
            versions[package] = importlib.metadata.version(package)
        except importlib.metadata.PackageNotFoundError:
            versions[package] = "not_installed"
    return versions


def artifact_entries(output: Path) -> list[dict[str, Any]]:
    wanted = [
        output / "adapted.pptx",
        output / "adapted.pdf",
        output / "slide_evidence.json",
        output / "template_inventory.json",
        output / "versions.json",
        output / "validation.json",
        output / "render_report.json",
        output / "render_review.json",
        output / "contact-sheet.png",
    ]
    wanted.extend(sorted((output / "preview").glob("slide-*.png")) if (output / "preview").is_dir() else [])
    return [file_record(path, output, "deliverable") for path in wanted if path.is_file()]


def write_result(output: Path, result: dict[str, Any]) -> None:
    result["files"] = artifact_entries(output)
    result["updated_at"] = utc_now()
    write_json(output / "result.json", result)


def failure_result(output: Path, case: dict[str, Any], stage: str, exc: Exception) -> None:
    output.mkdir(parents=True, exist_ok=True)
    result = base_result(case, "failed")
    result["error"] = {"stage": stage, "type": type(exc).__name__, "message": str(exc)}
    result["limitations"].append("Execution stopped at the reported stage; no ungenerated preview or adaptation is claimed.")
    write_result(output, result)


def prepare_case(case: dict[str, Any], input_dir: Path, work: Path) -> tuple[Path, Path, dict[str, Any], dict[str, Any]]:
    if not isinstance(case, dict):
        raise ValueError("case.json must contain a JSON object")
    if case.get("case_id") in (None, ""):
        raise ValueError("case_id is required")
    source, template, discovery = discover_presentations(case, input_dir)
    original = snapshot(source)
    working_source = work / "source_working.pptx"
    shutil.copy2(source, working_source)
    plan_changes = apply_slide_plan(working_source, case)
    merged = work / "template_merged.pptx"
    merge_info = merge_template(working_source, template, merged)
    active = merged if merge_info["merged"] else working_source
    assignments = assign_layouts(active, case, merge_info["layout_parts"])
    provenance = {
        "discovery": discovery,
        "slide_plan": plan_changes,
        "template_merge": merge_info,
        "layout_assignments": assignments,
    }
    return source, active, original, provenance


def run(args: argparse.Namespace) -> int:
    input_dir = args.input_dir.resolve()
    work = args.work_dir.resolve()
    output = args.output_dir.resolve()
    work.mkdir(parents=True, exist_ok=True)
    output.mkdir(parents=True, exist_ok=True)
    case_path = input_dir / "case.json"
    try:
        case = read_json(case_path)
        if not isinstance(case, dict):
            raise ValueError("case.json must contain a JSON object")
    except Exception as exc:
        failure_result(output, {"case_id": None, "output_contract": None}, "read_case", exc)
        return 2

    result = base_result(case, "running")
    result["runtime"] = {
        "input_dir": str(input_dir),
        "work_dir": str(work),
        "output_dir": str(output),
        "skill_root": str(SCRIPT_DIR.parent),
        "dependencies": dependency_versions(),
    }
    # A contract-preserving result exists before expensive processing.
    write_result(output, result)
    stage = "prepare"
    try:
        task_path = input_dir / "task.md"
        task_text = task_path.read_text(encoding="utf-8-sig") if task_path.is_file() else ""
        (work / "task.md").write_text(task_text, encoding="utf-8")
        source, active, original, provenance = prepare_case(case, input_dir, work)
        template_path = Path(provenance["discovery"]["template"])
        write_json(output / "template_inventory.json", template_inventory(template_path))
        result["sources"] = [file_record(path, input_dir, "input") for path in [source, template_path]]
        result["sources"].extend([record for record in inventory(input_dir) if record["path"] not in {"case.json", "task.md"} and Path(input_dir / record["path"]).resolve() not in {source, Path(provenance["discovery"]["template"])}])
        result["input_task"] = {"path": "task.md", "read": bool(task_text), "characters": len(task_text)}
        result["changes"].append({"type": "template_and_layout", **provenance})

        stage = "adapt"
        adaptation = adapt_presentation(active, provenance["layout_assignments"], case, original)
        first_version = output / "adapted.pptx"
        shutil.copy2(active, first_version)
        write_json(output / "slide_evidence.json", {
            "case_id": case.get("case_id"),
            "audience": case_value(case, {"audience", "target_audience"}),
            "duration_minutes": case_value(case, {"duration_minutes", "duration", "minutes"}),
            "target_pages": target_page_count(case),
            "source_snapshot": original,
            "output_slides": adaptation["slides"],
            "font_events": adaptation["font_events"],
            "page_deviation": adaptation["page_deviation"],
        })
        result["changes"].append({"type": "object_mapping_and_formatting", "slides": adaptation["slides"]})
        if adaptation["font_events"]:
            result["limitations"].append({"type": "font_fallback", "events": adaptation["font_events"]})
        if adaptation["page_deviation"]:
            result["limitations"].append({"type": "page_count", **adaptation["page_deviation"]})
            result["human_confirmation"].append("Resolve target page count explicitly; no source content was deleted or invented.")
        write_result(output, result)

        stage = "validate"
        plan_changes = provenance.get("slide_plan") or []
        reordered = bool(plan_changes) and (len(plan_changes) != len(original["slides"]) or any(item["output_slide"] != item["source_slide"] for item in plan_changes))
        validation = validate_presentation(first_version, output / "validation.json", source if not reordered else None)
        result["validation"] = {
            "status": validation["status"],
            "valid": validation["valid"],
            "slide_count": validation["slide_count"],
            "errors": validation["errors"],
            "warnings": validation["warnings"],
            "checks": validation["checks"],
        }
        write_result(output, result)

        stage = "render"
        render = render_deck(first_version, output, work / "render", dpi=args.dpi)
        result["render"] = {
            "status": render["status"],
            "tools": render.get("tools", {}),
            "pptx_slide_count": render.get("pptx_slide_count"),
            "pdf_page_count": render.get("pdf_page_count"),
            "rendered_page_count": render.get("rendered_page_count"),
            "errors": render.get("errors", []),
            "warnings": render.get("warnings", []),
        }
        if render["status"] != "rendered":
            result["limitations"].append({"type": "real_preview", "status": render["status"], "detail": "PDF/PNG preview was not completed; inspect the recorded tools and errors."})
            result["human_confirmation"].append("Open adapted.pptx in the target PowerPoint environment and review every slide.")
        else:
            result["human_confirmation"].append("Review every rendered PNG; automated bbox checks do not establish axis/legend completeness or PowerPoint parity.")

        stage = "finalize"
        versions = {
            "schema": "1.0",
            "case_id": case.get("case_id"),
            "created_at": utc_now(),
            "versions": [{"version": "v1", "path": "adapted.pptx", "sha256": file_record(first_version)["sha256"], "changes": ["template relationship adaptation", "slot mapping", "theme typography", "picture contain", "footer/page field"]}],
            "dependencies": dependency_versions(),
            "source_sha256": file_record(source)["sha256"],
            "template_sha256": file_record(Path(provenance["discovery"]["template"]))["sha256"],
            "rollback": "Use the original source PPTX identified by source_sha256; all edits were made on a work copy.",
        }
        write_json(output / "versions.json", versions)
        blocking = bool(validation["errors"])
        unresolved_fonts = [event for event in adaptation["font_events"] if event.get("status") == "unverified_renderer_substitution"]
        incomplete = bool(adaptation["page_deviation"] or unresolved_fonts or render["status"] != "rendered")
        missing_slots = any(event.get("event") == "missing_slot" for slide in adaptation["slides"] for event in slide["events"])
        overflow_risks = any(event.get("event") == "overflow_risk" for slide in adaptation["slides"] for event in slide["events"])
        if missing_slots:
            result["limitations"].append({"type": "missing_slots", "detail": "One or more objects use editable fallback geometry; see slide_evidence.json."})
        if overflow_risks:
            result["limitations"].append({"type": "overflow_risk", "detail": "Estimated text overflow remains; full text is retained and visual review is required."})
            result["human_confirmation"].append("Resolve flagged text overflow in PowerPoint without deleting content.")
        result["status"] = "failed" if blocking else ("partial" if incomplete or missing_slots or overflow_risks else "completed")
        write_result(output, result)
        return 1 if blocking else 0
    except Exception as exc:
        (work / "failure.txt").write_text(traceback.format_exc(), encoding="utf-8")
        failure_result(output, case, stage, exc)
        return 2


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input-dir", type=Path, default=Path("/input"))
    parser.add_argument("--work-dir", type=Path, default=Path("/app/work"))
    parser.add_argument("--output-dir", type=Path, default=Path("/app/output"))
    parser.add_argument("--dpi", type=int, default=120)
    return parser


def main() -> int:
    args = build_parser().parse_args()
    return run(args)


if __name__ == "__main__":
    raise SystemExit(main())
