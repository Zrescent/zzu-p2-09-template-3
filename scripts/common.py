"""Shared, deterministic utilities for the academic PPT adapter."""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import subprocess
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Iterable


PPTX_SUFFIXES = {".pptx"}


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def sha256_text(text: str) -> str:
    return hashlib.sha256(text.encode("utf-8")).hexdigest()


def read_json(path: Path) -> Any:
    return json.loads(path.read_text(encoding="utf-8-sig"))


def write_json(path: Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(value, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def file_record(path: Path, base: Path | None = None, role: str = "material") -> dict[str, Any]:
    record = {
        "path": str(path.relative_to(base)) if base and path.is_relative_to(base) else str(path),
        "role": role,
        "bytes": path.stat().st_size,
        "sha256": sha256_file(path),
    }
    return record


def inventory(root: Path) -> list[dict[str, Any]]:
    records: list[dict[str, Any]] = []
    for path in sorted(p for p in root.rglob("*") if p.is_file()):
        records.append(file_record(path, root))
    return records


def walk_values(value: Any, path: str = "") -> Iterable[tuple[str, Any]]:
    if isinstance(value, dict):
        for key, child in value.items():
            child_path = f"{path}.{key}" if path else str(key)
            yield child_path, child
            yield from walk_values(child, child_path)
    elif isinstance(value, list):
        for index, child in enumerate(value):
            child_path = f"{path}[{index}]"
            yield child_path, child
            yield from walk_values(child, child_path)


def resolve_candidate(raw: str, input_dir: Path) -> Path | None:
    if not raw or raw.startswith(("http://", "https://")):
        return None
    normalized = raw.replace("\\", "/").lstrip("/")
    candidates = [Path(raw), input_dir / normalized]
    if normalized.startswith("input/"):
        candidates.append(input_dir.parent / normalized)
    for candidate in candidates:
        try:
            resolved = candidate.resolve()
        except OSError:
            continue
        if resolved.is_file() and resolved.suffix.lower() == ".pptx" and not resolved.name.startswith("~$"):
            return resolved
    return None


def discover_presentations(case: dict[str, Any], input_dir: Path) -> tuple[Path, Path, dict[str, Any]]:
    """Return source, template and auditable discovery details.

    Explicit case paths take precedence. A single actual PPTX is both source and template.
    Ambiguous multi-deck inputs fail instead of selecting by arbitrary sort order.
    """
    explicit: list[tuple[str, Path]] = []
    for key_path, value in walk_values(case):
        if not isinstance(value, str) or ".pptx" not in value.lower():
            continue
        resolved = resolve_candidate(value, input_dir)
        if resolved is not None:
            explicit.append((key_path.lower(), resolved))
    source_candidates = [(k, p) for k, p in explicit if re.search(r"source|draft|original|deck(?!.*template)", k)]
    template_candidates = [(k, p) for k, p in explicit if re.search(r"template|master", k)]
    if len({p for _, p in source_candidates}) > 1 or len({p for _, p in template_candidates}) > 1:
        raise ValueError("input_ambiguous: multiple explicit source or template PPTX candidates")
    disk = [p.resolve() for p in input_dir.rglob("*.pptx") if p.is_file() and not p.name.startswith("~$")]
    all_candidates = list(dict.fromkeys([p for _, p in explicit] + disk))
    source = source_candidates[0][1] if source_candidates else None
    template = template_candidates[0][1] if template_candidates else None
    if source is None and template is not None:
        remaining = [p for p in all_candidates if p != template]
        if len(remaining) == 1:
            source = remaining[0]
    if template is None and source is not None:
        remaining = [p for p in all_candidates if p != source]
        if len(remaining) == 1:
            template = remaining[0]
        elif not remaining:
            template = source
    if source is None:
        named = [p for p in all_candidates if re.search(r"source|draft|original", p.stem, re.I)]
        if len(named) == 1:
            source = named[0]
    if template is None:
        named = [p for p in all_candidates if re.search(r"template|master", p.stem, re.I)]
        if len(named) == 1:
            template = named[0]
    if source is None and len(all_candidates) == 1:
        source = all_candidates[0]
    if template is None and source is not None and len(all_candidates) == 1:
        template = source
    details = {
        "explicit": [{"key": k, "path": str(p)} for k, p in explicit],
        "discovered": [str(p) for p in all_candidates],
        "source": str(source) if source else None,
        "template": str(template) if template else None,
    }
    if source is None or template is None:
        raise ValueError("input_ambiguous: provide one PPTX, or explicit source/template PPTX paths in case.json")
    if source == template and len(all_candidates) > 1 and not source_candidates:
        raise ValueError("input_ambiguous: source PPTX is unclear among multiple candidates")
    return source, template, details


def target_page_count(case: dict[str, Any]) -> int | None:
    for key_path, value in walk_values(case):
        key = key_path.rsplit(".", 1)[-1].lower()
        if key in {"target_pages", "slide_count", "page_count", "target_slide_count", "pages"}:
            if isinstance(value, int) and value > 0:
                return value
    return None


def case_value(case: dict[str, Any], names: set[str]) -> Any:
    for key_path, value in walk_values(case):
        if key_path.rsplit(".", 1)[-1].lower() in names:
            return value
    return None


def available_font_families() -> set[str]:
    """Return actual family names, using fontconfig or local font files."""
    families: set[str] = set()
    fc_list = shutil.which("fc-list")
    if fc_list:
        try:
            proc = subprocess.run([fc_list, ":", "family"], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=15, check=False)
            if proc.returncode == 0:
                for line in (proc.stdout or "").splitlines():
                    families.update(part.strip().lower() for part in line.split(",") if part.strip())
        except (OSError, subprocess.TimeoutExpired):
            pass
    if families:
        return families
    roots: list[Path] = []
    if os.name == "nt":
        windir = Path(os.environ.get("WINDIR", "C:/Windows"))
        roots.extend([windir / "Fonts", Path(os.environ.get("LOCALAPPDATA", "")) / "Microsoft/Windows/Fonts"])
    else:
        roots.extend([Path("/usr/share/fonts"), Path("/usr/local/share/fonts"), Path.home() / ".fonts"])
    try:
        from fontTools.ttLib import TTCollection, TTFont
        for root in roots:
            if not root.is_dir():
                continue
            for path in list(root.rglob("*.ttf")) + list(root.rglob("*.otf")) + list(root.rglob("*.ttc")):
                try:
                    fonts = TTCollection(str(path)).fonts if path.suffix.lower() == ".ttc" else [TTFont(str(path), lazy=True)]
                    for font in fonts:
                        for name in font["name"].names:
                            if name.nameID in {1, 16}:
                                families.add(name.toUnicode().strip().lower())
                        font.close()
                except Exception:
                    continue
    except ImportError:
        pass
    return families


def choose_fonts(theme: dict[str, str], available: set[str]) -> tuple[dict[str, str], list[dict[str, str]]]:
    """Keep available theme fonts; choose explicit fallbacks only when available."""
    latin_requested = theme.get("minor_latin") or theme.get("major_latin") or "Arial"
    title_requested = theme.get("major_latin") or latin_requested
    ea_requested = theme.get("minor_ea") or theme.get("major_ea") or ""
    latin_fallbacks = ["Arial", "Liberation Sans", "DejaVu Sans"]
    ea_fallbacks = ["Noto Sans CJK SC", "Microsoft YaHei", "SimHei", "PingFang SC", "WenQuanYi Zen Hei"]

    def resolve(requested: str, fallbacks: list[str]) -> tuple[str, str]:
        if requested and (not available or requested.lower() in available):
            return requested, "theme_or_requested"
        for candidate in fallbacks:
            if candidate.lower() in available:
                return candidate, "fallback_available_font"
        return requested or fallbacks[0], "unverified_renderer_substitution"

    latin, latin_status = resolve(latin_requested, latin_fallbacks)
    title, title_status = resolve(title_requested, latin_fallbacks)
    ea, ea_status = resolve(ea_requested, ea_fallbacks)
    selected = {"latin": latin, "title_latin": title, "ea": ea}
    events = []
    for role, requested, actual, status in [
        ("body_latin", latin_requested, latin, latin_status),
        ("title_latin", title_requested, title, title_status),
        ("east_asian", ea_requested, ea, ea_status),
    ]:
        if status != "theme_or_requested" or requested != actual:
            events.append({"role": role, "requested": requested, "selected": actual, "status": status})
    return selected, events


def base_result(case: dict[str, Any], status: str) -> dict[str, Any]:
    return {
        "case_id": case.get("case_id"),
        "output_contract": case.get("output_contract"),
        "status": status,
        "files": [],
        "sources": [],
        "limitations": [],
        "changes": [],
        "validation": {},
        "human_confirmation": [],
        "updated_at": utc_now(),
    }
