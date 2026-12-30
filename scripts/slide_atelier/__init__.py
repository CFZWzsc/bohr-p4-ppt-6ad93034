#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""SlideAtelier shared data models, OOXML constants, and pure-stdlib utilities."""
from __future__ import annotations

from dataclasses import asdict, dataclass, field
import hashlib
import json
from pathlib import Path
import re
from typing import Any

# OOXML PresentationML / DrawingML / Chart / Relationships namespaces
NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"

NS_MAP = {
    "p": NS_P,
    "a": NS_A,
    "r": NS_R,
    "rel": NS_REL,
    "ct": NS_CT,
    "c": NS_C,
}

# Standard 16:9 widescreen canvas (13.333 in x 7.5 in) in EMUs
WIDE_CX = 12192000
WIDE_CY = 6858000
EMU_PER_IN = 914400
EMU_PER_PT = 12700
MIN_FONT_PT = 13.0
RESULT_SOFT_CAP_BYTES = 18000
RESULT_HARD_CAP_BYTES = 21500
MAX_BULLETS_PER_SLIDE = 5
MAX_RECAP_BULLETS = 8
MAX_WORDS_PER_SLIDE = 150
MAX_SLIDE_AREA_OCCUPANCY = 0.72
MIN_WCAG_BODY_CONTRAST = 4.5
MIN_WCAG_LARGE_CONTRAST = 3.0

CANONICAL_ROLES = (
    "title_hook",
    "problem_gap",
    "method_arch",
    "quantitative_results",
    "ablation_tradeoffs",
    "limitations_scope",
    "conclusion_takeaways",
    "appendix_detail",
)

_HOST_PATH_RE = re.compile(
    r"(?:[A-Za-z]:\\[^\s\"'<>|]+|/(?:Users|home|tmp|var|private)/[^\s\"'<>|]+|_xneon_scratch[^\s\"'<>|]*)",
    re.IGNORECASE,
)

_ASCII_UNITS = (
    r"umol\s*g\^-1\s*h\^-1|μmol\s*g\^-1\s*h\^-1|umol/g/h|μmol/g/h|"
    r"mS\s*cm\^-1|mS/cm|mAh\s*g\^-1|mAh/g|Wh\s*kg\^-1|mW\s*cm\^-2|mg\s*cm\^-2|"
    r"wt%|at%|days|day|hrs|hr|min|bits|bit|"
    r"GeV|MeV|keV|meV|eV|GHz|MHz|kHz|Hz|GPa|MPa|kPa|Pa|"
    r"GW|MW|kW|mW|uW|μW|W|kV|mV|uV|μV|V|mA|uA|μA|A|mAh|"
    r"umol|μmol|mmol|mol|km|cm|mm|um|μm|nm|ms|us|μs|ns|"
    r"kg|mg|ug|μg|dB|BLEU|AUC|F1|m|s|h|g|K|C"
)
_SYM_UNITS = r"%|°C|℃|×|倍|小时|分钟|页|组|次"

_NUM_UNIT_RE = re.compile(
    r"(?<![A-Za-z0-9_])([+-]?\d+(?:\.\d+)?(?:\s*[±]\s*\d+(?:\.\d+)?)?)"
    rf"(?:\s*(?:({_SYM_UNITS})|({_ASCII_UNITS})(?![A-Za-z])))?"
)


def qn(prefix: str, tag: str) -> str:
    """Build Clark-notation XML tag name for a known OOXML namespace prefix."""
    return f"{{{NS_MAP[prefix]}}}{tag}"


@dataclass(slots=True)
class CanvasBox:
    """2D axis-aligned rectangle in OOXML EMUs."""

    x: int
    y: int
    cx: int
    cy: int

    @property
    def right(self) -> int:
        return self.x + self.cx

    @property
    def bottom(self) -> int:
        return self.y + self.cy

    @property
    def area(self) -> int:
        return max(0, self.cx) * max(0, self.cy)

    def intersection_area(self, other: "CanvasBox", pad: int = 0) -> int:
        ox = min(self.right, other.right) - max(self.x, other.x) - pad
        oy = min(self.bottom, other.bottom) - max(self.y, other.y) - pad
        return (ox * oy) if (ox > 0 and oy > 0) else 0

    def clamped(self, max_cx: int, max_cy: int, margin: int = 91440) -> "CanvasBox":
        usable_w = max(EMU_PER_IN, max_cx - 2 * margin)
        usable_h = max(EMU_PER_PT * 20, max_cy - 2 * margin)
        new_cx = min(max(self.cx, EMU_PER_PT * 20), usable_w)
        new_cy = min(max(self.cy, EMU_PER_PT * 18), usable_h)
        new_x = min(max(self.x, margin), max_cx - margin - new_cx)
        new_y = min(max(self.y, margin), max_cy - margin - new_cy)
        return CanvasBox(int(new_x), int(new_y), int(new_cx), int(new_cy))

    def to_dict(self) -> dict[str, int]:
        return {"x": self.x, "y": self.y, "cx": self.cx, "cy": self.cy}


@dataclass(slots=True)
class PlaceholderSlot:
    """Resolved placeholder slot from slideLayout / slideMaster."""

    idx: int
    ph_type: str
    name: str
    box: CanvasBox
    source_level: str = "layout"


@dataclass(slots=True)
class LayoutProfile:
    """Catalog entry describing one slideLayout in a template or starting deck."""

    index: int
    part_name: str
    name: str
    category: str
    placeholders: list[PlaceholderSlot] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "index": self.index,
            "part_name": self.part_name,
            "name": self.name,
            "category": self.category,
            "placeholders": [
                {
                    "idx": p.idx,
                    "ph_type": p.ph_type,
                    "name": p.name,
                    "box": p.box.to_dict(),
                    "source_level": p.source_level,
                }
                for p in self.placeholders
            ],
        }


@dataclass(slots=True)
class SlideSnapshot:
    """Immutable baseline snapshot of one slide in an existing starting deck."""

    slide_number: int
    part_name: str
    layout_name: str
    title: str
    body_lines: list[str]
    table_rows: list[list[str]]
    image_refs: list[str]
    notes_text: str
    numbers: list[str]
    xml_sha256: str
    notes_sha256: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class TablePayload:
    """Exact verbatim table data bound from CSV/TSV/JSON or slide_plan."""

    headers: list[str]
    rows: list[list[str]]
    caption: str = ""
    source_ref: str = ""

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class ChartPayload:
    """Native OOXML chart specification bound from structured tabular data."""

    chart_type: str
    title: str
    categories: list[str]
    series: list[dict[str, Any]]
    unit: str = ""
    source_ref: str = ""
    homogeneity_policy: dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass(slots=True)
class SlideSpec:
    """Normalized blueprint specification for one target deck slide."""

    slide_number: int
    role: str
    action: str
    source_slide_number: int | None
    title: str
    subtitle: str = ""
    bullets: list[str] = field(default_factory=list)
    visual_mode: str = "text_only"
    exhibit_kind: str = "narrative_synthesis"
    exhibit_ref: str = ""
    table_payload: TablePayload | None = None
    chart_payload: ChartPayload | None = None
    image_path: str = ""
    speaker_notes: str = ""
    provenance: list[dict[str, str]] = field(default_factory=list)
    edit_rationale: str = ""
    target_font_pt: float = 16.0
    title_font_pt: float = 24.0
    kind: str = ""
    requested_visual_mode: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "slide_number": self.slide_number,
            "role": self.role,
            "action": self.action,
            "source_slide_number": self.source_slide_number,
            "title": self.title,
            "subtitle": self.subtitle,
            "bullets": self.bullets,
            "visual_mode": self.visual_mode,
            "exhibit_kind": self.exhibit_kind,
            "exhibit_ref": self.exhibit_ref,
            "table_payload": self.table_payload.to_dict() if self.table_payload else None,
            "chart_payload": self.chart_payload.to_dict() if self.chart_payload else None,
            "image_path": self.image_path,
            "speaker_notes": self.speaker_notes,
            "provenance": self.provenance,
            "edit_rationale": self.edit_rationale,
            "target_font_pt": self.target_font_pt,
            "title_font_pt": self.title_font_pt,
            "kind": self.kind,
            "requested_visual_mode": self.requested_visual_mode,
        }


@dataclass(slots=True)
class AuditFinding:
    """Structured diagnostic emitted during XML/visual/evidence verification."""

    code: str
    severity: str
    slide_number: int | None
    message: str
    autofixed: bool = False

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


def sha256_bytes(blob: bytes) -> str:
    return hashlib.sha256(blob).hexdigest()


def sha256_file(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(65536), b""):
            digest.update(chunk)
    return digest.hexdigest()


def strip_host_paths(value: Any) -> Any:
    """Recursively remove host filesystem paths from strings inside JSON structures."""
    if isinstance(value, str):
        cleaned = _HOST_PATH_RE.sub(lambda m: Path(m.group(0).replace("\\", "/")).name or "artifact", value)
        return cleaned
    if isinstance(value, list):
        return [strip_host_paths(item) for item in value]
    if isinstance(value, dict):
        return {str(k): strip_host_paths(v) for k, v in value.items()}
    return value


def extract_numeric_tokens(text: str) -> list[str]:
    """Extract numeric quantities (preserving exact precision and strict word-bounded units)."""
    found: list[str] = []
    seen: set[str] = set()
    for match in _NUM_UNIT_RE.finditer(text or ""):
        num = match.group(1).strip()
        unit = (match.group(2) or match.group(3) or "").strip()
        if not num:
            continue
        # Skip bare 1-digit index integers without decimal/unit unless meaningful
        if not unit and "." not in num and len(num.lstrip("+-")) <= 1:
            continue
        token = f"{num} {unit}".strip() if unit and unit not in {"%", "°C", "℃", "×", "倍", "小时", "分钟", "页", "组", "次"} else f"{num}{unit}".strip()
        if token not in seen:
            seen.add(token)
            found.append(token)
    return found


def read_json_safe(path: Path) -> tuple[Any | None, str | None]:
    """Read UTF-8 JSON without raising exceptions on missing or corrupt files."""
    if not path.is_file():
        return None, f"missing:{path.name}"
    try:
        raw = path.read_text(encoding="utf-8-sig")
    except Exception as exc:  # noqa: BLE001
        return None, f"read_error:{type(exc).__name__}"
    if not raw.strip():
        return None, "empty_json"
    try:
        return json.loads(raw), None
    except Exception as exc:  # noqa: BLE001
        return None, f"json_decode_error:{exc}"


def write_json_utf8(path: Path, payload: Any, compact: bool = False) -> int:
    """Write UTF-8 JSON to disk and return exact UTF-8 byte count."""
    path.parent.mkdir(parents=True, exist_ok=True)
    if compact:
        serialized = json.dumps(payload, ensure_ascii=False, separators=(",", ":")) + "\n"
    else:
        serialized = json.dumps(payload, ensure_ascii=False, indent=2) + "\n"
    encoded = serialized.encode("utf-8")
    path.write_bytes(encoded)
    return len(encoded)


def resolve_output_filenames(snapshot: dict[str, Any]) -> dict[str, str]:
    """Resolve single canonical output filenames from output_contract and task.md to avoid duplicate aliases."""
    case_obj = snapshot.get("case") if isinstance(snapshot.get("case"), dict) else {}
    contract = case_obj.get("output_contract") if isinstance(case_obj.get("output_contract"), dict) else {}
    ckeys = set(contract.keys())
    blob = f"{snapshot.get('task_md_text', '')}\n{json.dumps(case_obj, ensure_ascii=False)}"

    if "edit_log" in ckeys or "edit-log.json" in blob:
        diff_name = "edit-log.json"
    elif "version_diff" in ckeys or "version-diff.json" in blob:
        diff_name = "version-diff.json"
    else:
        diff_name = "deck_diff.json"

    if "evidence_links" in ckeys or "evidence-links.json" in blob:
        ev_name = "evidence-links.json"
    elif "slide_evidence_map" in ckeys or "slide-evidence-map.json" in blob:
        ev_name = "slide-evidence-map.json"
    else:
        ev_name = "evidence-map.json"

    if "export_verification" in ckeys or "export-verification.json" in blob:
        audit_name = "export-verification.json"
    elif "slide_export_checks" in ckeys or "slide-export-checks.json" in blob:
        audit_name = "slide-export-checks.json"
    elif "export-audit.json" in blob:
        audit_name = "export-audit.json"
    else:
        audit_name = "deck_audit.json"

    return {
        "deck": "deck.pptx",
        "pdf": "deck.pdf",
        "notes": "speaker-notes.md",
        "diff": diff_name,
        "evidence": ev_name,
        "audit": audit_name,
        "report": "evidence-and-diff-report.md",
    }


def weighted_word_count(text: str) -> int:
    """Compute cross-lingual reading load (1.0 per Latin/numeric word, 0.65 per CJK ideograph)."""
    if not text:
        return 0
    en_words = re.findall(r"[A-Za-z0-9]+(?:[./_-][A-Za-z0-9]+)*", text)
    cjk_chars = re.findall(r"[\u4e00-\u9fff]", text)
    return int(round(len(en_words) + 0.65 * len(cjk_chars)))


def has_mid_word_truncation(text: str) -> bool:
    """Detect abrupt trailing ellipsis clipping or unbalanced dangling bracket truncation."""
    s = (text or "").strip()
    if not s:
        return False
    if re.search(r"[A-Za-z0-9\u4e00-\u9fff](?:\.\.\.|…)\s*$", s):
        return True
    if re.search(r"[\(\[（【][^\)\]）】]*$", s):
        return True
    return False


def compact_stdout(payload: dict[str, Any], limit_bytes: int = 1900) -> str:
    """Serialize concise JSON guaranteed to fit within <= 2 KB CLI stdout cap."""
    safe = strip_host_paths(payload)
    text = json.dumps(safe, ensure_ascii=False, separators=(",", ":"))
    if len(text.encode("utf-8")) <= limit_bytes:
        return text
    trimmed = {
        k: v
        for k, v in safe.items()
        if k in {"ok", "command", "mode", "status", "stop_recommended", "slides", "result_bytes", "warnings", "errors"}
    }
    text = json.dumps(trimmed, ensure_ascii=False, separators=(",", ":"))
    if len(text.encode("utf-8")) <= limit_bytes:
        return text
    minimal = {
        "ok": bool(safe.get("ok", False)),
        "command": str(safe.get("command", "")),
        "status": str(safe.get("status", "")),
        "stop_recommended": bool(safe.get("stop_recommended", False)),
    }
    return json.dumps(minimal, ensure_ascii=False, separators=(",", ":"))
