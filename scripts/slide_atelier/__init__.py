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
RESULT_HARD_CAP_BYTES = 18500
BRIEF_MAX_BYTES = 7500
CHUNK_MAX_BYTES = 6000
LLM_WRITE_CAP_BYTES = 11500
PART_WRITE_CAP_BYTES = 8500
MIN_DELIVERABLE_SLIDES = 6
MAX_BULLETS_PER_SLIDE = 5
MAX_RECAP_BULLETS = 8
MAX_WORDS_PER_SLIDE = 150
MAX_SLIDE_AREA_OCCUPANCY = 0.72
MIN_WCAG_BODY_CONTRAST = 4.5
MIN_WCAG_LARGE_CONTRAST = 3.0

# Package-unique /app/work/* intermediate artifact names (zero cross-variant side-channel overlap)
WORK_MASTER_SPEC = "p6ad_master_spec.json"
WORK_BRIEF = "p6ad_brief.md"
WORK_CHUNK_PREFIX = "p6ad_chunk_"
WORK_EVIDENCE_INDEX = "p6ad_evidence_index.txt"
WORK_OCR_LAYER = "p6ad_ocr_layer.txt"
WORK_EXTRACTED_FIGS = "p6ad_extracted_figs"
WORK_EDIT_PLAN = "p6ad_edit_plan.json"
WORK_PLAN_PART1 = "p6ad_plan_part1.json"
WORK_PLAN_PART2 = "p6ad_plan_part2.json"
WORK_SPEAKER_NOTES = "p6ad_speaker_notes.md"
WORK_RUN_STATE = "p6ad_run_state.json"
WORK_BASE_PLAN = "p6ad_base_plan.json"

FORBIDDEN_RESIDUE_TOKENS = (
    "【待精译锚点】",
    "baseline_scaffold",
    "No defect-driven entries",
    '"c11_state":"fallback"',
    '"c11_state": "fallback"',
)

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
    """Exact verbatim table data bound from CSV/TSV/JSON or p6ad_edit_plan.json."""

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
    table_citations: list[dict[str, str]] = field(default_factory=list)
    edit_rationale: str = ""
    before_text: str = ""
    after_text: str = ""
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
            "table_citations": self.table_citations,
            "edit_rationale": self.edit_rationale,
            "before_text": self.before_text,
            "after_text": self.after_text,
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


def resolve_input_topology(
    input_arg: str | Path,
    case_arg: str | Path | None = None,
    cwd: Path | None = None,
) -> tuple[Path, Path | None, str]:
    """Auto-discover input directory and case JSON across all 4 Harbor/Wenyon topologies.

    Topologies supported:
      1. Standard Harbor `/input/case.json`
      2. Alternate Harbor `/input/input.json`
      3. Wenyon `environment/cases/C01/input.json` (and raw material dir without case.json)
      4. Explicit `--case` / `--input` CLI file or directory path
    """
    base_cwd = Path(cwd) if cwd is not None else Path.cwd()

    # Topology 4: explicit --case file or directory
    if case_arg is not None and str(case_arg).strip():
        cp = Path(case_arg)
        if cp.is_file():
            return cp.parent, cp, "explicit_case_file"
        if cp.is_dir():
            for cname in ("case.json", "input.json"):
                if (cp / cname).is_file():
                    return cp, cp / cname, f"explicit_case_dir:{cname}"
            return cp, None, "explicit_case_dir:no_json"
        return cp.parent if cp.suffix.lower() == ".json" else cp, (cp if cp.suffix.lower() == ".json" else None), "explicit_case_missing"

    raw_str = str(input_arg or "/input").strip().replace("\\", "/")
    inp = Path(raw_str)

    # Explicit file passed via --input
    if inp.is_file():
        return inp.parent, inp, "explicit_input_file"

    # Existing directory: check Topology 1 (/input/case.json), Topology 2 (/input/input.json),
    # nested Wenyon environment/cases/C01/input.json, or raw materials without case.json
    if inp.is_dir():
        if (inp / "case.json").is_file():
            return inp, inp / "case.json", "standard_case_json"
        if (inp / "input.json").is_file():
            return inp, inp / "input.json", "standard_input_json"
        # Check nested Wenyon layout inside provided root directory
        for sub_rel in ("environment/cases/C01/input.json", "environment/cases/C01/case.json", "cases/C01/input.json"):
            cand = inp / sub_rel
            if cand.is_file():
                return cand.parent, cand, f"wenyon_nested:{sub_rel}"
        env_cases = inp / "environment" / "cases"
        if env_cases.is_dir():
            for pat in ("*/input.json", "*/case.json"):
                found = sorted(p for p in env_cases.glob(pat) if p.is_file())
                if found:
                    return found[0].parent, found[0], "wenyon_nested_glob"
        # Raw material directory without case.json (e.g., task.md / original.png / *.md / *.csv / *.pptx)
        has_any_file = any(p.is_file() for p in inp.rglob("*"))
        if has_any_file or raw_str not in {"/input", "input", "./input"}:
            return inp, None, "raw_input_dir"

    # Topology 3: default /input absent or empty -> probe Wenyon environment/cases/C01/input.json under CWD
    if raw_str in {"/input", "input", "./input"}:
        for rel in ("environment/cases/C01/input.json", "environment/cases/C01/case.json"):
            cand = base_cwd / rel
            if cand.is_file():
                return cand.parent, cand, f"wenyon_cwd:{rel}"
        env_cases = base_cwd / "environment" / "cases"
        if env_cases.is_dir():
            for pat in ("*/input.json", "*/case.json"):
                found = sorted(p for p in env_cases.glob(pat) if p.is_file())
                if found:
                    return found[0].parent, found[0], "wenyon_cwd_glob"

    return inp, None, ("raw_input_dir" if inp.is_dir() else "input_missing")


def compact_stdout(payload: dict[str, Any], limit_bytes: int = 1900) -> str:
    """Serialize concise JSON guaranteed to fit within <= 2 KB CLI stdout cap."""
    safe = strip_host_paths(payload)
    text = json.dumps(safe, ensure_ascii=False, separators=(",", ":"))
    if len(text.encode("utf-8")) <= limit_bytes:
        return text
    trimmed = {
        k: v
        for k, v in safe.items()
        if k in {
            "ok", "command", "mode", "status", "baseline_complete", "stop_recommended", "next_action",
            "slides", "target_slides", "locked_slides", "findings_count", "native_tables", "native_charts",
            "v1_sha256", "brief", "brief_bytes", "chunks", "finalize_cmd",
            "result_bytes", "warnings", "errors",
        }
    }
    text = json.dumps(trimmed, ensure_ascii=False, separators=(",", ":"))
    if len(text.encode("utf-8")) <= limit_bytes:
        return text
    minimal = {
        "ok": bool(safe.get("ok", False)),
        "command": str(safe.get("command", "")),
        "status": str(safe.get("status", "")),
        "stop_recommended": bool(safe.get("stop_recommended", False)),
        "next_action": str(safe.get("next_action", "")),
    }
    return json.dumps(minimal, ensure_ascii=False, separators=(",", ":"))


def find_forbidden_residues(text: str) -> list[str]:
    """Scan output text for banned Wave-4 D0006 residue tokens or host path leaks."""
    hits: list[str] = []
    for tok in FORBIDDEN_RESIDUE_TOKENS:
        if tok in text:
            hits.append(tok)
    if _HOST_PATH_RE.search(text):
        hits.append("host_path_leak")
    return hits


_SERIES_UNIT_SUFFIXES: tuple[tuple[str, str], ...] = (
    ("_umol_g_h", "μmol/(g·h)"),
    ("_umol_g_1_h_1", "μmol/(g·h)"),
    ("_mmol_g_h", "mmol/(g·h)"),
    ("_mw_cm2", "mW/cm²"),
    ("_ms_cm", "mS/cm"),
    ("_mah_g", "mAh/g"),
    ("_wh_kg", "Wh/kg"),
    ("_pct", "%"),
    ("_mw", "mW"),
    ("_ms", "ms"),
    ("_ev", "eV"),
    ("_s", "s"),
    ("_h", "h"),
    ("_k", "K"),
    ("_c", "°C"),
)


def humanize_series_label(raw_name: str, is_zh: bool = False) -> str:
    """Convert raw snake_case CSV column headers (e.g. CH4_selectivity_pct) into clean publication legend labels."""
    text = str(raw_name or "").strip()
    if not text or "_" not in text:
        return text
    low = text.lower()
    if low == "ch4_rate_umol_g_h":
        return "CH4 产率 (μmol/(g·h))" if is_zh else "CH4 Rate (μmol/(g·h))"
    if low == "co_rate_umol_g_h":
        return "CO 产率 (μmol/(g·h))" if is_zh else "CO Rate (μmol/(g·h))"
    if low == "h2_rate_umol_g_h":
        return "H2 产率 (μmol/(g·h))" if is_zh else "H2 Rate (μmol/(g·h))"
    if low == "ch4_selectivity_pct":
        return "CH4 选择性 (%)" if is_zh else "CH4 Selectivity (%)"
    if low == "power_mw":
        return "节点功耗 (mW)" if is_zh else "Power (mW)"
    if low == "picking_rmse_s":
        return "拾取 RMSE (s)" if is_zh else "Picking RMSE (s)"
    if low == "events_n":
        return "样本事件数 (n)" if is_zh else "Events (n)"

    unit = ""
    stem = text
    for suf, udisp in _SERIES_UNIT_SUFFIXES:
        if low.endswith(suf) and len(text) > len(suf):
            unit = udisp
            stem = text[: -len(suf)]
            break
    tokens = [t for t in stem.split("_") if t]
    pretty_tokens: list[str] = []
    for tok in tokens:
        tl = tok.lower()
        if is_zh and tl == "selectivity":
            pretty_tokens.append("选择性")
        elif is_zh and tl == "rate":
            pretty_tokens.append("产率")
        elif is_zh and tl == "power":
            pretty_tokens.append("功耗")
        elif re.fullmatch(r"[A-Z0-9]+", tok) or re.match(r"^[A-Z][a-z]?\d", tok):
            pretty_tokens.append(tok)
        else:
            pretty_tokens.append(tok.capitalize())
    label = " ".join(pretty_tokens) if pretty_tokens else text.replace("_", " ")
    return f"{label} ({unit})" if unit else label
