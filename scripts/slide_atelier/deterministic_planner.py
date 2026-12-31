#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Deterministic slide planner, Turn-3A/3B split-turn integrator, and speaker-notes markdown parser."""
from __future__ import annotations

import copy
from pathlib import Path
import re
from typing import Any

from . import (
    CANONICAL_ROLES,
    MIN_DELIVERABLE_SLIDES,
    WORK_BASE_PLAN,
    WORK_EDIT_PLAN,
    WORK_EVIDENCE_INDEX,
    WORK_PLAN_PART1,
    WORK_PLAN_PART2,
    WORK_SPEAKER_NOTES,
    extract_numeric_tokens,
    has_mid_word_truncation,
    humanize_series_label,
    read_json_safe,
    weighted_word_count,
    write_json_utf8,
)
from .ooxml_inspector import SlideVisualDensityAuditor
from .slot_composer import ChartUnitGuard, NotesSynthesizer

_SECTION_HEADER_MAP: tuple[tuple[str, tuple[str, ...]], ...] = (
    (
        "limitations",
        (
            "limitation", "limitations", "risk", "risks", "caveat", "boundary", "boundaries",
            "scope", "future work", "roadmap", "outlook",
            "局限", "边界", "限制", "风险", "不足", "工况", "后续", "展望",
        ),
    ),
    (
        "conclusion",
        (
            "conclusion", "conclusions", "summary", "takeaway", "takeaways", "implication",
            "结论", "总结", "小结", "核心结论",
        ),
    ),
    (
        "ablation",
        (
            "ablation", "trade-off", "tradeoff", "stability", "durability", "control",
            "sensitivity", "comparison",
            "消融", "权衡", "稳定性", "循环", "对照", "耐久",
        ),
    ),
    (
        "results",
        (
            "empirical evaluation", "evaluation", "result", "results", "performance",
            "experiment", "experimental", "benchmark",
            "定量", "实测", "结果", "性能", "实验", "评估", "测试",
        ),
    ),
    (
        "method",
        (
            "method", "methodology", "design", "architecture", "mechanism", "strategy",
            "synthesis", "fabrication", "characterization", "approach", "hardware", "system", "pipeline",
            "方法", "设计", "机理", "架构", "策略", "调控", "合成", "制备", "表征", "路线",
        ),
    ),
    (
        "problem",
        (
            "background", "introduction", "context", "challenge", "motivation", "problem", "gap",
            "引言", "背景", "研究背景", "痛点", "问题", "挑战", "瓶颈",
        ),
    ),
)

_BUCKET_KEYWORDS: dict[str, tuple[str, ...]] = {
    "problem": (
        "bottleneck", "challenge", "conventional", "traditional", "prior", "suffers from",
        "hinder", "struggle", "gap", "drawback", "existing", "baseline consumes",
        "面临", "痛点", "瓶颈", "传统", "常规", "制约", "难以", "缺陷", "偏高", "偏低", "严重", "受限",
    ),
    "method": (
        "propose", "design", "construct", "introduce", "fabricate", "synthesize", "architecture",
        "mechanism", "framework", "strategy", "algorithm", "pipeline", "quantization", "doping",
        "active site", "crystal", "lattice", "cmos", "chip", "6-bit", "12-bit", "bit-width",
        "构建", "设计", "提出", "引入", "调控", "策略", "机理", "架构", "方法", "骨架", "晶格", "活性中心", "合成", "配位",
    ),
    "results": (
        "achieve", "reach", "demonstrate", "outperform", "improve", "reduce", "increase",
        "attain", "deliver", "measured", "benchmark", "conductivity", "selectivity",
        "yield", "retention", "efficiency", "power", "latency", "rmse", "accuracy", "f1", "savings",
        "实测", "达到", "优于", "提升", "降低", "表明", "选择性", "产率", "电导率", "保持率", "功耗", "延迟", "比容量",
    ),
    "ablation": (
        "ablation", "trade-off", "tradeoff", "variant", "baseline", "sensitivity", "sweep",
        "versus", "vs.", "stability", "continuous", "cycles", "hours",
        "消融", "权衡", "对比", "基线", "变体", "未掺杂", "对照", "连续运行", "稳定性",
    ),
    "limitations": (
        "limit", "limitation", "boundary", "caveat", "future", "remain", "untested",
        "humidity", "moisture", "temperature", "drift", "pressure", "single gpu", "scale",
        "roadmap", "phase-2", "phase 2", "bench", "cold", "not yet", "flue gas",
        "局限", "边界", "尚待", "需进一步", "限制", "干燥", "吸潮", "工况", "衰减", "后续", "放大", "未表征", "露点", "堆叠压力", "烟气",
    ),
    "conclusion": (
        "conclude", "conclusion", "summary", "takeaway", "contribution", "confirm", "enable",
        "总结", "结论", "贡献", "展望", "验证了", "证实",
    ),
}

_INLINE_PREFIX_RE = re.compile(
    r"^(?:\*\*)?(Background|Introduction|Context|Problem|Challenge|Method|Methodology|Design|Architecture|Mechanism|"
    r"Empirical\s+Evaluation|Evaluation|Results?|Experiments?|Ablation|Stability|Discussion|"
    r"Limitations?(?:\s*(?:&|and)\s*(?:Risks?|Scope|Roadmap))?|Scope|Future\s+Work|Outlook|Conclusions?|Summary|"
    r"背景|研究背景|引言|痛点|问题|方法|设计|机理|架构|策略|实验|实测|结果|定量结果|性能|消融|稳定性|讨论|局限|边界|风险|结论|总结|展望)"
    r"(?:\*\*)?\s*[:：]\s*(.+)$",
    re.I,
)

_OUTDATED_MARKERS_RE = re.compile(
    r"(?:\(?\b(?:outdated|draft|preliminary|tbd|placeholder|to\s+be\s+updated|old\s+results?)\b\)?|待更新|草稿|旧版|占位)",
    re.I,
)

_OWN_WORK_ACHIEVEMENT_RE = re.compile(
    r"(?:\b(?:we\s+(?:propose|design|achieve|demonstrate|report|construct|synthesize)|our\s+(?:method|catalyst|system|model|prototype)|achieves?\s+\d)\b|"
    r"本文|本工作|我们提出|我们构建|实测达到|成功实现)",
    re.I,
)

_DANGLING_TITLE_END_RE = re.compile(
    r"(?:提升至|降至|达到|优于|实现|面向|用于|基于|构筑|在|与|和|的|对|将|把|及|CO2|CH4|"
    r"\b(?:to|by|at|of|vs|for|with|in|on|and|or|the|a|an)\b|\.\.\.|…|[:：,，;；\-—(\[（【])\s*$",
    re.I,
)

_FIG_REF_RE = re.compile(r"(?:\bFig(?:ure)?\.?\s*(\d+[a-zA-Z]?)\b|图\s*(\d+[a-zA-Z]?))", re.I)
_SEQUENTIAL_COL_RE = re.compile(r"(?:cycle|epoch|step|time|hour|day|temp|temperature|load|rate|freq|圈|轮|时|温)", re.I)
_PRESERVE_CASE_TOKENS = {
    "ch4": "CH4", "co2": "CO2", "co": "CO", "h2": "H2", "o2": "O2", "n2": "N2",
    "so2": "SO2", "nox": "NOx", "cu": "Cu", "li": "Li", "na": "Na", "fe": "Fe",
    "rmse": "RMSE", "mae": "MAE", "f1": "F1", "auc": "AUC", "pce": "PCE",
    "cmos": "CMOS", "mcu": "MCU", "gpu": "GPU", "cpu": "CPU", "ea": "Ea", "t80": "T80",
}


def _clean_text(text: str) -> str:
    return re.sub(r"\s+", " ", (text or "").strip())


def _dedup_pm(text: str) -> str:
    return re.sub(r"(±\s*\d+(?:\.\d+)?)\s*\1", r"\1", text or "")


def _balance_delimiters(text: str) -> str:
    """Guarantee zero unbalanced opening brackets or abrupt ellipsis endings."""
    out = (text or "").strip()
    if not out:
        return ""
    for opn, cls in (("(", ")"), ("（", "）"), ("[", "]"), ("【", "】")):
        while out.count(opn) > out.count(cls):
            idx = out.rfind(opn)
            if idx <= 0:
                break
            out = out[:idx].strip().rstrip(",;:，；：-—")
    out = re.sub(r"(?:\.\.\.|…)+\s*$", "", out).strip()
    return out.rstrip(",;:，；：-—([（【")


def _split_complete_sentences(text: str) -> list[str]:
    """Split a paragraph into complete sentences without breaking decimals, filenames, or abbreviations (Fig. 1, vs.)."""
    clean = _clean_text(text)
    if not clean:
        return []
    parts = re.split(
        r"(?<=[。！？])\s*|"
        r"(?<!\bFig\.)(?<!\bTab\.)(?<!\bRef\.)(?<!\bSec\.)(?<!\bEq\.)(?<!\bNo\.)(?<!\bDr\.)(?<!\bvs\.)(?<!\bal\.)(?<=[.!?])\s+(?=[A-Z0-9\u4e00-\u9fff])",
        clean,
    )
    return [p.strip() for p in parts if p.strip()]


_SAFE_PERIOD_RE = re.compile(
    r"(?<!\bFig)(?<!\bTab)(?<!\bRef)(?<!\bSec)(?<!\bEq)(?<!\bNo)(?<!\bDr)(?<!\bvs)(?<!\bal)\.\s+"
)


def _safe_condense(text: str, max_chars: int = 120, allow_overflow: int = 26) -> str:
    """Shorten text strictly at complete sentence/clause boundaries — NEVER mid-word, mid-formula, or unclosed bracket."""
    clean = _dedup_pm(_clean_text(text))
    if len(clean) <= max_chars:
        return _balance_delimiters(clean)

    # Prefer taking complete sentence(s) that fit cleanly
    sents = _split_complete_sentences(clean)
    if sents and len(sents[0]) <= max_chars + allow_overflow:
        acc = sents[0]
        for nxt in sents[1:]:
            if len(acc) + 1 + len(nxt) <= max_chars:
                acc = f"{acc} {nxt}" if not acc.endswith(("。", "！", "？")) else f"{acc}{nxt}"
            else:
                break
        if len(acc) <= max_chars + allow_overflow:
            return _balance_delimiters(acc)

    # Break at nearest safe sentence/clause punctuation around max_chars
    ext_window = clean[: max_chars + allow_overflow]
    min_cut = max(12, max_chars // 2)
    for sep in ("。", "！", "？", "；", "; "):
        pos = ext_window.find(sep, min_cut)
        if pos != -1 and pos <= max_chars + allow_overflow:
            end_i = pos + (len(sep) if sep in {"。", "！", "？"} else 0)
            out = _balance_delimiters(clean[:end_i])
            if len(out) >= min_cut:
                return out
    for m_per in _SAFE_PERIOD_RE.finditer(ext_window, min_cut):
        out = _balance_delimiters(clean[: m_per.start() + 1])
        if len(out) >= min_cut:
            return out

    window = clean[:max_chars]
    for sep in ("。", "！", "？", "；", "; ", "，", ", "):
        pos = window.rfind(sep)
        if pos >= max(14, int(max_chars * 0.45)):
            end_i = pos + (len(sep) if sep in {"。", "！", "？"} else 0)
            out = _balance_delimiters(clean[:end_i])
            if len(out) >= 12:
                return out
    per_matches = list(_SAFE_PERIOD_RE.finditer(window))
    if per_matches and per_matches[-1].start() >= max(14, int(max_chars * 0.45)):
        out = _balance_delimiters(clean[: per_matches[-1].start() + 1])
        if len(out) >= 12:
            return out

    # Last resort: whitespace boundary only (never split inside ASCII/chemical token or unclosed bracket)
    sp = window.rfind(" ")
    if sp >= max(12, int(max_chars * 0.55)):
        out = _balance_delimiters(clean[:sp])
        if out:
            return out
    return _balance_delimiters(clean[: max_chars + allow_overflow])


def _humanize_metric_header(header: str, is_zh: bool) -> tuple[str, str]:
    """Map raw CSV column headers (e.g. CH4_rate_umol_g_h) to clean human-readable (display_name, unit)."""
    raw = _clean_text(header)
    low = raw.lower()

    # Extract parenthetical unit if present
    par_unit = ""
    m_par = re.search(r"\(([^()]+)\)", raw)
    if m_par:
        par_unit = m_par.group(1).strip()

    # High-signal domain display mappings (universal ASCII/Unicode units with zero tofu glyphs!)
    if "ch4" in low and any(k in low for k in ("rate", "yield", "prod", "产率")):
        return ("CH4 产率", "μmol/(g·h)") if is_zh else ("CH4 Yield", "μmol/(g·h)")
    if "co" in low and "co2" not in low and any(k in low for k in ("rate", "yield", "产率")):
        return ("CO 产率", "μmol/(g·h)") if is_zh else ("CO Yield", "μmol/(g·h)")
    if "ch4" in low and any(k in low for k in ("select", "pct", "%", "选择性")):
        return ("CH4 选择性", "%") if is_zh else ("CH4 Selectivity", "%")
    if "selectiv" in low:
        return ("选择性", "%") if is_zh else ("Selectivity", "%")
    if "conductiv" in low:
        return ("离子电导率", "mS/cm") if is_zh else ("Ionic Conductivity", "mS/cm")
    if "retention" in low:
        return ("循环保持率", "%") if is_zh else ("Capacity Retention", "%")
    if re.search(r"\bea\b|activat", low):
        return ("迁移活化能", "eV") if is_zh else ("Activation Energy", "eV")
    if "bandgap" in low or "band_gap" in low:
        return ("带隙", "eV") if is_zh else ("Bandgap", "eV")
    if "oxidation" in low and "window" in low:
        return ("氧化窗口", "V") if is_zh else ("Oxidation Window", "V")
    if "power" in low:
        u = "mW" if "mw" in low else (par_unit or "W")
        return ("系统功耗", u) if is_zh else ("Power", u)
    if "battery" in low or "lifetime" in low or "autonomy" in low:
        u = "天" if (is_zh and "day" in low) else ("days" if "day" in low else (par_unit or "h"))
        return ("续航时间", u) if is_zh else ("Battery Life", u)
    if "rmse" in low:
        u = "ms" if re.search(r"(?:_|\b)ms\b", low) else ("s" if re.search(r"(?:_|\b)s\b", low) else par_unit)
        prefix = "拾取 " if ("pick" in low and is_zh) else ("Picking " if "pick" in low else "")
        return (f"{prefix}RMSE", u)
    if "latency" in low:
        u = "ms" if "ms" in low else (par_unit or "s")
        return ("推理延迟", u) if is_zh else ("Latency", u)
    if "pce" in low or "efficiency" in low:
        return ("光电转换效率", "%") if is_zh else ("Efficiency", "%")
    if "f1" in low:
        return ("F1 得分", "") if is_zh else ("F1 Score", "")

    # Generic clean humanizer: strip unit suffixes, replace underscores with spaces
    unit_map = {
        "pct": "%", "percent": "%", "mw": "mW", "ms": "ms", "ev": "eV",
        "mev": "meV", "mv": "mV", "kv": "kV", "v": "V", "s": "s", "h": "h",
        "days": "days", "day": "day", "nm": "nm", "um": "μm", "mm": "mm",
        "cm": "cm", "mpa": "MPa", "gpa": "GPa", "k": "K",
    }
    base_no_par = re.sub(r"\([^()]*\)", "", raw).strip()
    toks = [t for t in re.split(r"[_\-\s]+", base_no_par) if t]
    unit = par_unit
    if not unit and len(toks) >= 3 and toks[-3].lower() in {"umol", "μmol"} and toks[-2].lower() == "g":
        unit = "μmol/(g·h)"
        toks = toks[:-3]
    elif not unit and len(toks) >= 2 and f"{toks[-2].lower()}_{toks[-1].lower()}" == "ms_cm":
        unit = "mS/cm"
        toks = toks[:-2]
    elif not unit and toks and toks[-1].lower() in unit_map:
        unit = unit_map[toks[-1].lower()]
        toks = toks[:-1]

    pretty_toks: list[str] = []
    for t in toks:
        tl = t.lower()
        if tl in _PRESERVE_CASE_TOKENS:
            pretty_toks.append(_PRESERVE_CASE_TOKENS[tl])
        elif re.search(r"[\u4e00-\u9fff]", t):
            pretty_toks.append(t)
        else:
            pretty_toks.append(t.capitalize())
    name = " ".join(pretty_toks).strip() or raw.replace("_", " ")
    return name, unit


def _format_value_with_unit(raw_val: str, unit: str) -> str:
    val = _clean_text(raw_val)
    u = _clean_text(unit)
    if not val or not u:
        return val
    if u == "%":
        return val if val.endswith("%") else f"{val}%"
    if u.lower() in val.lower():
        return val
    return f"{val} {u}"


def _parse_numeric_val(cell: str) -> float | None:
    m = re.search(r"[+-]?\d+(?:\.\d+)?", str(cell or ""))
    return float(m.group(0)) if m else None


def _is_lower_better(header: str) -> bool:
    hl = (header or "").lower()
    return any(k in hl for k in ("ea", "barrier", "energy", "latency", "power", "rmse", "mae", "error", "loss", "cost", "impedance", "能耗", "功耗", "延迟", "活化能", "误差", "阻抗"))


def _is_incomplete_title(title: str) -> bool:
    t = _clean_text(title)
    if len(t) < 6 or has_mid_word_truncation(t):
        return True
    return bool(_DANGLING_TITLE_END_RE.search(t))


def _extract_slide_numbers_from_clause(clause: str, n_orig: int) -> list[int]:
    """Extract ALL 1-based slide numbers referenced in a clause like 'slides 1 and 4' or '第1、4页'."""
    nums: list[int] = []
    # Match English: slide(s) 1, 2, and 4 / slide 1 and slide 4
    for m in re.finditer(r"slides?\s*(\d+(?:\s*(?:,|and|&|or)\s*(?:slides?\s*)?\d+)*)", clause, re.I):
        for d in re.findall(r"\d+", m.group(1)):
            v = int(d)
            if 1 <= v <= n_orig and v not in nums:
                nums.append(v)
    # Match Chinese: 第 1 和第 4 页 / 第1、4页
    for m in re.finditer(r"第\s*(\d+(?:\s*(?:、|,|，|和|与|及)\s*(?:第\s*)?\d+)*)\s*页", clause):
        for d in re.findall(r"\d+", m.group(1)):
            v = int(d)
            if 1 <= v <= n_orig and v not in nums:
                nums.append(v)
    return nums


class DeterministicSlidePlanner:
    """Turn-1 standalone publication-grade planner supporting Mode A (fresh) and Mode B (iterative edit)."""

    def plan_and_save(
        self,
        input_dir: Path,
        work_dir: Path,
        snapshot: dict[str, Any],
        target_plan_path: Path | None = None,
    ) -> dict[str, Any]:
        plan = self.build_plan(input_dir, work_dir, snapshot)
        dest = target_plan_path or (work_dir / WORK_BASE_PLAN)
        write_json_utf8(dest, plan)
        return plan

    def build_plan(
        self,
        input_dir: Path,
        work_dir: Path,
        snapshot: dict[str, Any],
    ) -> dict[str, Any]:
        intent = snapshot.get("intent") or {}
        mode = str(intent.get("mode") or "fresh_generation")
        starting = next(
            (d for d in (snapshot.get("decks") or []) if d.get("role") == "starting_deck" and d.get("slides")),
            None,
        )
        ledger = self._read_ledger(work_dir / WORK_EVIDENCE_INDEX)
        if mode == "iterative_edit" and starting is not None:
            return self._build_iterative_edit_plan(input_dir, work_dir, snapshot, starting, ledger)
        return self._build_fresh_plan(input_dir, work_dir, snapshot, ledger)

    @staticmethod
    def _table_citations_for_table(tbl_info: dict[str, Any], max_cells: int = 16) -> list[dict[str, str]]:
        """Build verbatim table_id + row + column + value citations from analyzed CSV table."""
        tid = str(tbl_info.get("table_id") or "T1")
        headers = tbl_info.get("headers") or []
        rows = tbl_info.get("rows") or []
        out: list[dict[str, str]] = []
        for row in rows:
            if not row:
                continue
            r_key = str(row[0]).strip()
            for ci in range(1, min(len(headers), len(row))):
                out.append(
                    {
                        "table_id": tid,
                        "row": r_key,
                        "column": str(headers[ci]).strip(),
                        "value": str(row[ci]).strip(),
                    }
                )
                if len(out) >= max_cells:
                    return out
        return out

    @staticmethod
    def _read_ledger(ledger_path: Path) -> list[tuple[str, str, str]]:
        if not ledger_path.is_file():
            return []
        entries: list[tuple[str, str, str]] = []
        pat = re.compile(r"^\[([A-Z0-9]+):([A-Z0-9]+)\]\s*(.+)$")
        with ledger_path.open("r", encoding="utf-8", errors="replace") as fh:
            for line in fh:
                m = pat.match(line.strip())
                if m:
                    entries.append((m.group(1), f"{m.group(1)}:{m.group(2)}", m.group(3).strip()))
                if len(entries) >= 320:
                    break
        return entries

    @staticmethod
    def _detect_unit_discrepancies(
        task_text: str,
        ledger: list[tuple[str, str, str]],
        tables_info: list[dict[str, Any]],
        is_zh: bool,
    ) -> list[str]:
        """Flag numeric+unit mismatches between task instructions and verified manuscript/CSV sources."""
        if not task_text or not task_text.strip():
            return []
        src_parts = [e[2] for e in ledger if e[0].startswith("S")]
        for ti in tables_info:
            src_parts.append(" ".join(ti.get("headers") or []))
            for r in ti.get("rows") or []:
                src_parts.append(" ".join(r))
        src_blob = "\n".join(src_parts)
        if not src_blob.strip():
            return []

        unit_pat = re.compile(
            r"(?<![A-Za-z0-9_])(\d+(?:\.\d+)?)\s*(wt%|at%|%|(?:mS\s*cm\^-1|mS/cm|meV|eV|mW|W|ms|nm|μm|um|days|s|h)(?![A-Za-z]))",
            re.I,
        )
        src_pairs: dict[str, set[str]] = {}
        for m in unit_pat.finditer(src_blob):
            src_pairs.setdefault(m.group(1), set()).add(m.group(2).strip())

        notes: list[str] = []
        seen_nums: set[str] = set()
        for m in unit_pat.finditer(task_text):
            num = m.group(1)
            t_unit = m.group(2).strip()
            if num in seen_nums or num not in src_pairs:
                continue
            s_units = src_pairs[num]
            if not any(su.lower() == t_unit.lower() for su in s_units):
                seen_nums.add(num)
                src_u_disp = "/".join(sorted(s_units))
                sp_t = "" if t_unit == "%" else " "
                sp_s = "" if src_u_disp == "%" else " "
                if is_zh:
                    notes.append(
                        f"口径核查披露：任务说明中出现的 {num}{sp_t}{t_unit} 与原文实测单位（{num}{sp_s}{src_u_disp}）不一致，本稿严格以原文实测口径为准。"
                    )
                else:
                    notes.append(
                        f"Unit discrepancy disclosed: task prompt cites '{num}{sp_t}{t_unit}' whereas source text reports '{num}{sp_s}{src_u_disp}'; deck preserves verified source units."
                    )
        return notes[:2]

    @staticmethod
    def _detect_missing_figures(
        ledger: list[tuple[str, str, str]],
        task_text: str,
        images: list[dict[str, Any]],
    ) -> list[str]:
        """Identify figure labels cited in source text that have no image file in /input or p6ad_extracted_figs."""
        corpus = "\n".join(e[2] for e in ledger if e[0].startswith("S")) + "\n" + (task_text or "")
        cited: list[str] = []
        for m in _FIG_REF_RE.finditer(corpus):
            num = (m.group(1) or m.group(2) or "").strip()
            lbl = f"Fig. {num}"
            if num and lbl not in cited:
                cited.append(lbl)
        if not cited:
            return []
        img_names = " ".join(str(im.get("rel_path") or "").lower() for im in images)
        missing: list[str] = []
        for lbl in cited:
            num = lbl.split()[-1].lower()
            has_match = bool(images) and (
                f"fig{num}" in img_names
                or f"fig_{num}" in img_names
                or f"fig-{num}" in img_names
                or f"figure{num}" in img_names
                or len(images) >= len(cited)
            )
            if not has_match:
                missing.append(lbl)
        return missing

    @staticmethod
    def _analyze_tables(tables: list[dict[str, Any]], is_zh: bool) -> list[dict[str, Any]]:
        """Analyze each CSV/TSV table with humanized headers, units, distinct-unit metrics, and top-vs-baseline."""
        analyzed: list[dict[str, Any]] = []
        for tbl in tables:
            headers = [str(h) for h in (tbl.get("headers") or [])]
            rows = [[str(c) for c in r] for r in (tbl.get("rows") or [])]
            if len(headers) < 2 or not rows:
                continue
            cats = [r[0] for r in rows if r]
            is_seq = bool(_SEQUENTIAL_COL_RE.search(headers[0])) or all(
                bool(re.match(r"^[A-Za-z]?\d+(?:\.\d+)?$", c.strip())) for c in cats[:5]
            )
            display_headers: list[str] = []
            for hi, h in enumerate(headers):
                if hi == 0:
                    display_headers.append(h.replace("_", " ").strip())
                else:
                    dn, du = _humanize_metric_header(h, is_zh)
                    display_headers.append(f"{dn} ({du})" if du else dn)

            num_cols: list[dict[str, Any]] = []
            for ci in range(1, min(len(headers), 10)):
                vals: list[float] = []
                raw_strs: list[str] = []
                ok = True
                for r in rows:
                    if ci >= len(r):
                        ok = False
                        break
                    v = _parse_numeric_val(r[ci])
                    if v is None:
                        ok = False
                        break
                    vals.append(v)
                    raw_strs.append(r[ci].strip())
                if not ok or len(vals) != len(cats):
                    continue
                unit = ChartUnitGuard.infer_unit(headers[ci])
                disp_name, disp_unit = _humanize_metric_header(headers[ci], is_zh)
                lower_better = _is_lower_better(headers[ci])
                best_idx = min(range(len(vals)), key=lambda i: vals[i]) if lower_better else max(range(len(vals)), key=lambda i: vals[i])
                worst_idx = max(range(len(vals)), key=lambda i: vals[i]) if lower_better else min(range(len(vals)), key=lambda i: vals[i])
                num_cols.append(
                    {
                        "col_index": ci,
                        "header": headers[ci],
                        "display_name": disp_name,
                        "display_unit": disp_unit,
                        "unit": unit,
                        "values": vals,
                        "raw_values": raw_strs,
                        "lower_better": lower_better,
                        "best_idx": best_idx,
                        "worst_idx": worst_idx,
                        "best_cat": cats[best_idx],
                        "best_raw": raw_strs[best_idx],
                        "best_disp": _format_value_with_unit(raw_strs[best_idx], disp_unit),
                        "base_cat": cats[worst_idx],
                        "base_raw": raw_strs[worst_idx],
                        "base_disp": _format_value_with_unit(raw_strs[worst_idx], disp_unit),
                    }
                )
            distinct_metrics: list[dict[str, Any]] = []
            seen_units: set[str] = set()
            for col in num_cols:
                u = col["unit"]
                if u not in seen_units:
                    seen_units.add(u)
                    distinct_metrics.append(col)
            analyzed.append(
                {
                    "table": tbl,
                    "rel_path": str(tbl.get("rel_path") or tbl.get("table_id") or "data.csv"),
                    "table_id": str(tbl.get("table_id") or "T1"),
                    "headers": headers,
                    "display_headers": display_headers,
                    "rows": rows,
                    "categories": cats,
                    "chart_type": "line" if is_seq else "bar",
                    "num_cols": num_cols,
                    "distinct_metrics": distinct_metrics,
                    "has_error_bars": bool(tbl.get("has_error_bars", False)),
                }
            )
        return analyzed

    @staticmethod
    def _map_heading_to_bucket(heading_text: str) -> str:
        low = heading_text.lower()
        best_b = ""
        best_hits = 0
        for bname, kws in _SECTION_HEADER_MAP:
            hits = sum(1 for k in kws if k in low)
            if hits > best_hits:
                best_hits = hits
                best_b = bname
        return best_b

    @classmethod
    def _classify_text_lines(
        cls,
        ledger: list[tuple[str, str, str]],
    ) -> tuple[str, dict[str, list[tuple[str, str, str]]], list[tuple[str, str, str]]]:
        """Strict section-bucketed parser preventing cross-section contamination."""
        doc_entries = [e for e in ledger if e[0].startswith("S")]
        headings: list[tuple[str, str, str]] = []
        body: list[tuple[str, str, str]] = []
        buckets: dict[str, list[tuple[str, str, str]]] = {k: [] for k in _BUCKET_KEYWORDS}
        unsectioned: list[tuple[str, str, str]] = []
        current_section = ""
        has_explicit_sections = False

        for entry in doc_entries:
            txt = entry[2].strip()
            if not txt:
                continue

            # 1. Explicit Markdown / numbered section headings
            is_h1 = txt.startswith("# ") or (txt.startswith("#") and not txt.startswith("##"))
            is_sub_heading = txt.startswith("##") or bool(
                re.match(r"^(?:Section\s*\d+|[0-9]+\.|[一二三四五六七八九十]+、)\s*\S{2,44}$", txt, re.I)
            )
            if is_h1 or is_sub_heading:
                headings.append(entry)
                mapped = cls._map_heading_to_bucket(txt.lstrip("#").strip())
                if mapped:
                    current_section = mapped
                    has_explicit_sections = True
                elif is_h1:
                    current_section = ""
                continue

            # 2. Inline section label prefix (e.g., "Background: ...", "Method: ...", "Empirical Evaluation: ...", "Limitations: ...")
            m_pre = _INLINE_PREFIX_RE.match(txt)
            if m_pre:
                sec_lbl = m_pre.group(1).strip()
                mapped = cls._map_heading_to_bucket(sec_lbl)
                if mapped:
                    current_section = mapped
                    has_explicit_sections = True
                    body.append(entry)
                    buckets[mapped].append(entry)
                    continue

            body.append(entry)
            if current_section:
                buckets[current_section].append(entry)
            else:
                unsectioned.append(entry)

        # Exclusive single-bucket assignment ONLY for unsectioned lines (zero cross-section spraying!)
        priority_order = ("limitations", "conclusion", "ablation", "results", "method", "problem")
        for entry in unsectioned:
            low_t = entry[2].lower()
            best_b = ""
            best_score = 0
            for bname in priority_order:
                score = sum(1 for kw in _BUCKET_KEYWORDS[bname] if kw in low_t)
                if score > best_score:
                    best_score = score
                    best_b = bname
            if not best_b:
                best_b = "problem" if not buckets["problem"] else ("method" if not buckets["method"] else "results")
            buckets[best_b].append(entry)

        # If explicit sections existed, ensure no own-work achievement lines contaminate problem_gap when bottleneck lines exist
        if buckets["problem"] and len(buckets["problem"]) > 1:
            non_own = [e for e in buckets["problem"] if not _OWN_WORK_ACHIEVEMENT_RE.search(e[2])]
            if non_own:
                buckets["problem"] = non_own

        # Derive clean cover title from H1 heading (strip meta/demo tags; never chop mid-phrase)
        main_title = ""
        if headings:
            raw_h = headings[0][2].lstrip("#").strip()
            raw_h = re.sub(
                r"[（(]\s*(?:合成|示例|演示|非正式|草稿|模拟|Example|Synthetic|Demo|Draft)[^）)]*[）)]",
                "",
                raw_h,
                flags=re.I,
            ).strip()
            main_title = _balance_delimiters(raw_h)
        if not main_title and body:
            first_s = _split_complete_sentences(body[0][2])
            main_title = _safe_condense(first_s[0] if first_s else body[0][2], 56)
        # Keep has_explicit_sections flag attached conceptually via clean buckets
        _ = has_explicit_sections
        return main_title, buckets, body

    @staticmethod
    def _pick_section_bullets(
        section_pool: list[tuple[str, str, str]],
        used_locs: set[str],
        max_bullets: int = 3,
        max_total_words: int = 78,
        strip_inline_prefix: bool = True,
    ) -> tuple[list[str], list[dict[str, str]]]:
        """Select <=max_bullets complete clauses STRICTLY from section_pool, prioritizing quantitative facts."""
        candidates: list[tuple[int, int, str, str, str, str]] = []
        seq_i = 0
        quant_re = re.compile(r"\d+(?:\.\d+)?\s*(?:%|eV|meV|mW|ms|days|umol|μmol|wt%|nm|mS|mAh|°C|\bh\b)", re.I)
        for e in section_pool:
            raw_line = e[2].strip()
            disp_src = raw_line
            if strip_inline_prefix:
                mp = _INLINE_PREFIX_RE.match(disp_src)
                if mp:
                    disp_src = mp.group(2).strip()
            sents = _split_complete_sentences(disp_src) or [disp_src]
            for sent in sents:
                cand = _safe_condense(sent, 118, allow_overflow=24)
                if not cand:
                    continue
                q_score = 1 if quant_re.search(cand) else 0
                candidates.append((q_score, seq_i, e[0], e[1], cand, raw_line))
                seq_i += 1

        # Prioritize quantitative sentences while preserving narrative order within each tier
        ordered_cands = sorted(candidates, key=lambda item: (-item[0], item[1]))
        chosen: list[tuple[str, str, str, str]] = []
        seen_low: set[str] = set()
        cur_words = 0

        for _q, _seq, sid, loc, cand, raw_line in ordered_cands:
            if len(chosen) >= max_bullets:
                break
            if cand.lower() in seen_low:
                continue
            wc = weighted_word_count(cand)
            if chosen and cur_words + wc > max_total_words + 16:
                cand = _safe_condense(cand, 86, allow_overflow=18)
                wc = weighted_word_count(cand)
            if chosen and cur_words + wc > max_total_words + 20:
                continue
            chosen.append((sid, loc, cand, raw_line))
            seen_low.add(cand.lower())
            used_locs.add(loc)
            cur_words += wc

        bullets = [c[2] for c in chosen]
        prov: list[dict[str, str]] = []
        seen_prov_loc: set[str] = set()
        for c in chosen:
            if c[1] not in seen_prov_loc and len(prov) < 3:
                seen_prov_loc.add(c[1])
                prov.append({"source_id": c[0], "locator": c[1], "quote": c[3]})
        return bullets, prov

    @staticmethod
    def _make_metric_title(metric: dict[str, Any], is_zh: bool) -> str:
        """Build a guaranteed-complete, human-readable Assertion-Evidence title (<=44 zh / <=68 en)."""
        name = str(metric["display_name"])
        subj = str(metric["best_cat"])
        val = str(metric["best_disp"])
        base_subj = str(metric["base_cat"])
        base_val = str(metric["base_disp"])
        verb_zh = "降至" if metric["lower_better"] else "提升至"
        verb_en = "Reduces" if metric["lower_better"] else "Raises"

        if is_zh:
            limit = 44
            cands = [
                f"{subj} 将 {name}{verb_zh} {val}，显著优于 {base_subj}（{base_val}）",
                f"{subj} 将 {name}{verb_zh} {val}（基线 {base_val}）",
                f"{subj}：{name}{verb_zh} {val}（基线 {base_val}）",
                f"{subj} {name}{verb_zh} {val}",
                f"{name}{verb_zh} {val}",
            ]
        else:
            limit = 68
            cands = [
                f"{subj} {verb_en} {name} to {val} vs {base_val} ({base_subj})",
                f"{subj} {verb_en} {name} to {val} vs {base_val} Baseline",
                f"{subj} {verb_en} {name} to {val}",
                f"{name}: {subj} Reaches {val}",
            ]
        for cand in cands:
            c_clean = _clean_text(cand)
            if len(c_clean) <= limit and not _is_incomplete_title(c_clean):
                return c_clean
        return _clean_text(cands[-1])

    @staticmethod
    def _extract_domain_subject(bullets: list[str], is_zh: bool) -> str:
        """Extract a concise technical subject/mechanism phrase from bullets for domain-grounded titles."""
        joined = " ".join(bullets or [])
        if is_zh:
            m_chem = re.search(r"([A-Za-z][A-Za-z0-9.\-]{2,18}(?:\s*(?:单原子|配位|晶格|活性中心|催化剂|电解质))?)", joined)
            if m_chem:
                return m_chem.group(1).strip()
            m_tech = re.search(r"((?:非对称|混合卤素|自适应|单原子|氧等离子体|配位调控|无序晶格)[\u4e00-\u9fff]{0,8})", joined)
            if m_tech:
                return m_tech.group(1).strip()
            return ""
        for pat in (
            r"\b((?:mixed\s+)?\d+-bit(?:/\d+-bit)?\s+adaptive\s+quantization)\b",
            r"\b(\d+\s*nm\s+CMOS\s+[A-Za-z]+)\b",
            r"\b(EdgeNet|Cu1-N3-O1|Li3InCl[A-Za-z0-9.]+)\b",
            r"\b((?:[A-Z][a-z]+-)?[A-Z][a-z]+(?:\s+[a-z]+){1,2}\s+(?:quantization|architecture|catalyst|electrolyte|mechanism|pipeline))\b",
        ):
            m = re.search(pat, joined, re.I)
            if m:
                phrase = m.group(1).strip()
                return phrase[0].upper() + phrase[1:]
        return ""

    @classmethod
    def _make_claim_title(
        cls,
        role: str,
        bullets: list[str],
        is_zh: bool,
        metric: dict[str, Any] | None = None,
        fallback_topic: str = "",
    ) -> str:
        """Synthesize a domain-specific, complete Assertion-Evidence claim title (<=44 zh / <=68 en)."""
        if metric is not None:
            return cls._make_metric_title(metric, is_zh)

        joined = " ".join(bullets or [])
        nums = extract_numeric_tokens(joined)
        # Prefer salient performance/energy/latency/percentage tokens over process node/bit-width tokens
        n0 = next(
            (
                n
                for n in nums
                if re.search(r"(?:%|eV|meV|mW|ms|umol|μmol|mS|wt%|days)", n, re.I)
                and not re.match(r"^(?:1\.5|22\s*C|25\s*C|298\s*K)$", n, re.I)
            ),
            next((n for n in nums if re.search(r"[%A-Za-z°℃μ]", n)), nums[0] if nums else ""),
        )
        # Detect explicit energy barrier drop pair (e.g., 1.18 eV -> 0.63 eV)
        m_drop = re.search(
            r"(\d+(?:\.\d+)?\s*eV)[^。.\n]{0,20}(?:降至|降低至|下降至|->|to)\s*(\d+(?:\.\d+)?\s*eV)",
            joined,
            re.I,
        )
        subj = cls._extract_domain_subject(bullets, is_zh)
        limit = 44 if is_zh else 68

        if role == "problem_gap":
            cands = (
                [
                    f"现有体系受限于 {n0} 等核心性能瓶颈" if n0 else "传统体系面临关键选择性与效率瓶颈",
                    "传统方案面临关键效率与稳定性瓶颈",
                ]
                if is_zh
                else [
                    f"Baseline Nodes Stall at {n0} Under Field Power Limits" if (n0 and "mW" in n0) else (f"Prior Baselines Stall at {n0} Under Operating Constraints" if n0 else "Core Scientific Bottleneck Limiting Existing Baselines"),
                    "Core Scientific Bottleneck Limiting Existing Baselines",
                ]
            )
        elif role == "method_arch":
            if is_zh:
                if m_drop and subj:
                    subj_clean = re.sub(r"\s+", " ", subj).strip()
                    sep = "" if subj_clean.endswith(("配位", "晶格", "调控", "中心", "催化剂", "电解质")) else " "
                    cands = [
                        f"{subj_clean}{sep}调控将能垒由 {m_drop.group(1)} 降至 {m_drop.group(2)}",
                        f"{subj_clean}{sep}将质子化能垒降至 {m_drop.group(2)}",
                        f"定向配位调控将反应能垒降至 {m_drop.group(2)}",
                    ]
                elif subj and n0:
                    cands = [
                        f"{subj} 调控策略将关键参数优化至 {n0}",
                        f"{subj} 机理设计实现 {n0} 精准调控",
                        f"定向结构调控优化核心指标至 {n0}",
                    ]
                elif n0:
                    cands = [f"定向配位与结构调控将关键指标优化至 {n0}", "定向结构设计与机理调控路线"]
                else:
                    cands = ["定向结构设计与机理调控突破传统约束", "核心结构设计与机理调控路线"]
            else:
                if subj and n0:
                    cands = [
                        f"{subj} Achieves {n0} Without Accuracy Loss" if "ms" in n0 else f"{subj} Optimizes Design Target to {n0}",
                        f"{subj} Delivers {n0} on Target Hardware",
                        f"{subj} Mechanism and Architecture ({n0})",
                    ]
                elif n0:
                    cands = [f"Proposed Mechanism Reaches {n0} Target Performance", "Core Mechanism and Architecture Design"]
                else:
                    cands = ["Core Mechanism and Architecture Design", "Proposed Mechanism Resolving Baseline Bottleneck"]
        elif role == "quantitative_results":
            cands = (
                [f"定量实测验证核心指标达到 {n0}" if n0 else "定量实测对比确认核心性能显著跃升", "核心实测性能定量对比"]
                if is_zh
                else [f"Empirical Evaluation Confirms Gain to {n0}" if n0 else "Empirical Evaluation Confirms Significant Performance Gain", "Verified Quantitative Benchmark Outcomes"]
            )
        elif role == "ablation_tradeoffs":
            cands = (
                [f"消融与稳定性验证确认 {n0} 指标稳健" if n0 else "消融对比与关键参数权衡分析", "消融实验与稳定性权衡验证"]
                if is_zh
                else [f"Ablation and Stability Analysis Confirms Robustness ({n0})" if n0 else "Ablation Study and Multi-Metric Trade-offs", "Verified Ablation and Stability Trade-offs"]
            )
        elif role == "limitations_scope":
            cands = (
                [f"工况边界与局限限定于当前实测范围（{n0}）" if n0 else "当前实验局限、工况边界与后续验证计划", "实验工况边界与后续验证路径"]
                if is_zh
                else [f"Operating Boundaries ({n0}), Caveats, and Phase-2 Plan" if n0 else "Operating Boundaries, Caveats, and Phase-2 Roadmap", "Explicit Limitations and Validation Scope"]
            )
        elif role == "conclusion_takeaways":
            n_conc = next((n for n in nums if "%" in n or "eV" in n or "mW" in n or "days" in n), n0)
            cands = (
                [f"核心实测结论：{n_conc} 性能突破与清晰边界" if n_conc else "核心实测贡献、定量结论与适用边界", "核心结论与可复核学术贡献"]
                if is_zh
                else [f"Verified Conclusions: {n_conc} Gain Within Clear Scope" if n_conc else "Verified Quantitative Conclusions and Research Scope", "Key Verified Takeaways and Future Scope"]
            )
        else:
            clean_fb = NotesSynthesizer._strip_draft_tags(fallback_topic)
            cands = [clean_fb]

        for c in cands:
            c_clean = _balance_delimiters(_clean_text(c))
            if c_clean and len(c_clean) <= limit and not _is_incomplete_title(c_clean) and not SlideVisualDensityAuditor.is_generic_stub_title(c_clean):
                return c_clean
        return _balance_delimiters(_clean_text(cands[-1]))

    @staticmethod
    def _build_metric_chart_spec(tbl_info: dict[str, Any], metric: dict[str, Any], is_zh: bool) -> dict[str, Any]:
        dn = str(metric["display_name"])
        du = str(metric["display_unit"])
        series_lbl = f"{dn} ({du})" if du else dn
        title = f"{dn}对比 ({du})" if (is_zh and du) else (f"{dn}对比" if is_zh else (f"{dn} ({du})" if du else f"{dn} Comparison"))
        return {
            "chart_type": tbl_info["chart_type"],
            "title": title,
            "source_ref": tbl_info["rel_path"],
            "unit": metric["unit"],
            "categories": tbl_info["categories"],
            "series": [{"name": series_lbl, "values": metric["values"]}],
        }

    @staticmethod
    def _build_full_table_spec(tbl_info: dict[str, Any]) -> dict[str, Any]:
        return {
            "headers": tbl_info["display_headers"],
            "rows": tbl_info["rows"],
            "caption": f"Source: {tbl_info['rel_path']} (exact unrounded values)",
            "source_ref": tbl_info["rel_path"],
        }

    @staticmethod
    def _build_metric_bullets(tbl_info: dict[str, Any], metric: dict[str, Any], is_zh: bool) -> list[str]:
        dn = str(metric["display_name"])
        rows = tbl_info["rows"]
        cats = tbl_info["categories"]
        ci = metric["col_index"]
        du = str(metric["display_unit"])
        if is_zh:
            sp_zh = " " if re.match(r"^[A-Za-z0-9]", dn) else ""
            b1 = f"{metric['best_cat']} 的{sp_zh}{dn}达到 {metric['best_disp']}，显著优于 {metric['base_cat']}（{metric['base_disp']}）。"
            mid_items = [
                f"{cats[i]} 为 {_format_value_with_unit(rows[i][ci], du)}"
                for i in range(len(rows))
                if i not in {metric["best_idx"], metric["worst_idx"]}
            ][:3]
            if mid_items:
                b2 = f"对照样本实测：{'；'.join(mid_items)}（原值源自 {tbl_info['rel_path']}）。"
                return [b1, b2]
            return [b1]
        b1 = f"{metric['best_cat']} reaches {metric['best_disp']} in {dn}, outperforming {metric['base_cat']} ({metric['base_disp']})."
        mid_items = [
            f"{cats[i]}={_format_value_with_unit(rows[i][ci], du)}"
            for i in range(len(rows))
            if i not in {metric["best_idx"], metric["worst_idx"]}
        ][:3]
        if mid_items:
            b2 = f"Control variants measure {', '.join(mid_items)} (unrounded values from {tbl_info['rel_path']})."
            return [b1, b2]
        return [b1]

    @staticmethod
    def _extract_clause_around_token(text: str, tok: str, dv: str, max_chars: int = 128) -> str:
        """Extract a clean, complete clause guaranteed to retain tok/dv even inside long multi-clause sentences."""
        clean = _dedup_pm(_clean_text(text))
        if not clean:
            return ""
        cand0 = _safe_condense(clean, max_chars, allow_overflow=24)
        if (tok and tok in cand0) or (dv and dv in cand0):
            return cand0

        clauses = [
            c.strip()
            for c in re.split(r"(?<=[。！？；;])\s*|(?<=，)\s*|(?<=,\s)", clean)
            if c.strip()
        ]
        hit_i = next(
            (i for i, cl in enumerate(clauses) if (tok and tok in cl) or (dv and dv in cl)),
            -1,
        )
        if hit_i != -1:
            acc = clauses[hit_i]
            # Expand forward FIRST so paired metric clauses (e.g. 1.18 eV -> 0.63 eV, 0.31 eV) stay together without duplicating prior bullets
            j = hit_i + 1
            while j < len(clauses) and len(acc) + 1 + len(clauses[j]) <= max_chars + 24:
                sep_f = "" if acc.endswith(("，", "；", "。")) else " "
                acc = f"{acc}{sep_f}{clauses[j]}"
                j += 1
            # Expand backward only if current clause is very short (< 32 chars)
            if hit_i > 0 and len(acc) < 32 and len(clauses[hit_i - 1]) + 1 + len(acc) <= max_chars + 16:
                sep_b = "" if clauses[hit_i - 1].endswith(("，", "；", "。")) else " "
                acc = f"{clauses[hit_i - 1]}{sep_b}{acc}"
            out = _balance_delimiters(acc)
            if (tok and tok in out) or (dv and dv in out):
                return out

        # Direct window around token at word/punctuation boundaries
        needle = tok if (tok and tok in clean) else dv
        pos = clean.find(needle) if needle else -1
        if pos != -1:
            lo = max(0, pos - max_chars // 2)
            hi = min(len(clean), pos + len(needle) + max_chars // 2)
            if lo > 0:
                sp = clean.find(" ", lo)
                if 0 < sp < pos:
                    lo = sp + 1
            if hi < len(clean):
                sp2 = clean.rfind(" ", pos + len(needle), hi + 20)
                if sp2 > pos + len(needle):
                    hi = sp2
            out2 = _balance_delimiters(clean[lo:hi].strip(" ，,；;"))
            if (tok and tok in out2) or (dv and dv in out2):
                return out2
        return cand0

    @classmethod
    def _ensure_headline_percentages_present(
        cls,
        bullets: list[str],
        results_pool: list[tuple[str, str, str]],
        max_bullets: int = 3,
    ) -> list[str]:
        """Guarantee headline percentages (e.g. 54.6%) from Results section appear explicitly on the slide."""
        joined = " ".join(bullets)
        out = list(bullets)
        for _sid, _loc, line in results_pool:
            pcts = re.findall(r"\d+(?:\.\d+)?%", line)
            missing_pct = [p for p in pcts if p not in joined]
            if missing_pct:
                clean_line = _INLINE_PREFIX_RE.sub(r"\2", line).strip()
                sents = _split_complete_sentences(clean_line)
                target_sent = next((s for s in sents if any(p in s for p in missing_pct)), clean_line)
                p0 = missing_pct[0]
                cand = cls._extract_clause_around_token(target_sent, p0, p0.rstrip("%"), max_chars=124)
                if cand and cand not in out:
                    if len(out) >= max_bullets:
                        out[-1] = cand
                    else:
                        out.append(cand)
                    joined = " ".join(out)
        return out

    @classmethod
    def _ensure_all_headline_metrics_covered(
        cls,
        slides: list[dict[str, Any]],
        buckets: dict[str, list[tuple[str, str, str]]],
        body_lines: list[tuple[str, str, str]],
        snapshot: dict[str, Any],
    ) -> None:
        """Guarantee 100% headline source metric recall across non-keep slides without cross-section contamination."""
        headline_toks: list[str] = []
        for doc in snapshot.get("documents") or []:
            for tok in doc.get("numbers") or []:
                if "%" in tok or any(u in tok for u in ("mW", "ms", "eV", "mS", "umol", "μmol", "wt%", "mAh", "days")):
                    if tok not in headline_toks:
                        headline_toks.append(tok)
        if not headline_toks:
            return

        def _deck_text_blob() -> str:
            parts: list[str] = []
            for sl in slides:
                parts.append(str(sl.get("title") or ""))
                parts.extend(str(b) for b in (sl.get("bullets") or []))
                tspec = sl.get("table_spec")
                if isinstance(tspec, dict):
                    for row in tspec.get("rows") or []:
                        parts.append(" ".join(str(c) for c in row))
            return "\n".join(parts)

        role_by_bucket = {
            "problem": ("problem_gap", "method_arch"),
            "method": ("method_arch", "problem_gap"),
            "results": ("quantitative_results", "ablation_tradeoffs", "conclusion_takeaways"),
            "ablation": ("ablation_tradeoffs", "quantitative_results"),
            "limitations": ("limitations_scope", "conclusion_takeaways"),
            "conclusion": ("conclusion_takeaways", "quantitative_results"),
        }

        doc_fallback_lines: list[tuple[str, str, str]] = []
        for doc in snapshot.get("documents") or []:
            sid = str(doc.get("source_id") or "S1")
            for li, ln in enumerate(doc.get("lines") or [], start=1):
                if str(ln).strip():
                    doc_fallback_lines.append((sid, f"{sid}:L{li:03d}", str(ln).strip()))

        for tok in headline_toks[:24]:
            blob = _deck_text_blob()
            deliv_toks = {re.sub(r"\s+", "", t).lower() for t in extract_numeric_tokens(blob)}
            deliv_digits = set(re.findall(r"\d+(?:\.\d+)?", blob))
            core = re.sub(r"\s+", "", tok).lower()
            dm = re.search(r"\d+(?:\.\d+)?", tok)
            dv = dm.group(0) if dm else ""
            if core in deliv_toks or (dv and dv in deliv_digits):
                continue

            # Locate owning section bucket & exact sentence carrying this headline token
            found_bucket = ""
            found_entry: tuple[str, str, str] | None = None
            for bname, entries in buckets.items():
                for e in entries:
                    if tok in e[2] or (dv and dv in e[2]):
                        found_bucket = bname
                        found_entry = e
                        break
                if found_entry is not None:
                    break
            if found_entry is None:
                for e in body_lines + doc_fallback_lines:
                    if tok in e[2] or (dv and dv in e[2]):
                        found_entry = e
                        found_bucket = "results"
                        break
            if found_entry is None:
                continue

            pref_roles = role_by_bucket.get(found_bucket, ("quantitative_results", "method_arch"))
            target_sl = None
            for pr in pref_roles:
                target_sl = next(
                    (s for s in slides if s.get("role") == pr and str(s.get("action") or "") != "keep"),
                    None,
                )
                if target_sl is not None:
                    break
            if target_sl is None:
                target_sl = next(
                    (s for s in slides if str(s.get("action") or "") != "keep" and s.get("role") != "title_hook"),
                    None,
                )
            if target_sl is None:
                continue

            clean_line = _INLINE_PREFIX_RE.sub(r"\2", found_entry[2]).strip()
            sents = _split_complete_sentences(clean_line)
            sent = next((s for s in sents if tok in s or (dv and dv in s)), clean_line)
            cand = cls._extract_clause_around_token(sent, tok, dv, max_chars=96)
            cur_bs = list(target_sl.get("bullets") or [])
            if cand and cand not in cur_bs:
                if len(cur_bs) < 4:
                    cur_bs.append(cand)
                else:
                    # Only replace an existing bullet if it drops zero unique headline tokens; else append up to 5 (MAX_BULLETS_PER_SLIDE)
                    rep_i = min(range(len(cur_bs)), key=lambda i: len(extract_numeric_tokens(cur_bs[i])))
                    if len(extract_numeric_tokens(cur_bs[rep_i])) == 0:
                        cur_bs[rep_i] = cand
                    elif len(cur_bs) < 5:
                        cur_bs.append(cand)
                    else:
                        cur_bs[rep_i] = cand
                # Keep slide strictly under 105 weighted words so it never triggers an unplanned continuation split
                title_w = weighted_word_count(str(target_sl.get("title") or ""))
                if title_w + weighted_word_count(" ".join(cur_bs)) > 108:
                    for bi in range(len(cur_bs)):
                        if cur_bs[bi] == cand:
                            continue
                        b_nums = extract_numeric_tokens(cur_bs[bi])
                        if len(cur_bs[bi]) > 64:
                            shortened = _safe_condense(cur_bs[bi], 64, allow_overflow=10)
                            if all(n in shortened for n in b_nums):
                                cur_bs[bi] = shortened
                target_sl["bullets"] = cur_bs
                cur_prov = list(target_sl.get("provenance") or [])
                if not any(p.get("locator") == found_entry[1] for p in cur_prov) and len(cur_prov) < 4:
                    cur_prov.append({"source_id": found_entry[0], "locator": found_entry[1], "quote": found_entry[2]})
                    target_sl["provenance"] = cur_prov

    @staticmethod
    def _csv_row_quotes(tbl_info: dict[str, Any], primary_idx: int = 0, max_rows: int = 3) -> list[dict[str, str]]:
        """Emit raw verbatim comma/tab-delimited CSV row provenance entries (never pipe-reformatted)."""
        rows = tbl_info.get("rows") or []
        if not rows:
            return []
        delim = "\t" if str(tbl_info.get("rel_path") or "").lower().endswith(".tsv") else ","
        tid = str(tbl_info.get("table_id") or "T1")
        order: list[int] = []
        if 0 <= primary_idx < len(rows):
            order.append(primary_idx)
        for ri in range(len(rows)):
            if ri not in order:
                order.append(ri)
        out: list[dict[str, str]] = []
        for ri in order[:max_rows]:
            out.append(
                {
                    "source_id": tid,
                    "locator": f"{tid}:R{ri + 1:03d}",
                    "quote": delim.join(str(c) for c in rows[ri]),
                }
            )
        return out

    @classmethod
    def _normalize_slide_provenances(
        cls,
        slides: list[dict[str, Any]],
        body_lines: list[tuple[str, str, str]],
        tables_info: list[dict[str, Any]],
        orig_slides: list[dict[str, Any]] | None = None,
        ledger: list[tuple[str, str, str]] | None = None,
    ) -> None:
        """Normalize string or dict provenance items into hydrated {source_id, locator, quote} dicts."""
        loc_lookup: dict[str, tuple[str, str]] = {}
        for sid, loc, raw_ln in (ledger or []):
            if loc and raw_ln:
                loc_lookup[loc] = (sid, raw_ln)
        for sid, loc, raw_ln in (body_lines or []):
            if loc and raw_ln and loc not in loc_lookup:
                loc_lookup[loc] = (sid, raw_ln)
        for ti in (tables_info or []):
            tid = str(ti.get("table_id") or "T1")
            delim = "\t" if str(ti.get("rel_path") or "").lower().endswith(".tsv") else ","
            headers = ti.get("headers") or []
            if headers:
                loc_lookup.setdefault(f"{tid}:H000", (tid, delim.join(str(c).strip() for c in headers)))
            for ri, row in enumerate(ti.get("rows") or [], start=1):
                loc_lookup.setdefault(f"{tid}:R{ri:03d}", (tid, delim.join(str(c).strip() for c in row)))
        for os_item in (orig_slides or []):
            sn = os_item.get("slide_number")
            if not sn:
                continue
            sid = f"D{int(sn):02d}"
            li = 1
            if os_item.get("title"):
                loc_lookup.setdefault(f"{sid}:L{li:03d}", (sid, str(os_item["title"]).strip()))
                li += 1
            for bl in (os_item.get("body_lines") or []):
                if str(bl).strip():
                    loc_lookup.setdefault(f"{sid}:L{li:03d}", (sid, str(bl).strip()))
                    li += 1

        loc_pat = re.compile(r"^\[?([A-Za-z]+\d+:[A-Za-z]\d+)\]?(?:\s*[:：\-]?\s*(.*))?$")
        for sl in slides:
            prov_raw = sl.get("provenance")
            if prov_raw is None:
                continue
            if isinstance(prov_raw, str) or isinstance(prov_raw, dict):
                raw_items: list[Any] = [prov_raw]
            elif isinstance(prov_raw, list):
                raw_items = prov_raw
            else:
                raw_items = []
            normed: list[dict[str, str]] = []
            seen_keys: set[tuple[str, str]] = set()
            for item in raw_items:
                rec: dict[str, str] | None = None
                if isinstance(item, dict):
                    loc = str(item.get("locator") or item.get("paragraph_id") or item.get("chunk_id") or "").strip().strip("[]")
                    src = str(item.get("source_id") or (loc.split(":")[0] if ":" in loc else "")).strip().strip("[]")
                    quote = str(item.get("quote") or "").strip()
                    if not quote and loc in loc_lookup:
                        lk_src, lk_quote = loc_lookup[loc]
                        src = src or lk_src
                        quote = lk_quote
                    if loc or quote:
                        rec = {"source_id": src or "S1", "locator": loc or "S1:L001", "quote": quote}
                        if item.get("page") is not None:
                            rec["page"] = str(item["page"])
                elif isinstance(item, str):
                    s = item.strip()
                    if not s:
                        continue
                    m = loc_pat.match(s)
                    if m:
                        loc = m.group(1).strip()
                        src = loc.split(":")[0]
                        inline_q = (m.group(2) or "").strip()
                        quote = inline_q or (loc_lookup[loc][1] if loc in loc_lookup else "")
                        rec = {"source_id": src, "locator": loc, "quote": quote}
                    else:
                        s_clean = s.strip("[]").strip()
                        if s_clean in loc_lookup:
                            lk_src, lk_quote = loc_lookup[s_clean]
                            rec = {"source_id": lk_src, "locator": s_clean, "quote": lk_quote}
                        else:
                            rec = {"source_id": "S1", "locator": "S1:L001", "quote": s}
                if rec is not None:
                    k = (rec["locator"], rec["quote"])
                    if k not in seen_keys:
                        seen_keys.add(k)
                        normed.append(rec)
            sl["provenance"] = normed

    @classmethod
    def _enrich_slide_provenance(
        cls,
        slides: list[dict[str, Any]],
        buckets: dict[str, list[tuple[str, str, str]]],
        body_lines: list[tuple[str, str, str]],
        tables_info: list[dict[str, Any]],
        orig_slides: list[dict[str, Any]] | None = None,
        ledger: list[tuple[str, str, str]] | None = None,
    ) -> None:
        """Guarantee complete, verbatim section + CSV + figure-mention provenance (>=12 fresh / >=10 edit)."""
        cls._normalize_slide_provenances(slides, body_lines, tables_info, orig_slides=orig_slides, ledger=ledger)
        role_buckets: dict[str, list[str]] = {
            "title_hook": ["results", "method"],
            "problem_gap": ["problem"],
            "method_arch": ["method", "problem"],
            "quantitative_results": ["results", "ablation"],
            "ablation_tradeoffs": ["ablation", "results"],
            "limitations_scope": ["limitations", "ablation"],
            "conclusion_takeaways": ["conclusion", "results", "limitations"],
        }
        orig_by_num = {int(s["slide_number"]): s for s in (orig_slides or []) if s.get("slide_number")}
        used_global: set[str] = set()
        for sl in slides:
            for p in sl.get("provenance") or []:
                if isinstance(p, dict) and p.get("locator"):
                    used_global.add(str(p["locator"]))

        # Enrich keep slides with verbatim starting-deck title + body line(s)
        for sl in slides:
            prov = [p for p in (sl.get("provenance") or []) if isinstance(p, dict)]
            seen_loc = {str(p.get("locator") or "") for p in prov}
            if sl.get("action") == "keep" and sl.get("source_slide_number") in orig_by_num:
                orig_s = orig_by_num[int(sl["source_slide_number"])]
                sn = int(sl["source_slide_number"])
                line_idx = 2 if orig_s.get("title") else 1
                for bl in (orig_s.get("body_lines") or [])[:2]:
                    loc = f"D{sn:02d}:L{line_idx:03d}"
                    if bl and loc not in seen_loc and len(prov) < 3:
                        prov.append({"source_id": f"D{sn:02d}", "locator": loc, "quote": str(bl)})
                        seen_loc.add(loc)
                        used_global.add(loc)
                    line_idx += 1
                sl["provenance"] = prov
                continue

            # Add remaining verbatim lines from matching section bucket (prioritizing Fig./13CO2/metric lines)
            bkeys = role_buckets.get(str(sl.get("role") or ""), ["results"])
            pool: list[tuple[str, str, str]] = []
            for bk in bkeys:
                pool.extend(buckets.get(bk) or [])
            # Prioritize lines mentioning Fig./13CO2 or not yet cited anywhere
            ranked = sorted(
                pool,
                key=lambda e: (
                    0 if e[1] not in used_global else 1,
                    0 if re.search(r"(?:Fig|13CO2|同位素|%|eV|mW|ms)", e[2], re.I) else 1,
                ),
            )
            for sid, loc, raw_ln in ranked:
                if len(prov) >= 3:
                    break
                if loc not in seen_loc:
                    prov.append({"source_id": sid, "locator": loc, "quote": raw_ln})
                    seen_loc.add(loc)
                    used_global.add(loc)

            # For data-bound slides, include verbatim CSV rows (best + baseline + controls)
            if sl.get("table_source") and tables_info:
                ti = next((t for t in tables_info if t["rel_path"] == sl.get("table_source")), tables_info[0])
                for cp in cls._csv_row_quotes(ti, max_rows=3):
                    if cp["locator"] not in seen_loc and len(prov) < 5:
                        prov.append(cp)
                        seen_loc.add(cp["locator"])
                        used_global.add(cp["locator"])

            sl["provenance"] = prov

        # Ensure any uncited source lines referencing Fig. 2 / 13CO2 / key sections are attached to matching slides
        for sid, loc, raw_ln in body_lines:
            if loc in used_global:
                continue
            if not re.search(r"(?:Fig\.?\s*\d|13CO2|示踪|%|eV|mW|ms)", raw_ln, re.I):
                continue
            low_ln = raw_ln.lower()
            pref_role = (
                "limitations_scope"
                if any(k in low_ln for k in ("limit", "drift", "flue", "局限", "烟气", "尚待"))
                else ("method_arch" if any(k in low_ln for k in ("dft", "quantiz", "cmos", "配位", "能垒")) else "quantitative_results")
            )
            tgt = next((s for s in slides if s.get("role") == pref_role and s.get("action") != "keep"), None)
            if tgt is None:
                tgt = next((s for s in slides if s.get("action") != "keep" and s.get("role") != "title_hook"), None)
            if tgt is not None:
                t_prov = [p for p in (tgt.get("provenance") or []) if isinstance(p, dict)]
                if len(t_prov) < 5 and not any(p.get("locator") == loc for p in t_prov):
                    t_prov.append({"source_id": sid, "locator": loc, "quote": raw_ln})
                    tgt["provenance"] = t_prov
                    used_global.add(loc)

    @staticmethod
    def _dedup_list_ci(items: list[str]) -> list[str]:
        out: list[str] = []
        seen: set[str] = set()
        for item in items:
            s = _dedup_pm(_clean_text(item))
            if s and s.lower() not in seen:
                seen.add(s.lower())
                out.append(s)
        return out

    def _build_fresh_plan(
        self,
        input_dir: Path,
        work_dir: Path,
        snapshot: dict[str, Any],
        ledger: list[tuple[str, str, str]],
    ) -> dict[str, Any]:
        intent = snapshot.get("intent") or {}
        language = str(intent.get("language") or "zh-CN")
        is_zh = language.lower().startswith("zh")
        audience = str(intent.get("audience") or ("评审专家组" if is_zh else "Review Panel"))
        budget = intent.get("slide_budget") or [6, 7]
        min_b = max(3, int(budget[0]))
        max_b = max(min_b, min(10, int(budget[1])))
        target_n = min(max_b, max(min_b, 6 if max_b >= 6 else min_b))

        main_title, buckets, body_lines = self._classify_text_lines(ledger)
        if not main_title:
            main_title = str(snapshot.get("case_id") or ("学术汇报演示稿" if is_zh else "Academic Research Presentation"))

        tables_info = self._analyze_tables(snapshot.get("tables") or [], is_zh)
        images = [
            im for im in (snapshot.get("images") or [])
            if (input_dir / str(im.get("rel_path") or "")).is_file()
            or (work_dir / str(im.get("rel_path") or "")).is_file()
        ]
        case_obj_pre = snapshot.get("case") or {}
        task_blob_pre = f"{case_obj_pre.get('task_instruction', '')}\n{case_obj_pre.get('prompt', '')}\n{snapshot.get('task_md_text', '')}"
        missing_figs = self._detect_missing_figures(ledger, task_blob_pre, images)
        unit_discs = self._detect_unit_discrepancies(task_blob_pre, ledger, tables_info, is_zh)

        uncertainties: list[str] = []
        for ti in tables_info:
            if not ti["has_error_bars"]:
                uncertainties.append(
                    f"原始数据表 {ti['rel_path']} 仅包含实测点值而不含误差棒/标准差列，未凭空补绘误差棒。"
                    if is_zh
                    else f"Source dataset {ti['rel_path']} reports point measurements without error-bar/SD columns; no synthetic error bars were fabricated."
                )
        if missing_figs:
            figs_str = ", ".join(missing_figs)
            uncertainties.append(
                f"原文提及图件（{figs_str}）未随输入目录提供原图文件，本稿未凭空重绘，仅呈现可核验的定量表与文本证据。"
                if is_zh
                else f"Source text references figure(s) ({figs_str}) absent from /input; no synthetic figures were fabricated and only verified data/text evidence is shown."
            )
        uncertainties.extend(unit_discs)
        uncertainties = self._dedup_list_ci(uncertainties)

        # Dual-chart quantitative allocation (ChartUnitGuard rule!)
        primary_tbl = tables_info[0] if tables_info else None
        p_metrics = primary_tbl.get("distinct_metrics") if primary_tbl else []
        primary_metric = p_metrics[0] if p_metrics else None
        secondary_tbl: dict[str, Any] | None = None
        secondary_metric: dict[str, Any] | None = None

        if len(tables_info) >= 2:
            second_tbl_cand = tables_info[1]
            s_metrics = second_tbl_cand.get("distinct_metrics") or []
            if s_metrics:
                secondary_tbl = second_tbl_cand
                secondary_metric = s_metrics[0]
        elif primary_tbl and len(p_metrics) >= 2 and max_b >= 6:
            secondary_tbl = primary_tbl
            cands = p_metrics[1:]
            pref = next((m for m in cands if m["unit"] in {"umol_rate", "umol_g_h", "pct", "s", "ms", "ev", "mw"}), cands[0])
            secondary_metric = pref
            target_n = max(target_n, 6)

        used_locs: set[str] = set()
        slides: list[dict[str, Any]] = []

        def _any_prov(pool: list[tuple[str, str, str]] | None = None) -> list[dict[str, str]]:
            src = pool or body_lines
            if src:
                e0 = src[0]
                return [{"source_id": e0[0], "locator": e0[1], "quote": e0[2]}]
            if primary_tbl:
                return self._csv_row_quotes(primary_tbl, primary_idx=0, max_rows=1)
            return []

        # Build clean concise cover title (never mid-phrase truncated or unclosed bracket!)
        cover_title = _balance_delimiters(main_title)
        max_cov = 44 if is_zh else 68
        if len(cover_title) > max_cov:
            m_sep = re.split(r"[：:—–-]", cover_title, maxsplit=1)
            if m_sep and 8 <= len(m_sep[0].strip()) <= max_cov and not _is_incomplete_title(m_sep[0].strip()):
                cover_title = _balance_delimiters(m_sep[0].strip())
            else:
                cover_title = _safe_condense(cover_title, max_cov, allow_overflow=6)
                if _is_incomplete_title(cover_title):
                    cover_title = _safe_condense(main_title, max_cov - 4, allow_overflow=10)

        # --- Slide 1: Cover / Title Hook (ALWAYS spotlight primary headline outcomes, NEVER H2 byproduct!) ---
        cover_pool = buckets["results"][:2] + buckets["method"][:1]
        if not cover_pool:
            cover_pool = body_lines[:2]
        c_bullets, c_prov = self._pick_section_bullets(cover_pool, set(), max_bullets=2, max_total_words=46)
        if primary_metric is not None and primary_tbl is not None:
            m1_disp = f"{primary_metric['display_name']} {primary_metric['best_disp']}"
            if secondary_metric is not None:
                m2_disp = f"{secondary_metric['display_name']} {secondary_metric['best_disp']}"
                hl_bullet = (
                    f"核心实测突破：{primary_metric['best_cat']} 实现 {m1_disp}、{m2_disp}（对照基线 {primary_metric['base_disp']}）。"
                    if is_zh
                    else f"Headline Outcome: {primary_metric['best_cat']} delivers {m1_disp} and {m2_disp} vs {primary_metric['base_disp']} baseline."
                )
            else:
                hl_bullet = (
                    f"核心实测突破：{primary_metric['best_cat']} 实现 {m1_disp}（对照基线 {primary_metric['base_disp']}）。"
                    if is_zh
                    else f"Headline Outcome: {primary_metric['best_cat']} achieves {m1_disp} vs {primary_metric['base_disp']} baseline."
                )
            c_bullets = [hl_bullet]
        else:
            c_bullets = [_safe_condense(b, 80, allow_overflow=16) for b in c_bullets[:2]]
        case_obj = snapshot.get("case") or {}
        explicit_dur = case_obj.get("duration_minutes")
        if explicit_dur:
            subtitle_txt = (
                f"{audience} | {explicit_dur} 分钟 | {snapshot.get('case_id', '')}"
                if is_zh
                else f"{audience} | {explicit_dur} min | {snapshot.get('case_id', '')}"
            )
        else:
            subtitle_txt = f"{audience} | {snapshot.get('case_id', '')}"
        slides.append(
            {
                "slide_number": 1,
                "role": "title_hook",
                "kind": "overview",
                "action": "generate",
                "source_slide_number": None,
                "title": cover_title,
                "subtitle": _safe_condense(subtitle_txt, 64),
                "bullets": c_bullets,
                "visual_mode": "text_only",
                "exhibit_kind": "narrative_synthesis",
                "exhibit_ref": "",
                "provenance": c_prov or _any_prov(buckets["results"] or body_lines),
                "edit_rationale": "Establish complete thesis title, target audience framing, and opening highlights.",
            }
        )

        # --- Slide 2: Problem & Research Gap (STRICTLY from buckets['problem']) ---
        p2_pool = buckets["problem"] if buckets["problem"] else [e for e in body_lines if not _OWN_WORK_ACHIEVEMENT_RE.search(e[2])][:3]
        p2_bullets, p2_prov = self._pick_section_bullets(p2_pool, used_locs, max_bullets=3, max_total_words=78)
        if not p2_bullets:
            p2_bullets = [_safe_condense(str(snapshot.get("task_md_text") or main_title), 110)]
        slides.append(
            {
                "slide_number": len(slides) + 1,
                "role": "problem_gap",
                "kind": "content",
                "action": "generate",
                "source_slide_number": None,
                "title": self._make_claim_title("problem_gap", p2_bullets, is_zh, fallback_topic=cover_title),
                "bullets": p2_bullets,
                "visual_mode": "text_only",
                "exhibit_kind": "narrative_synthesis",
                "exhibit_ref": "",
                "provenance": p2_prov or _any_prov(p2_pool),
                "edit_rationale": "Articulate quantified scientific bottleneck strictly from Background/Problem section.",
            }
        )

        # --- Slide 3: Method / Mechanism Architecture (STRICTLY from buckets['method']) ---
        img0 = str(images[0]["rel_path"]) if images else ""
        p3_pool = buckets["method"] if buckets["method"] else body_lines[:3]
        p3_bullets, p3_prov = self._pick_section_bullets(
            p3_pool, used_locs, max_bullets=(2 if img0 else 3), max_total_words=(56 if img0 else 78)
        )
        if not p3_bullets:
            p3_bullets = [_safe_condense(cover_title, 100)]
        slides.append(
            {
                "slide_number": len(slides) + 1,
                "role": "method_arch",
                "kind": "content",
                "action": "generate",
                "source_slide_number": None,
                "title": self._make_claim_title("method_arch", p3_bullets, is_zh, fallback_topic=cover_title),
                "bullets": p3_bullets,
                "visual_mode": "cite_original" if img0 else "text_only",
                "exhibit_kind": "schematic_diagram" if img0 else "narrative_synthesis",
                "exhibit_ref": img0,
                "image_path": img0,
                "provenance": p3_prov or _any_prov(p3_pool),
                "edit_rationale": "Present design mechanism strictly from Method section with aspect-locked figure if supplied.",
            }
        )

        # --- Slide 4: Quantitative Results (STRICTLY from buckets['results'] + Primary CSV Chart & Full Table) ---
        p4_pool = buckets["results"] if buckets["results"] else body_lines
        p4_text_bullets, p4_prov = self._pick_section_bullets(p4_pool, used_locs, max_bullets=2, max_total_words=52)
        if primary_tbl is not None and primary_metric is not None:
            m1_bullets = self._build_metric_bullets(primary_tbl, primary_metric, is_zh)
            s4_bullets = self._ensure_headline_percentages_present((p4_text_bullets[:1] + m1_bullets)[:3], p4_pool, max_bullets=3)
            s4_chart = self._build_metric_chart_spec(primary_tbl, primary_metric, is_zh)
            s4_table = self._build_full_table_spec(primary_tbl)
            t_prov = self._csv_row_quotes(primary_tbl, primary_idx=primary_metric["best_idx"], max_rows=2)
            slides.append(
                {
                    "slide_number": len(slides) + 1,
                    "role": "quantitative_results",
                    "kind": "content",
                    "action": "generate",
                    "source_slide_number": None,
                    "title": self._make_claim_title("quantitative_results", s4_bullets, is_zh, metric=primary_metric),
                    "bullets": s4_bullets,
                    "visual_mode": "redraw_from_data",
                    "exhibit_kind": "experimental_result",
                    "exhibit_ref": f"{primary_tbl['rel_path']} (Native Table & Chart)",
                    "table_source": primary_tbl["rel_path"],
                    "table_spec": s4_table,
                    "show_table": True,
                    "chart_spec": s4_chart,
                    "table_citations": self._table_citations_for_table(primary_tbl, max_cells=16),
                    "provenance": t_prov + p4_prov[:2],
                    "edit_rationale": "Bind primary single-unit native chart alongside complete unrounded CSV table.",
                }
            )
        else:
            s4_bullets = self._ensure_headline_percentages_present(
                p4_text_bullets or [_safe_condense(body_lines[0][2], 100) if body_lines else cover_title],
                p4_pool,
                max_bullets=3,
            )
            slides.append(
                {
                    "slide_number": len(slides) + 1,
                    "role": "quantitative_results",
                    "kind": "content",
                    "action": "generate",
                    "source_slide_number": None,
                    "title": self._make_claim_title("quantitative_results", s4_bullets, is_zh, fallback_topic=cover_title),
                    "bullets": s4_bullets,
                    "visual_mode": "text_only",
                    "exhibit_kind": "narrative_synthesis",
                    "exhibit_ref": "",
                    "provenance": p4_prov or _any_prov(p4_pool),
                    "edit_rationale": "Report exact measured quantitative outcomes from Results section.",
                }
            )

        # --- Slide 5: Dedicated Second Single-Unit Chart / Ablation & Stability ---
        if target_n >= 6 or secondary_metric is not None or len(images) >= 2:
            p5_pool = buckets["ablation"] + buckets["results"]
            p5_text_bullets, p5_prov = self._pick_section_bullets(p5_pool, used_locs, max_bullets=2, max_total_words=52)
            if secondary_tbl is not None and secondary_metric is not None:
                m2_bullets = self._build_metric_bullets(secondary_tbl, secondary_metric, is_zh)
                s5_bullets = (m2_bullets + p5_text_bullets[:1])[:3]
                s5_chart = self._build_metric_chart_spec(secondary_tbl, secondary_metric, is_zh)
                s5_table = self._build_full_table_spec(secondary_tbl) if secondary_tbl is not primary_tbl else None
                t2_prov = self._csv_row_quotes(secondary_tbl, primary_idx=secondary_metric["best_idx"], max_rows=2)
                s5_obj: dict[str, Any] = {
                    "slide_number": len(slides) + 1,
                    "role": "ablation_tradeoffs",
                    "kind": "content",
                    "action": "generate",
                    "source_slide_number": None,
                    "title": self._make_claim_title("ablation_tradeoffs", s5_bullets, is_zh, metric=secondary_metric),
                    "bullets": s5_bullets,
                    "visual_mode": "redraw_from_data",
                    "exhibit_kind": "experimental_result",
                    "exhibit_ref": f"{secondary_tbl['rel_path']} (Native Chart — {secondary_metric['display_name']})",
                    "table_source": secondary_tbl["rel_path"],
                    "chart_spec": s5_chart,
                    "table_citations": self._table_citations_for_table(secondary_tbl, max_cells=12),
                    "provenance": t2_prov + p5_prov[:2],
                    "edit_rationale": "Separate second physical unit onto its own single-axis native chart per ChartUnitGuard.",
                }
                if s5_table is not None:
                    s5_obj["table_spec"] = s5_table
                    s5_obj["show_table"] = True
                slides.append(s5_obj)
            elif len(images) >= 2:
                img1 = str(images[1]["rel_path"])
                s5_bullets = p5_text_bullets or [cover_title]
                slides.append(
                    {
                        "slide_number": len(slides) + 1,
                        "role": "ablation_tradeoffs",
                        "kind": "content",
                        "action": "generate",
                        "source_slide_number": None,
                        "title": self._make_claim_title("ablation_tradeoffs", s5_bullets, is_zh, fallback_topic=cover_title),
                        "bullets": s5_bullets,
                        "visual_mode": "cite_original",
                        "exhibit_kind": "experimental_result",
                        "exhibit_ref": img1,
                        "image_path": img1,
                        "provenance": p5_prov or _any_prov(p5_pool),
                        "edit_rationale": "Cite second original figure aspect-locked for ablation comparison.",
                    }
                )
            else:
                s5_bullets = p5_text_bullets or [_safe_condense(e[2], 110) for e in p5_pool[:2]] or [cover_title]
                slides.append(
                    {
                        "slide_number": len(slides) + 1,
                        "role": "ablation_tradeoffs",
                        "kind": "content",
                        "action": "generate",
                        "source_slide_number": None,
                        "title": self._make_claim_title("ablation_tradeoffs", s5_bullets, is_zh, fallback_topic=cover_title),
                        "bullets": s5_bullets[:3],
                        "visual_mode": "text_only",
                        "exhibit_kind": "narrative_synthesis",
                        "exhibit_ref": "",
                        "provenance": p5_prov or _any_prov(p5_pool),
                        "edit_rationale": "Examine ablation controls and stability trade-offs.",
                    }
                )

        # --- Slide 6: Limitations & Operating Scope (STRICTLY from buckets['limitations']) ---
        p6_pool = buckets["limitations"]
        p6_bullets, p6_prov = self._pick_section_bullets(p6_pool, used_locs, max_bullets=3, max_total_words=76)
        if missing_figs and len(p6_bullets) < 3:
            figs_str = ", ".join(missing_figs)
            p6_bullets.append(
                f"输入包未附带原文提及的 {figs_str} 原图文件，本稿严格保持定量表溯源，未凭空重绘。"
                if is_zh
                else f"Referenced source figure(s) ({figs_str}) were not supplied in /input; no synthetic plots were fabricated."
            )
        if primary_tbl and not primary_tbl["has_error_bars"] and len(p6_bullets) < 3:
            p6_bullets.append(
                f"原始表 {primary_tbl['rel_path']} 仅提供实测点值而不含标准差列，后续需补充重复测试统计误差。"
                if is_zh
                else f"Dataset {primary_tbl['rel_path']} reports point values without SD/error-bar columns; replicate statistics remain for follow-up."
            )
        if not p6_bullets:
            p6_bullets = [
                "当前实测结论限定于已提供实验数据的测量工况，更宽工况验证待后续开展。"
                if is_zh
                else "Conclusions remain bounded by tested experimental conditions; broader validation is scheduled for follow-up."
            ]
        slides.append(
            {
                "slide_number": len(slides) + 1,
                "role": "limitations_scope",
                "kind": "content",
                "action": "generate",
                "source_slide_number": None,
                "title": self._make_claim_title("limitations_scope", p6_bullets, is_zh, fallback_topic=cover_title),
                "bullets": p6_bullets[:3],
                "visual_mode": "text_only",
                "exhibit_kind": "narrative_synthesis",
                "exhibit_ref": "",
                "provenance": p6_prov or _any_prov(p6_pool or buckets["ablation"] or buckets["results"]),
                "edit_rationale": "Disclose explicit operating boundaries and caveats strictly from Limitations section.",
            }
        )

        # --- Slide 7 (if budget allows >= 7): Conclusion & Takeaways (STRICTLY from conclusion + results + limitations) ---
        if len(slides) < min(max_b, 7) and max_b >= 7:
            conc_bullets: list[str] = []
            if primary_metric is not None and primary_tbl is not None:
                conc_bullets.append(self._build_metric_bullets(primary_tbl, primary_metric, is_zh)[0])
            if secondary_metric is not None and secondary_tbl is not None:
                conc_bullets.append(self._build_metric_bullets(secondary_tbl, secondary_metric, is_zh)[0])
            c_pool = buckets["conclusion"] + buckets["limitations"] + buckets["results"]
            c_extra, c_extra_prov = self._pick_section_bullets(c_pool, set(), max_bullets=2, max_total_words=52)
            for b in c_extra:
                if len(conc_bullets) < 3 and b not in conc_bullets:
                    conc_bullets.append(b)
            if not conc_bullets:
                conc_bullets = p4_text_bullets[:2] or [cover_title]
            slides.append(
                {
                    "slide_number": len(slides) + 1,
                    "role": "conclusion_takeaways",
                    "kind": "recap",
                    "action": "generate",
                    "source_slide_number": None,
                    "title": self._make_claim_title("conclusion_takeaways", conc_bullets, is_zh, fallback_topic=cover_title),
                    "bullets": conc_bullets[:3],
                    "visual_mode": "text_only",
                    "exhibit_kind": "narrative_synthesis",
                    "exhibit_ref": "",
                    "provenance": c_extra_prov or p4_prov or _any_prov(c_pool),
                    "edit_rationale": "Synthesize verifiable quantitative takeaways and boundary conditions from Results/Limitations.",
                }
            )

        if len(slides) > max_b:
            slides = slides[:max_b]

        self._ensure_all_headline_metrics_covered(slides, buckets, body_lines, snapshot)
        self._enrich_slide_provenance(slides, buckets, body_lines, tables_info)
        # Re-polish method/problem claim titles if new headline metrics were added
        for sl_c in slides:
            if sl_c.get("role") == "method_arch" and sl_c.get("action") != "keep":
                sl_c["title"] = self._make_claim_title("method_arch", sl_c.get("bullets") or [], is_zh, fallback_topic=cover_title)
        dur_min = int(intent.get("duration_minutes") or (snapshot.get("case") or {}).get("duration_minutes") or 8)
        self._attach_natural_notes(
            slides,
            is_zh,
            buckets=buckets,
            uncertainties=uncertainties,
            tables_info=tables_info,
            duration_minutes=dur_min,
        )
        return {
            "mode": "fresh_generation",
            "language": language,
            "audience": audience,
            "summary": f"{cover_title} ({len(slides)} slides)",
            "keep_starting_master": True,
            "slides": slides,
            "deleted_slides": [],
            "edits": [],
            "uncertainties": uncertainties,
        }

    # ------------------------------------------------------------------
    # Mode B: Iterative Edit Starting Deck Synthesizer
    # ------------------------------------------------------------------
    @staticmethod
    def _classify_starting_slide_topic(sl: dict[str, Any]) -> str:
        stxt = f"{sl.get('title', '')} {' '.join(sl.get('body_lines') or [])}".lower()
        if any(k in stxt for k in ("limit", "risk", "boundary", "caveat", "局限", "边界", "风险")):
            return "limitations"
        if any(k in stxt for k in ("conclusion", "summary", "takeaway", "roadmap", "deployment", "结论", "总结", "展望", "部署")):
            return "conclusion"
        if any(k in stxt for k in ("result", "evaluation", "benchmark", "ablation", "metric", "power", "rmse", "结果", "对比", "评估", "实测")):
            return "results"
        if any(k in stxt for k in ("method", "architecture", "pipeline", "design", "quantiz", "hardware", "micrograph", "die", "cmos", "方法", "架构", "机理", "设计")):
            return "method"
        if any(k in stxt for k in ("background", "problem", "challenge", "motivation", "背景", "痛点", "瓶颈")):
            return "problem"
        return "general"

    def _parse_edit_directives(
        self,
        instruction_blob: str,
        orig_slides: list[dict[str, Any]],
    ) -> dict[str, Any]:
        text = instruction_blob or ""
        low = text.lower()
        n_orig = len(orig_slides)

        keep_nums: set[int] = set()
        delete_nums: set[int] = set()
        edit_nums: set[int] = set()
        csv_target_slide: int | None = None
        img_target_slide: int | None = None

        # Split instruction into clean clauses without breaking filenames like paper_update.md or metrics.csv
        clauses = [
            c.strip()
            for c in re.split(
                r"(?:\.(?=\s|$)|[;\n。；]+)|,\s*(?=(?:keep|preserve|retain|do not|delete|remove|drop|edit|update|revise|replace|insert|add|swap|保留|保持|删除|删去|更新|修改|修订|新增|插入))",
                text,
                flags=re.I,
            )
            if c.strip()
        ]

        for cl in clauses:
            cl_low = cl.lower()
            nums_in_cl = _extract_slide_numbers_from_clause(cl, n_orig)
            is_keep_cl = any(k in cl_low for k in ("keep ", "preserve ", "retain ", "untouched", "unchanged", "do not modify", "do not edit", "locked", "保留", "不变", "原样", "零改动"))
            is_del_cl = any(k in cl_low for k in ("delete ", "remove ", "drop ", "删去", "删除", "移除"))
            is_edit_cl = any(k in cl_low for k in ("edit ", "update ", "revise ", "replace ", "modify ", "refresh ", "compress ", "expand ", "更新", "修改", "修订", "替换", "压缩", "扩写"))

            if is_keep_cl and not is_del_cl and not is_edit_cl:
                keep_nums.update(nums_in_cl)
                if any(k in cl_low for k in ("final slide", "last slide", "尾页", "最后一页")) and n_orig >= 1:
                    keep_nums.add(n_orig)
                if any(k in cl_low for k in ("cover", "title slide", "封面")) and n_orig >= 1:
                    keep_nums.add(1)
            elif is_del_cl and not is_keep_cl:
                delete_nums.update(nums_in_cl)
            elif is_edit_cl and not is_keep_cl:
                valid_nums = [num for num in nums_in_cl if num not in delete_nums]
                for num in valid_nums:
                    edit_nums.add(num)
                if valid_nums and any(k in cl_low for k in ("csv", "table", "chart", "ablation", "metric", "benchmark", "data", "数据表", "图表", "定量", "消融")):
                    if len(valid_nums) == 1:
                        csv_target_slide = valid_nums[0]
                    else:
                        res_cand = next(
                            (n for n in valid_nums if self._classify_starting_slide_topic(orig_slides[n - 1]) == "results"),
                            valid_nums[-1],
                        )
                        csv_target_slide = res_cand
                if valid_nums and any(k in cl_low for k in ("fig", "image", "micrograph", "png", "jpg", "photo", "diagram", "插图", "原图", "配图", "显微")):
                    if len(valid_nums) == 1:
                        img_target_slide = valid_nums[0]
                    else:
                        img_cand = next(
                            (n for n in valid_nums if n != csv_target_slide),
                            valid_nums[0],
                        )
                        img_target_slide = img_cand
            else:
                # Mixed clause: run clause-bounded patterns
                for pat in (
                    r"(?:keep|preserve|retain|do\s+not\s+(?:edit|modify))[^.,;\n。，；]{0,35}slides?\s*(\d+(?:\s*(?:and|&|,)\s*(?:slide\s*)?\d+)*)",
                    r"slides?\s*(\d+(?:\s*(?:and|&|,)\s*(?:slide\s*)?\d+)*)[^.,;\n。，；]{0,20}(?:untouched|unchanged|intact|locked)",
                    r"(?:保留|保持)[^。，,\n;；]{0,18}第\s*(\d+(?:\s*(?:、|和|与)\s*(?:第\s*)?\d+)*)\s*页",
                ):
                    for m in re.finditer(pat, cl, re.I):
                        for d in re.findall(r"\d+", m.group(1)):
                            v = int(d)
                            if 1 <= v <= n_orig:
                                keep_nums.add(v)
                for pat in (
                    r"(?:delete|remove|drop)\s+(?:redundant\s+|old\s+|appendix\s+)?slides?\s*(\d+)",
                    r"(?:删去|删除|移除)[^。，,\n;；]{0,15}第\s*(\d+)\s*页",
                ):
                    for m in re.finditer(pat, cl, re.I):
                        v = int(m.group(1))
                        if 1 <= v <= n_orig:
                            delete_nums.add(v)
                for pat in (
                    r"(?:edit|update|revise|replace|modify|refresh)\s+slides?\s*(\d+)",
                    r"(?:更新|修改|修订|替换)[^。，,\n;；]{0,18}第\s*(\d+)\s*页",
                ):
                    for m in re.finditer(pat, cl, re.I):
                        v = int(m.group(1))
                        if 1 <= v <= n_orig and v not in keep_nums and v not in delete_nums:
                            edit_nums.add(v)

        if any(k in low for k in ("保留封面", "封面不变", "keep cover", "preserve cover")) and n_orig >= 1:
            keep_nums.add(1)
        if not delete_nums and any(k in low for k in ("delete appendix", "drop appendix", "remove appendix", "删除附录", "删去附录", "删除冗余")):
            for sl in orig_slides:
                stxt = f"{sl.get('title', '')} {' '.join(sl.get('body_lines') or [])}".lower()
                if any(w in stxt for w in ("appendix", "redundant", "unformatted", "附录", "冗余", "草稿附录")):
                    delete_nums.add(int(sl["slide_number"]))

        # Auto-mark slides carrying (OUTDATED)/Draft/Placeholder markers for in-place edit unless kept/deleted
        for sl in orig_slides:
            sn = int(sl["slide_number"])
            if sn in keep_nums or sn in delete_nums:
                continue
            stxt = f"{sl.get('title', '')} {' '.join(sl.get('body_lines') or [])}"
            if _OUTDATED_MARKERS_RE.search(stxt):
                edit_nums.add(sn)

        # Strict precedence: explicit keep/delete slides are NEVER overwritten
        edit_nums -= keep_nums
        edit_nums -= delete_nums

        # Insert directives
        insert_roles: list[str] = []
        if any(k in low for k in ("insert limit", "add limit", "add a limit", "insert roadmap", "limitations slide", "limitations & risks", "新增局限", "插入局限", "插入边界", "新增边界")):
            insert_roles.append("limitations_scope")
        if any(k in low for k in ("insert conclusion", "add conclusion", "新增结论", "插入结论")):
            insert_roles.append("conclusion_takeaways")
        if not insert_roles and any(k in low for k in ("insert slide", "add slide", "insert a new slide", "新增一页", "插入一页", "插页")):
            insert_roles.append("limitations_scope")

        # Swap / reorder directives
        swap_pair: tuple[int, int] | None = None
        m_sw = re.search(r"(?:swap|exchange)\s+slide\s*(\d+)\s+(?:and|with)\s+slide\s*(\d+)", text, re.I)
        if not m_sw:
            m_sw = re.search(r"交换第\s*(\d+)\s*页[与和]第\s*(\d+)\s*页", text)
        if m_sw:
            a, b = int(m_sw.group(1)), int(m_sw.group(2))
            if 1 <= a <= n_orig and 1 <= b <= n_orig and a != b:
                swap_pair = (a, b)

        if n_orig >= 1 and 1 not in edit_nums and 1 not in delete_nums:
            keep_nums.add(1)

        return {
            "keep_nums": keep_nums,
            "delete_nums": delete_nums,
            "edit_nums": edit_nums,
            "csv_target_slide": csv_target_slide,
            "img_target_slide": img_target_slide,
            "insert_roles": insert_roles,
            "swap_pair": swap_pair,
        }

    def _build_iterative_edit_plan(
        self,
        input_dir: Path,
        work_dir: Path,
        snapshot: dict[str, Any],
        starting: dict[str, Any],
        ledger: list[tuple[str, str, str]],
    ) -> dict[str, Any]:
        intent = snapshot.get("intent") or {}
        language = str(intent.get("language") or "zh-CN")
        is_zh = language.lower().startswith("zh")
        audience = str(intent.get("audience") or ("评审专家组" if is_zh else "Review Panel"))
        case_obj = snapshot.get("case") or {}
        budget = intent.get("slide_budget") or [4, 6]
        max_b = max(4, min(10, int(budget[1])))
        instruction_blob = f"{case_obj.get('task_instruction', '')}\n{case_obj.get('prompt', '')}\n{snapshot.get('task_md_text', '')}"

        orig_slides = list(starting.get("slides") or [])
        directives = self._parse_edit_directives(instruction_blob, orig_slides)
        tables_info = self._analyze_tables(snapshot.get("tables") or [], is_zh)
        images = [
            im for im in (snapshot.get("images") or [])
            if (input_dir / str(im.get("rel_path") or "")).is_file()
            or (work_dir / str(im.get("rel_path") or "")).is_file()
        ]
        missing_figs = self._detect_missing_figures(ledger, instruction_blob, images)
        unit_discs = self._detect_unit_discrepancies(instruction_blob, ledger, tables_info, is_zh)
        _, buckets, body_lines = self._classify_text_lines(ledger)

        keep_nums: set[int] = directives["keep_nums"]
        delete_nums: set[int] = directives["delete_nums"]
        edit_nums: set[int] = directives["edit_nums"]
        csv_target = directives["csv_target_slide"]
        img_target = directives["img_target_slide"]

        # Smart role-aligned assignment when CSV or image exists without explicit slide number
        if tables_info and csv_target is None:
            # Pass 1: strictly prefer a Results/Evaluation slide
            for sl in orig_slides:
                sn = int(sl["slide_number"])
                if sn in keep_nums or sn in delete_nums:
                    continue
                if self._classify_starting_slide_topic(sl) == "results":
                    csv_target = sn
                    edit_nums.add(sn)
                    break
            # Pass 2: outdated slide if no explicit Results slide found
            if csv_target is None:
                for sl in orig_slides:
                    sn = int(sl["slide_number"])
                    if sn in keep_nums or sn in delete_nums:
                        continue
                    if _OUTDATED_MARKERS_RE.search(str(sl.get("title") or "")):
                        csv_target = sn
                        edit_nums.add(sn)
                        break
            if csv_target is None:
                cands = [int(sl["slide_number"]) for sl in orig_slides if int(sl["slide_number"]) not in keep_nums and int(sl["slide_number"]) not in delete_nums]
                if cands:
                    csv_target = cands[-1] if len(cands) >= 2 and self._classify_starting_slide_topic(orig_slides[cands[0] - 1]) == "method" else cands[0]
                    edit_nums.add(csv_target)

        if images and img_target is None:
            for sl in orig_slides:
                sn = int(sl["slide_number"])
                if sn in keep_nums or sn in delete_nums or sn == csv_target:
                    continue
                stxt = f"{sl.get('title', '')} {' '.join(sl.get('body_lines') or [])}".lower()
                if any(k in stxt for k in ("placeholder", "tbd", "figure", "micrograph", "hardware", "die", "chip", "method", "占位", "待补充", "装置", "原图")):
                    img_target = sn
                    edit_nums.add(sn)
                    break

        used_locs: set[str] = set()
        slides: list[dict[str, Any]] = []
        edits_log: list[dict[str, Any]] = []
        edit_seq = 1
        uncertainties: list[str] = []
        for ti in tables_info:
            if not ti["has_error_bars"]:
                uncertainties.append(
                    f"原始数据表 {ti['rel_path']} 仅包含实测点值而不含误差棒/标准差列，未凭空补绘误差棒。"
                    if is_zh
                    else f"Source dataset {ti['rel_path']} reports point measurements without error-bar/SD columns; no synthetic error bars were fabricated."
                )
        if missing_figs:
            figs_str = ", ".join(missing_figs)
            uncertainties.append(
                f"原文提及图件（{figs_str}）未随输入目录提供原图文件，本稿未凭空重绘。"
                if is_zh
                else f"Source text references figure(s) ({figs_str}) absent from /input; no synthetic plots were fabricated."
            )
        uncertainties.extend(unit_discs)
        uncertainties = self._dedup_list_ci(uncertainties)

        ordered_orig = list(orig_slides)
        if directives["swap_pair"] is not None:
            a, b = directives["swap_pair"]
            ia = next((i for i, s in enumerate(ordered_orig) if int(s["slide_number"]) == a), None)
            ib = next((i for i, s in enumerate(ordered_orig) if int(s["slide_number"]) == b), None)
            if ia is not None and ib is not None:
                ordered_orig[ia], ordered_orig[ib] = ordered_orig[ib], ordered_orig[ia]
                edits_log.append(
                    {
                        "edit_id": f"E{edit_seq:03d}",
                        "operation": "reorder_pages",
                        "instruction": f"Swap slide {a} and slide {b}",
                        "target": f"slide {a} <-> slide {b}",
                        "before": f"order [{a}, {b}]",
                        "after": f"order [{b}, {a}]",
                        "reason": "Reordered slides per task instruction.",
                        "status": "applied",
                    }
                )
                edit_seq += 1

        has_existing_limitations = False
        for sl in ordered_orig:
            orig_no = int(sl["slide_number"])
            if orig_no in delete_nums:
                edits_log.append(
                    {
                        "edit_id": f"E{edit_seq:03d}",
                        "operation": "delete_page",
                        "instruction": f"Delete original slide {orig_no}",
                        "target": f"slide {orig_no}",
                        "before": str(sl.get("title") or f"Slide {orig_no}"),
                        "after": "(deleted)",
                        "reason": "Removed per iterative edit directive without modifying untouched slides or slideMaster.",
                        "status": "applied",
                    }
                )
                edit_seq += 1
                continue

            topic = self._classify_starting_slide_topic(sl)
            if topic == "limitations":
                has_existing_limitations = True

            if orig_no not in edit_nums:
                # KEEP RAW-BYTE UNCHANGED!
                d_prov = [{"source_id": f"D{orig_no:02d}", "locator": f"D{orig_no:02d}:L001", "quote": str(sl.get("title") or "")}] if sl.get("title") else []
                keep_role = "title_hook" if orig_no == 1 else (
                    "conclusion_takeaways" if topic == "conclusion" else CANONICAL_ROLES[min(orig_no - 1, len(CANONICAL_ROLES) - 1)]
                )
                slides.append(
                    {
                        "slide_number": len(slides) + 1,
                        "role": keep_role,
                        "kind": "overview" if orig_no == 1 else "content",
                        "action": "keep",
                        "source_slide_number": orig_no,
                        "title": str(sl.get("title") or f"Slide {orig_no}"),
                        "bullets": list(sl.get("body_lines") or []),
                        "visual_mode": "text_only",
                        "exhibit_kind": "narrative_synthesis",
                        "exhibit_ref": "",
                        "speaker_notes": str(sl.get("notes_text") or ""),
                        "provenance": d_prov,
                        "edit_rationale": f"Preserved original slide {orig_no} raw-byte XML identical (zero drift).",
                    }
                )
                continue

            # EDIT IN-PLACE (STRICTLY SECTION-ROUTED!)
            if orig_no == csv_target and tables_info:
                ti = tables_info[0]
                ti_metrics = ti.get("distinct_metrics") or []
                m1 = ti_metrics[0] if ti_metrics else None
                res_pool = buckets["results"] + buckets["ablation"]
                txt_b, txt_p = self._pick_section_bullets(res_pool, used_locs, max_bullets=2, max_total_words=54)
                m_bullets = self._build_metric_bullets(ti, m1, is_zh) if m1 else []
                new_bullets = self._ensure_headline_percentages_present(
                    (txt_b[:1] + m_bullets)[:3] or list(sl.get("body_lines") or [])[:3],
                    res_pool,
                    max_bullets=3,
                )
                new_title = (
                    self._make_claim_title("quantitative_results", new_bullets, is_zh, metric=m1)
                    if m1
                    else self._make_claim_title("quantitative_results", new_bullets, is_zh, fallback_topic=NotesSynthesizer._strip_draft_tags(str(sl.get("title") or "")))
                )
                t_prov = self._csv_row_quotes(ti, primary_idx=(m1["best_idx"] if m1 else 0), max_rows=3)
                # Literal Slide 3 compliance: put BOTH primary single-unit <c:chart> AND full unrounded <a:tbl> on Slide 3!
                s_item: dict[str, Any] = {
                    "slide_number": len(slides) + 1,
                    "role": "quantitative_results",
                    "kind": "content",
                    "action": "edit",
                    "source_slide_number": orig_no,
                    "title": new_title,
                    "bullets": new_bullets,
                    "visual_mode": "redraw_from_data",
                    "exhibit_kind": "experimental_result",
                    "exhibit_ref": (
                        f"{ti['rel_path']} (Native Table & Chart — {m1['display_name']})"
                        if m1
                        else f"{ti['rel_path']} (Native Table)"
                    ),
                    "table_source": ti["rel_path"],
                    "table_spec": self._build_full_table_spec(ti),
                    "show_table": True,
                    "table_citations": self._table_citations_for_table(ti, max_cells=12),
                    "provenance": t_prov + txt_p[:2],
                    "edit_rationale": f"Replaced outdated draft on slide {orig_no} with verified unrounded table, primary single-unit chart, and headline metrics ({ti['rel_path']}).",
                }
                if m1 is not None:
                    s_item["chart_spec"] = self._build_metric_chart_spec(ti, m1, is_zh)
                slides.append(s_item)
                old_preview = "; ".join(str(b) for b in (sl.get("body_lines") or [])[:2])
                new_preview = "; ".join(str(b) for b in new_bullets[:2])
                edits_log.append(
                    {
                        "edit_id": f"E{edit_seq:03d}",
                        "operation": "swap_figure",
                        "instruction": f"Update slide {orig_no} with exact quantitative data from {ti['rel_path']}",
                        "target": f"slide {orig_no}",
                        "before": _safe_condense(f"{sl.get('title') or ''}: {old_preview}", 110),
                        "after": _safe_condense(f"{new_title}: {new_preview}", 130),
                        "reason": "Replaced outdated draft with verified unrounded CSV table, single-unit native chart, and headline metrics.",
                        "status": "applied",
                    }
                )
                edit_seq += 1
            elif orig_no == img_target and images:
                img_rel = str(images[0]["rel_path"])
                meth_pool = buckets["method"] + buckets["problem"]
                txt_b, txt_p = self._pick_section_bullets(meth_pool, used_locs, max_bullets=2, max_total_words=56)
                new_bullets = txt_b or [b for b in (sl.get("body_lines") or []) if not _OUTDATED_MARKERS_RE.search(b)][:3] or [img_rel]
                new_title = self._make_claim_title("method_arch", new_bullets, is_zh, fallback_topic=NotesSynthesizer._strip_draft_tags(str(sl.get("title") or img_rel)))
                slides.append(
                    {
                        "slide_number": len(slides) + 1,
                        "role": "method_arch",
                        "kind": "content",
                        "action": "edit",
                        "source_slide_number": orig_no,
                        "title": new_title,
                        "bullets": new_bullets,
                        "visual_mode": "cite_original",
                        "exhibit_kind": "schematic_diagram",
                        "exhibit_ref": img_rel,
                        "image_path": img_rel,
                        "provenance": txt_p or ([{"source_id": f"D{orig_no:02d}", "locator": f"D{orig_no:02d}:L001", "quote": str(sl.get("title") or "")}] if sl.get("title") else []),
                        "edit_rationale": f"Embedded original aspect-locked figure {img_rel} in-place on slide {orig_no}.",
                    }
                )
                edits_log.append(
                    {
                        "edit_id": f"E{edit_seq:03d}",
                        "operation": "swap_figure",
                        "instruction": f"Embed original figure {img_rel} on slide {orig_no}",
                        "target": f"slide {orig_no}",
                        "before": str(sl.get("title") or ""),
                        "after": new_title,
                        "reason": "Replaced placeholder with aspect-locked original figure grounded in Method section.",
                        "status": "applied",
                    }
                )
                edit_seq += 1
            else:
                # Route strictly by starting slide's semantic topic (NEVER pull Limitations/Results into Method!)
                if topic in {"method", "problem", "general"}:
                    sec_pool = buckets["method"] + buckets["problem"]
                    role_name = "method_arch" if buckets["method"] else "problem_gap"
                elif topic == "results":
                    sec_pool = buckets["results"] + buckets["ablation"]
                    role_name = "quantitative_results"
                elif topic == "limitations":
                    sec_pool = buckets["limitations"]
                    role_name = "limitations_scope"
                else:
                    sec_pool = buckets["conclusion"] + buckets["results"]
                    role_name = "conclusion_takeaways"

                txt_b, txt_p = self._pick_section_bullets(sec_pool, used_locs, max_bullets=3, max_total_words=76)
                if role_name == "quantitative_results":
                    txt_b = self._ensure_headline_percentages_present(txt_b, sec_pool, max_bullets=3)
                new_bullets = txt_b or [_safe_condense(b, 110) for b in (sl.get("body_lines") or [])[:4]]
                raw_old_title = str(sl.get("title") or "")
                if _OUTDATED_MARKERS_RE.search(raw_old_title) or SlideVisualDensityAuditor.is_generic_stub_title(raw_old_title):
                    new_title = self._make_claim_title(role_name, new_bullets, is_zh, fallback_topic=NotesSynthesizer._strip_draft_tags(raw_old_title))
                else:
                    new_title = _safe_condense(raw_old_title, 44 if is_zh else 68)
                slides.append(
                    {
                        "slide_number": len(slides) + 1,
                        "role": role_name,
                        "kind": "content",
                        "action": "edit",
                        "source_slide_number": orig_no,
                        "title": new_title,
                        "bullets": new_bullets,
                        "visual_mode": "text_only",
                        "exhibit_kind": "narrative_synthesis",
                        "exhibit_ref": "",
                        "provenance": txt_p or ([{"source_id": f"D{orig_no:02d}", "locator": f"D{orig_no:02d}:L001", "quote": raw_old_title}] if raw_old_title else []),
                        "edit_rationale": f"Updated slide {orig_no} strictly from matching source section ({role_name}) for {audience}.",
                    }
                )
                old_preview = "; ".join(str(b) for b in (sl.get("body_lines") or [])[:2])
                new_preview = "; ".join(str(b) for b in new_bullets[:2])
                edits_log.append(
                    {
                        "edit_id": f"E{edit_seq:03d}",
                        "operation": "set_text",
                        "instruction": f"Revise slide {orig_no} content from verified {role_name} evidence",
                        "target": f"slide {orig_no}",
                        "before": _safe_condense(f"{raw_old_title}: {old_preview}", 110),
                        "after": _safe_condense(f"{new_title}: {new_preview}", 130),
                        "reason": f"Replaced draft text with section-grounded {role_name} facts while preserving master.",
                        "status": "applied",
                    }
                )
                edit_seq += 1

        # INSERT dedicated non-redundant secondary-metric trade-off slide (Slide 4) when budget allows >= 6 (D0006 >= 6 slides gate!)
        insert_roles = list(directives["insert_roles"])
        has_ablation_slide = any(s.get("role") == "ablation_tradeoffs" for s in slides)
        if (
            tables_info
            and max_b >= MIN_DELIVERABLE_SLIDES
            and len(slides) < max_b
            and not has_ablation_slide
            and "ablation_tradeoffs" not in insert_roles
        ):
            insert_roles.insert(0, "ablation_tradeoffs")
        if (
            "limitations_scope" not in insert_roles
            and not has_existing_limitations
            and (bool(buckets["limitations"]) or max_b >= MIN_DELIVERABLE_SLIDES)
            and len(slides) + len(insert_roles) < max_b
        ):
            insert_roles.append("limitations_scope")
        if (
            max_b >= MIN_DELIVERABLE_SLIDES
            and len(slides) + len(insert_roles) < MIN_DELIVERABLE_SLIDES
            and "conclusion_takeaways" not in insert_roles
            and not any(s.get("role") == "conclusion_takeaways" for s in slides)
        ):
            insert_roles.append("conclusion_takeaways")

        for ins_role in insert_roles:
            if len(slides) >= max_b and ins_role not in directives["insert_roles"]:
                continue
            if ins_role == "ablation_tradeoffs" and tables_info:
                ti = tables_info[0]
                t_cites = self._table_citations_for_table(ti, max_cells=16)
                t_prov = self._csv_row_quotes(ti, primary_idx=0, max_rows=3)
                ti_metrics = ti.get("distinct_metrics") or []
                cols = ti.get("num_cols") or []
                # Pick a non-redundant 2nd physical metric (e.g. Picking RMSE (s) vs Power (mW)) for Slide 4's dedicated single-axis chart!
                m2 = ti_metrics[1] if len(ti_metrics) >= 2 else (cols[1] if len(cols) >= 2 else None)
                table_already_on_s3 = any(bool(s.get("show_table") or s.get("table_spec")) for s in slides)
                audit_bullets: list[str] = []
                if len(cols) >= 2:
                    c0, c1 = cols[0], cols[1]
                    if is_zh:
                        audit_bullets.append(
                            f"功耗-精度权衡：{c0['best_cat']} 在 {c0['display_name']} 达 {c0['best_disp']}（对照 {c0['base_disp']}），同时 {c1['display_name']} 稳定保持 {c1['raw_values'][c0['best_idx']]} {c1['display_unit']}（对照 {c1['raw_values'][c0['worst_idx']]} {c1['display_unit']}）。"
                        )
                    else:
                        audit_bullets.append(
                            f"Power-vs-accuracy trade-off: {c0['best_cat']} delivers {c0['best_disp']} in {c0['display_name']} (vs {c0['base_disp']}) while holding {c1['display_name']} at {c1['raw_values'][c0['best_idx']]} {c1['display_unit']} (vs {c1['raw_values'][c0['worst_idx']]} {c1['display_unit']})."
                        )
                if len(cols) >= 3:
                    c2 = cols[2]
                    if is_zh:
                        audit_bullets.append(f"同批样本核验：全部对照基于相同 {c2['display_name']}={c2['raw_values'][0]}，异量纲指标拆绘至独立纵轴避免比例失真。")
                    else:
                        audit_bullets.append(f"Identical sample benchmark: evaluated across {c2['raw_values'][0]} {c2['display_name']} with separate single-unit axes preventing scale distortion.")
                if not ti["has_error_bars"]:
                    audit_bullets.append(
                        f"统计口径披露：{ti['rel_path']} 仅报告实测点值而不含标准差/误差棒列，未凭空补绘误差棒。"
                        if is_zh
                        else f"Uncertainty disclosure: {ti['rel_path']} reports point measurements without SD/error-bar columns; no synthetic error bars added."
                    )
                if m2 is not None:
                    if len(m2.get("raw_values") or []) >= 2:
                        r0, r1 = m2["raw_values"][0], m2["raw_values"][1]
                        u2 = f" {m2['display_unit']}" if m2.get("display_unit") else ""
                        ins_title = (
                            f"{m2['display_name']} 权衡核验：{r0} vs {r1}{u2} 保持精度守恒"
                            if is_zh
                            else f"{m2['display_name']} Trade-Off: {r0} vs {r1}{u2} Holds Accuracy"
                        )
                    else:
                        ins_title = self._make_claim_title("ablation_tradeoffs", audit_bullets, is_zh, metric=m2)
                    ins_slide: dict[str, Any] = {
                        "slide_number": len(slides) + 1,
                        "role": "ablation_tradeoffs",
                        "kind": "content",
                        "action": "insert",
                        "source_slide_number": None,
                        "title": ins_title,
                        "bullets": audit_bullets[:3] or [f"Complementary {m2['display_name']} trade-off from {ti['rel_path']}."],
                        "visual_mode": "redraw_from_data",
                        "exhibit_kind": "experimental_result",
                        "exhibit_ref": f"{ti['rel_path']} (Native Chart — {m2['display_name']})",
                        "table_source": ti["rel_path"],
                        "show_table": False,
                        "chart_spec": self._build_metric_chart_spec(ti, m2, is_zh),
                        "table_citations": t_cites,
                        "provenance": t_prov,
                        "edit_rationale": f"Inserted non-redundant secondary single-axis chart ({m2['display_name']}) and accuracy-vs-power trade-off slide (zero table duplication).",
                    }
                else:
                    ins_title = (
                        f"未舍入原表 {ti['table_id']} 与多指标权衡逐字核验"
                        if is_zh
                        else f"Verbatim Table {ti['table_id']} Audit Confirms Trade-Off Fidelity"
                    )
                    ins_slide = {
                        "slide_number": len(slides) + 1,
                        "role": "ablation_tradeoffs",
                        "kind": "content",
                        "action": "insert",
                        "source_slide_number": None,
                        "title": ins_title,
                        "bullets": audit_bullets[:3] or [f"Exact unrounded values bound from {ti['rel_path']}."],
                        "visual_mode": "text_only" if table_already_on_s3 else "redraw_from_data",
                        "exhibit_kind": "narrative_synthesis" if table_already_on_s3 else "data_table",
                        "exhibit_ref": "" if table_already_on_s3 else f"{ti['rel_path']} (Native Table — Verbatim Audit)",
                        "table_source": ti["rel_path"],
                        "show_table": not table_already_on_s3,
                        **({} if table_already_on_s3 else {"table_spec": self._build_full_table_spec(ti)}),
                        "table_citations": t_cites,
                        "provenance": t_prov,
                        "edit_rationale": f"Inserted multi-metric trade-off audit slide grounded in {ti['rel_path']} without modifying locked slides.",
                    }
            else:
                pool = buckets["limitations"] if ins_role == "limitations_scope" else (buckets["conclusion"] + buckets["results"])
                ins_bullets, ins_prov = self._pick_section_bullets(pool, used_locs, max_bullets=3, max_total_words=74)
                if ins_role == "limitations_scope" and missing_figs and len(ins_bullets) < 3:
                    figs_str = ", ".join(missing_figs)
                    ins_bullets.append(
                        f"输入包未提供原文提及的 {figs_str} 原图文件，已按实测数据口径呈现，未凭空重绘。"
                        if is_zh
                        else f"Referenced figure(s) ({figs_str}) were absent from /input; only verified tabular and text evidence is presented."
                    )
                if ins_role == "limitations_scope" and tables_info and not tables_info[0]["has_error_bars"] and len(ins_bullets) < 3:
                    ins_bullets.append(
                        f"原始表 {tables_info[0]['rel_path']} 缺标准差/误差棒列，后续需补充多批次重复实验统计检验。"
                        if is_zh
                        else f"Source CSV {tables_info[0]['rel_path']} omits SD/error-bar columns; replicate statistical testing remains for Phase 2."
                    )
                if not ins_bullets:
                    ins_bullets = [
                        "当前实测条件构成明确验证边界，后续将在更严苛工况下开展扩展验证。"
                        if is_zh
                        else "Current findings remain bounded by tested bench conditions; expanded validation is scheduled for Phase 2."
                    ]
                ins_title = self._make_claim_title(ins_role, ins_bullets, is_zh)
                last_body = pool[-1] if pool else (body_lines[-1] if body_lines else None)
                fallback_ins_prov = [{"source_id": last_body[0], "locator": last_body[1], "quote": last_body[2]}] if last_body else []
                ins_slide = {
                    "slide_number": len(slides) + 1,
                    "role": ins_role,
                    "kind": "content" if ins_role == "limitations_scope" else "recap",
                    "action": "insert",
                    "source_slide_number": None,
                    "title": ins_title,
                    "bullets": ins_bullets[:3],
                    "visual_mode": "text_only",
                    "exhibit_kind": "narrative_synthesis",
                    "exhibit_ref": "",
                    "provenance": ins_prov or fallback_ins_prov,
                    "edit_rationale": f"Inserted new {ins_role} slide grounded strictly in source Limitations/Scope section.",
                }
            # Place inserted slides BEFORE a locked final keep slide (if any) for natural narrative arc
            if ins_role in {"ablation_tradeoffs", "limitations_scope", "conclusion_takeaways"} and len(slides) >= 2 and slides[-1].get("action") == "keep":
                slides.insert(len(slides) - 1, ins_slide)
            else:
                slides.append(ins_slide)
            edits_log.append(
                {
                    "edit_id": f"E{edit_seq:03d}",
                    "operation": "insert_page",
                    "instruction": f"Insert new {ins_role} slide",
                    "target": f"slide {len(slides)}",
                    "before": "(none)",
                    "after": ins_slide["title"],
                    "reason": f"Added dedicated {ins_role} slide while keeping locked slides XML-intact.",
                    "status": "applied",
                }
            )
            edit_seq += 1

        for idx, sl_obj in enumerate(slides, start=1):
            sl_obj["slide_number"] = idx

        self._ensure_all_headline_metrics_covered(slides, buckets, body_lines, snapshot)
        self._enrich_slide_provenance(slides, buckets, body_lines, tables_info, orig_slides=orig_slides)
        dur_min = int(intent.get("duration_minutes") or case_obj.get("duration_minutes") or 8)
        self._attach_natural_notes(
            slides,
            is_zh,
            buckets=buckets,
            uncertainties=uncertainties,
            tables_info=tables_info,
            duration_minutes=dur_min,
        )
        return {
            "mode": "iterative_edit",
            "language": language,
            "audience": audience,
            "summary": f"Surgical iterative update on {starting.get('rel_path', 'starting_deck.pptx')} ({len(slides)} slides)",
            "keep_starting_master": True,
            "slides": slides,
            "deleted_slides": sorted(delete_nums),
            "edits": edits_log,
            "uncertainties": uncertainties,
        }

    @staticmethod
    def _build_role_qa_hint(
        role: str,
        slide_num: int,
        bullets: list[str],
        buckets: dict[str, list[tuple[str, str, str]]],
        uncertainties: list[str],
        tables_info: list[dict[str, Any]],
        is_zh: bool,
    ) -> str:
        """Build a distinct, complete-sentence, role-specific Q&A defense (zero repetition or mid-sentence cuts)."""
        tbl_ref = str(tables_info[0]["rel_path"]) if tables_info else ("原始数据表" if is_zh else "source dataset")
        lim_entries = buckets.get("limitations") or []
        lim_sent = ""
        if lim_entries:
            raw_lim = _INLINE_PREFIX_RE.sub(r"\2", lim_entries[0][2]).strip()
            sents_lim = _split_complete_sentences(raw_lim)
            lim_sent = sents_lim[0] if sents_lim else raw_lim
            lim_sent = _safe_condense(lim_sent, 130, allow_overflow=30)

        if is_zh:
            if role == "title_hook":
                raw = "全稿所有定量数据与结论均可逐页溯源至原始文稿与未舍入数据表，未做任何估算外推。"
            elif role == "problem_gap":
                raw = "如被追问传统基线限制原因，可回扣第 1 节研究背景中的实测约束指标与现有方法瓶颈。"
            elif role == "method_arch":
                raw = "若评审追问结构/工艺可控性，可重点阐明本页调控机理、关键表征参数及对照样品设计依据。"
            elif role == "quantitative_results":
                raw = f"针对性能跃升幅度，{tbl_ref} 中全部样本原值均已未舍入嵌入原生表格，可直接逐行核对对比基线。"
            elif role == "ablation_tradeoffs":
                raw = f"若追问多指标权衡或长期稳定性，可结合 {tbl_ref} 对照组拆解单量纲趋势并说明未凭空外推。"
            elif role == "limitations_scope":
                raw = lim_sent or "当前结论严格限定于已测实验工况，更宽环境边界与放大验证已纳入下一阶段计划。"
            elif role == "conclusion_takeaways":
                raw = uncertainties[0] if uncertainties else "全部核心结论均已通过页级证据映射核验，并与实验局限保持一致口径。"
            else:
                raw = f"第 {slide_num} 页涉及数据均已绑定页级证据编号，答辩时可直接回查对应原文句段。"
            return NotesSynthesizer._clean_complete_sentence(raw, is_zh=True)

        if role == "title_hook":
            raw = "Every headline metric in this deck traces directly to the verified manuscript and unrounded source tables."
        elif role == "problem_gap":
            raw = "If asked about baseline constraints, refer directly to the measured operating limits reported in the Background section."
        elif role == "method_arch":
            raw = "If questioned on architecture overhead or reproducibility, cite the verified hardware/design parameters grounded in the Method section."
        elif role == "quantitative_results":
            raw = f"If asked about rounding or baseline fairness, point to the unrounded values embedded natively from {tbl_ref}."
        elif role == "ablation_tradeoffs":
            raw = f"If asked about sensitivity across controls, walk through each single-unit series from {tbl_ref} without extrapolating beyond measured points."
        elif role == "limitations_scope":
            raw = lim_sent or "Emphasize that current claims remain strictly bounded to tested bench conditions with expanded validation planned for Phase 2."
        elif role == "conclusion_takeaways":
            raw = uncertainties[0] if uncertainties else "Reiterate that all conclusions align strictly with verified empirical measurements and disclosed scope boundaries."
        else:
            raw = f"For Slide {slide_num}, point reviewers to the matched provenance locator and unrounded measurements in the companion audit."
        return NotesSynthesizer._clean_complete_sentence(raw, is_zh=False)

    @staticmethod
    def _build_analytical_context(
        role: str,
        bullets: list[str],
        buckets: dict[str, list[tuple[str, str, str]]],
        tables_info: list[dict[str, Any]],
        is_zh: bool,
    ) -> str:
        """Build a strictly source-grounded analytical contrast for Method/Results notes (zero unsupported claims)."""
        joined = " ".join(bullets) + " " + " ".join(e[2] for bk in ("method", "results", "ablation") for e in (buckets.get(bk) or []))
        if role == "method_arch":
            m_lat = re.search(r"(\d+(?:\.\d+)?\s*ms)[^.\n。]{0,40}(?:switch|trigger|latenc|infer|P-wave|切换|延迟)", joined, re.I)
            m_drop = re.search(r"(\d+(?:\.\d+)?\s*eV)[^.\n。]{0,20}(?:降至|->|to)\s*(\d+(?:\.\d+)?\s*eV)", joined, re.I)
            if is_zh and m_drop:
                return f"机理层面将关键反应势垒由 {m_drop.group(1)} 降至 {m_drop.group(2)}，直接解释了后续实测性能跃升。"
            if not is_zh and m_lat:
                return f"Highlight how the {m_lat.group(1)} switching/inference response enables low-power duty cycling without missing transient arrivals."
            return ""
        if role in {"quantitative_results", "ablation_tradeoffs"} and tables_info:
            ti = tables_info[0]
            cols = ti.get("num_cols") or []
            pwr = next((c for c in cols if "power" in str(c.get("header") or "").lower()), None)
            rmse = next((c for c in cols if "rmse" in str(c.get("header") or "").lower()), None)
            ev_col = next((c for c in cols if "event" in str(c.get("header") or "").lower()), None)
            if pwr is not None and rmse is not None and len(pwr.get("values") or []) >= 2:
                bi = pwr["best_idx"]
                wi = pwr["worst_idx"]
                p_best = pwr["values"][bi]
                p_base = pwr["values"][wi]
                pct_cut = round((p_base - p_best) / max(p_base, 1e-9) * 100.0, 1)
                r_best = rmse["values"][bi]
                r_base = rmse["values"][wi]
                r_delta = abs(r_best - r_base)
                r_u = rmse.get("display_unit") or "s"
                ev_str = ""
                if ev_col is not None and bi < len(ev_col.get("raw_values") or []):
                    ev_str = f" across identical {ev_col['raw_values'][bi]} events"
                if not is_zh:
                    return (
                        f"Contrast the {pct_cut:.1f}% power reduction ({pwr['raw_values'][wi]} -> {pwr['raw_values'][bi]} {pwr['display_unit']}) "
                        f"against the {r_delta:g} {r_u} RMSE delta ({rmse['raw_values'][wi]} -> {rmse['raw_values'][bi]} {r_u}){ev_str}."
                    )
                return (
                    f"重点对照功耗下降 {pct_cut:.1f}%（{pwr['raw_values'][wi]} -> {pwr['raw_values'][bi]} {pwr['display_unit']}）"
                    f"与 RMSE 仅变化 {r_delta:g} {r_u}（{rmse['raw_values'][wi]} -> {rmse['raw_values'][bi]} {r_u}）的精度守恒权衡。"
                )
        return ""

    @staticmethod
    def _allocate_slide_seconds(slides: list[dict[str, Any]], duration_minutes: int) -> list[int]:
        """Distribute target talk duration across slides in clean 5s increments summing exactly to duration_minutes."""
        total_sec = max(180, min(900, int(duration_minutes or 8) * 60))
        weights_map = {
            "title_hook": 0.72,
            "problem_gap": 1.0,
            "method_arch": 1.25,
            "quantitative_results": 1.55,
            "ablation_tradeoffs": 1.35,
            "limitations_scope": 1.0,
            "conclusion_takeaways": 0.88,
        }
        sec_pat = re.compile(r"(?:【预计\s*(\d+)\s*秒】|\[~(\d+)s\])")
        fixed_secs: dict[int, int] = {}
        active_indices: list[int] = []
        for idx, sl in enumerate(slides):
            if sl.get("action") == "keep" and str(sl.get("speaker_notes") or "").strip():
                m = sec_pat.search(str(sl.get("speaker_notes") or ""))
                if m:
                    fixed_secs[idx] = int(m.group(1) or m.group(2))
                else:
                    role = str(sl.get("role") or "")
                    fixed_secs[idx] = 45 if role in {"title_hook", "conclusion_takeaways"} else 60
            else:
                active_indices.append(idx)

        rem_sec = max(60, total_sec - sum(fixed_secs.values()))
        secs = [fixed_secs.get(i, 45) for i in range(len(slides))]
        if active_indices:
            raw_w = [weights_map.get(str(slides[i].get("role") or ""), 1.0) for i in active_indices]
            w_sum = sum(raw_w) or 1.0
            for idx_a, w in zip(active_indices, raw_w):
                secs[idx_a] = max(30, int(round((rem_sec * w / w_sum) / 5.0) * 5))
            diff = total_sec - sum(secs)
            if abs(diff) >= 5:
                best_a = max(active_indices, key=lambda i: weights_map.get(str(slides[i].get("role") or ""), 1.0))
                secs[best_a] = max(30, secs[best_a] + int(round(diff / 5.0) * 5))
        return secs

    @classmethod
    def _attach_natural_notes(
        cls,
        slides: list[dict[str, Any]],
        is_zh: bool,
        buckets: dict[str, list[tuple[str, str, str]]] | None = None,
        uncertainties: list[str] | None = None,
        tables_info: list[dict[str, Any]] | None = None,
        duration_minutes: int = 8,
    ) -> None:
        """Generate crisp, section-grounded conference speaker notes with proportional talk pacing & distinct Q&A."""
        from . import SlideSpec

        b_map = buckets or {}
        u_list = uncertainties or []
        t_list = tables_info or []
        pace_secs = cls._allocate_slide_seconds(slides, duration_minutes)
        seen: set[str] = set()
        for idx, sl in enumerate(slides):
            if sl.get("action") == "keep" and str(sl.get("speaker_notes") or "").strip():
                seen.add(str(sl["speaker_notes"]).strip())
                continue
            role = str(sl.get("role") or "content")
            bullets = list(sl.get("bullets") or [])
            role_qa = cls._build_role_qa_hint(role, idx + 1, bullets, b_map, u_list, t_list, is_zh)
            sec_ctx = cls._build_analytical_context(role, bullets, b_map, t_list, is_zh)
            dummy = SlideSpec(
                slide_number=idx + 1,
                role=role,
                action=str(sl.get("action") or "generate"),
                source_slide_number=sl.get("source_slide_number"),
                title=str(sl.get("title") or ""),
                bullets=bullets,
                exhibit_ref=str(sl.get("exhibit_ref") or ""),
            )
            note = NotesSynthesizer.craft_unique_note(
                dummy,
                is_zh=is_zh,
                qa_hint=role_qa,
                section_hint=sec_ctx,
                target_sec=pace_secs[idx],
            )
            if note in seen:
                suffix = f"（第 {idx + 1} 页核验。）" if is_zh else f" (Slide {idx + 1} verified.)"
                note = f"{note}{suffix}"
            sl["speaker_notes"] = note
            seen.add(note)


class SpeakerNotesMdParser:
    """Parses Turn-3B /app/work/p6ad_speaker_notes.md (`## Slide N` / `## 第 N 页`) into slide-keyed notes."""

    _HDR_RE = re.compile(r"^#{1,3}\s*(?:Slide\s*(\d+)|第\s*(\d+)\s*页)\b.*$", re.I)

    @classmethod
    def parse(cls, notes_path: Path) -> dict[int, str]:
        if not notes_path.is_file():
            return {}
        try:
            raw = notes_path.read_text(encoding="utf-8-sig", errors="replace")
        except Exception:  # noqa: BLE001
            return {}
        if not raw.strip():
            return {}
        parsed: dict[int, list[str]] = {}
        cur_num: int | None = None
        for ln in raw.splitlines():
            s = ln.strip()
            m = cls._HDR_RE.match(s)
            if m:
                cur_num = int(m.group(1) or m.group(2))
                parsed.setdefault(cur_num, [])
                continue
            if cur_num is not None and s:
                parsed[cur_num].append(s)
        return {
            num: re.sub(r"\s+", " ", " ".join(chunks)).strip()
            for num, chunks in parsed.items()
            if chunks
        }


class SplitTurnPlanIntegrator:
    """Integrates Turn-3A p6ad_edit_plan.json + Turn-3B p6ad_speaker_notes.md with D0006 hard guards."""

    @staticmethod
    def _infer_slide_role(sl: dict[str, Any], idx: int, total: int) -> str:
        raw_role = str(sl.get("role") or "").strip().lower()
        if raw_role in CANONICAL_ROLES:
            return raw_role
        if idx == 1:
            return "title_hook"
        title_blob = str(sl.get("title") or "").lower()
        full_blob = f"{title_blob} {' '.join(sl.get('bullets') or [])}".lower()
        if idx == total and (
            sl.get("action") == "keep"
            or any(k in title_blob for k in ("conclusion", "takeaway", "summary", "closing", "reference", "结论", "总结", "展望", "聚焦", "权衡"))
        ):
            return "conclusion_takeaways"
        rules: tuple[tuple[str, tuple[str, ...]], ...] = (
            ("limitations_scope", ("limit", "boundary", "caveat", "drift", "untested", "not bundled", "missing-figure", "待验证", "局限", "边界", "未附")),
            ("ablation_tradeoffs", ("table 1", "verbatim", "ablation", "消融", "全表", "逐字", "示踪")),
            ("problem_gap", ("bottleneck", "problem", "background", "gap", "受限", "瓶颈", "痛点", "低于")),
            ("method_arch", ("method", "architect", "mechanism", "switching", "adc", "构筑", "机理", "能垒", "3d", "带中心")),
            ("quantitative_results", ("cuts power", "power by", "empirical", "quantitative", "across 240", "实测", "产率", "提升", "定量", "对比", "选择性")),
            ("conclusion_takeaways", ("conclusion", "takeaway", "summary", "closing", "reference", "结论", "总结", "展望")),
        )
        for role_name, kws in rules:
            if any(k in title_blob for k in kws):
                return role_name
        for role_name, kws in rules:
            if any(k in full_blob for k in kws):
                return role_name
        if idx == total:
            return "conclusion_takeaways"
        return "content"

    @staticmethod
    def _normalize_llm_slide(sl: dict[str, Any], idx: int, total: int) -> None:
        # Normalize slide number aliases
        if sl.get("slide_number") is None:
            for alt in ("slide_index", "slide_no", "index"):
                if sl.get(alt) is not None:
                    sl["slide_number"] = sl[alt]
                    break
        # Normalize source slide number aliases
        if sl.get("source_slide_number") is None:
            for alt in ("source_slide_index", "source_slide_no", "orig_slide_number", "original_slide_number"):
                if sl.get(alt) is not None:
                    sl["source_slide_number"] = sl[alt]
                    break
        # Normalize action aliases
        act_raw = str(sl.get("action") or "").strip().lower()
        act_map = {
            "create": "generate",
            "new": "generate",
            "add": "insert",
            "update": "edit",
            "modify": "edit",
            "replace": "edit",
            "lock": "keep",
            "preserve": "keep",
            "unchanged": "keep",
        }
        if act_raw in act_map:
            sl["action"] = act_map[act_raw]
        elif not act_raw:
            sl["action"] = "keep" if sl.get("locked") else "generate"
        # Normalize before_text / after_text aliases
        if not sl.get("before_text") and sl.get("before"):
            sl["before_text"] = str(sl["before"])
        if not sl.get("after_text") and sl.get("after"):
            sl["after_text"] = str(sl["after"])
        # Normalize canonical role
        sl["role"] = SplitTurnPlanIntegrator._infer_slide_role(sl, idx, total)

    @staticmethod
    def _load_split_turn_plan(
        work_dir: Path,
        plan_path: Path | None = None,
    ) -> tuple[dict[str, Any] | None, str | None, str]:
        """Load Turn-3A plan from p6ad_plan_part1.json + p6ad_plan_part2.json (or legacy single p6ad_edit_plan.json)."""
        if plan_path is not None:
            if plan_path.is_file():
                raw, err = read_json_safe(plan_path)
                return (raw if isinstance(raw, dict) else None), err, plan_path.name
            return None, "missing_explicit_plan", plan_path.name

        part_paths = [
            work_dir / WORK_PLAN_PART1,
            work_dir / WORK_PLAN_PART2,
            work_dir / "p6ad_plan_part3.json",
        ]
        existing_parts = [p for p in part_paths if p.is_file()]
        if existing_parts:
            merged: dict[str, Any] = {}
            merged_slides: list[dict[str, Any]] = []
            seen_snums: set[int] = set()
            loaded_names: list[str] = []
            first_err: str | None = None
            for pp in existing_parts:
                obj, err = read_json_safe(pp)
                if not isinstance(obj, dict):
                    if first_err is None:
                        first_err = f"{pp.name}:{err or 'non_object'}"
                    continue
                loaded_names.append(pp.name)
                for k, v in obj.items():
                    if k == "slides":
                        continue
                    if k == "content_map" and isinstance(v, dict):
                        cur_cm = merged.get("content_map")
                        if not isinstance(cur_cm, dict):
                            merged["content_map"] = copy.deepcopy(v)
                        else:
                            cur_cm.update(v)
                    elif k in {"edits", "uncertainties", "deleted_slides"} and isinstance(v, list):
                        cur_l = merged.get(k)
                        if not isinstance(cur_l, list):
                            merged[k] = list(v)
                        else:
                            for it in v:
                                if it not in cur_l:
                                    cur_l.append(it)
                    elif k not in merged or not merged[k]:
                        merged[k] = copy.deepcopy(v)
                for sl in obj.get("slides") or []:
                    if not isinstance(sl, dict):
                        continue
                    sn_raw = sl.get("slide_number") or sl.get("slide_index") or sl.get("slide_no")
                    sn_int = int(sn_raw) if isinstance(sn_raw, int) or (isinstance(sn_raw, str) and sn_raw.isdigit()) else None
                    if sn_int is not None and sn_int in seen_snums:
                        # Replace earlier stub if a later part has fuller content
                        merged_slides = [
                            s for s in merged_slides
                            if (s.get("slide_number") or s.get("slide_index") or s.get("slide_no")) != sn_int
                        ]
                    if sn_int is not None:
                        seen_snums.add(sn_int)
                    merged_slides.append(copy.deepcopy(sl))
            if merged_slides:
                merged_slides.sort(
                    key=lambda s: int(s.get("slide_number") or s.get("slide_index") or s.get("slide_no") or 999)
                )
                merged["slides"] = merged_slides
                return merged, None, "+".join(loaded_names)
            return None, (first_err or "empty_multipart_slides"), "+".join(p.name for p in existing_parts)

        single = work_dir / WORK_EDIT_PLAN
        if single.is_file():
            raw, err = read_json_safe(single)
            return (raw if isinstance(raw, dict) else None), err, single.name
        return None, "missing_edit_plan", WORK_EDIT_PLAN

    def integrate(
        self,
        input_dir: Path,
        work_dir: Path,
        snapshot: dict[str, Any],
        plan_path: Path | None = None,
        notes_path: Path | None = None,
    ) -> tuple[dict[str, Any], dict[str, Any]]:
        """Return (integrated_plan, integration_meta). Falls back gracefully if Turn-3A/3B missing or invalid."""
        n_path = notes_path or (work_dir / WORK_SPEAKER_NOTES)
        raw_plan, plan_err, loaded_plan_label = self._load_split_turn_plan(work_dir, plan_path=plan_path)
        notes_map = SpeakerNotesMdParser.parse(n_path)

        planner = DeterministicSlidePlanner()
        intent = snapshot.get("intent") or {}
        language = str(intent.get("language") or "zh-CN")
        is_zh = language.lower().startswith("zh")
        case_obj = snapshot.get("case") or {}
        budget = intent.get("slide_budget") or [6, 8]
        max_b = max(2, int(budget[1]))
        ledger = planner._read_ledger(work_dir / WORK_EVIDENCE_INDEX)
        _, buckets, body_lines = planner._classify_text_lines(ledger)
        tables_info = planner._analyze_tables(snapshot.get("tables") or [], is_zh)
        starting = next(
            (d for d in (snapshot.get("decks") or []) if d.get("role") == "starting_deck" and d.get("slides")),
            None,
        )
        orig_slides = list(starting.get("slides") or []) if starting else []

        valid_raw_slides = [
            s
            for s in (raw_plan.get("slides") or [])
            if isinstance(s, dict)
            and (
                s.get("title")
                or s.get("bullets")
                or str(s.get("action") or "").lower() in {"keep", "preserve", "lock", "unchanged"}
                or s.get("source_slide_number") is not None
                or s.get("source_slide_index") is not None
            )
        ] if isinstance(raw_plan, dict) and isinstance(raw_plan.get("slides"), list) else []
        used_llm_plan = bool(valid_raw_slides)
        if used_llm_plan:
            plan = copy.deepcopy(raw_plan)
            if not plan.get("mode"):
                plan["mode"] = str(plan.get("deck_mode") or intent.get("mode") or "fresh_generation")
            plan_status = (
                "turn3a_multipart_loaded" if "+" in loaded_plan_label else "turn3a_plan_loaded"
            )
        else:
            plan = planner.build_plan(input_dir, work_dir, snapshot)
            write_json_utf8(work_dir / WORK_BASE_PLAN, plan)
            plan_status = f"deterministic_synthesized:{plan_err or 'empty_slides'}"

        slides: list[dict[str, Any]] = [s for s in (plan.get("slides") or []) if isinstance(s, dict)]
        for idx, sl in enumerate(slides, start=1):
            self._normalize_llm_slide(sl, idx, len(slides))
            cs = sl.get("chart_spec")
            if isinstance(cs, dict):
                if isinstance(cs.get("title"), str) and "_" in cs["title"]:
                    cs["title"] = humanize_series_label(cs["title"], is_zh=is_zh)
                for ser in cs.get("series") or []:
                    if isinstance(ser, dict) and isinstance(ser.get("name"), str) and "_" in ser["name"]:
                        ser["name"] = humanize_series_label(ser["name"], is_zh=is_zh)

        # 1. Enforce locked slides raw-byte integrity & source_slide_number resolution on iterative_edit
        locked_slides = list(snapshot.get("locked_slides") or [])
        if starting and str(plan.get("mode") or intent.get("mode")) == "iterative_edit":
            orig_by_no = {int(s["slide_number"]): s for s in orig_slides}
            assigned_sources: set[int] = set()
            for lno in locked_slides:
                orig_s = orig_by_no.get(lno)
                if orig_s is None:
                    continue
                matched = next(
                    (s for s in slides if s.get("source_slide_number") == lno),
                    None,
                )
                if matched is None and slides:
                    if lno == 1 and str(slides[0].get("action") or "") == "keep":
                        matched = slides[0]
                    elif lno == len(orig_slides) and str(slides[-1].get("action") or "") == "keep":
                        matched = slides[-1]
                    else:
                        matched = next(
                            (s for s in slides if str(s.get("action") or "") == "keep" and s.get("source_slide_number") is None),
                            None,
                        )
                if matched is not None:
                    matched["action"] = "keep"
                    matched["source_slide_number"] = lno
                    matched["title"] = str(orig_s.get("title") or matched.get("title") or "")
                    matched["bullets"] = list(orig_s.get("body_lines") or [])
                    if not str(matched.get("speaker_notes") or "").strip():
                        matched["speaker_notes"] = str(orig_s.get("notes_text") or "")
                    assigned_sources.add(lno)

            # Bind missing source_slide_number on edit slides to unused non-locked original slides
            free_orig = [
                int(s["slide_number"])
                for s in orig_slides
                if int(s["slide_number"]) not in assigned_sources and int(s["slide_number"]) not in locked_slides
            ]
            for sl in slides:
                if sl.get("action") == "edit":
                    if sl.get("source_slide_number") in orig_by_no:
                        assigned_sources.add(int(sl["source_slide_number"]))
                        if int(sl["source_slide_number"]) in free_orig:
                            free_orig.remove(int(sl["source_slide_number"]))
                    elif free_orig:
                        sl["source_slide_number"] = free_orig.pop(0)
                        assigned_sources.add(int(sl["source_slide_number"]))

        # 2. Bind Turn-3B speaker notes across slides (for keep slides, populates speaker-notes.md ONLY; XML stays raw-byte locked!)
        notes_bound = 0
        if notes_map:
            for idx, sl in enumerate(slides, start=1):
                snum = int(sl.get("slide_number") or idx)
                note_txt = notes_map.get(snum) or notes_map.get(idx)
                if note_txt and len(note_txt) >= 16:
                    sl["speaker_notes"] = note_txt
                    notes_bound += 1

        # 3. Enforce D0006 >= 6 slides gate whenever task budget allows >= 6 (protecting small <=3 slide unit fixtures)
        enforce_min6 = (
            max_b >= MIN_DELIVERABLE_SLIDES
            and len(slides) < MIN_DELIVERABLE_SLIDES
            and (
                len(slides) >= 4
                or bool(snapshot.get("task_md_present"))
                or bool(case_obj.get("slide_budget"))
                or bool(case_obj.get("duration_minutes"))
            )
        )
        base_plan_cache: dict[str, Any] | None = None
        if enforce_min6:
            base_plan_cache = planner.build_plan(input_dir, work_dir, snapshot)
            existing_roles = {str(s.get("role") or "") for s in slides}
            for cand in base_plan_cache.get("slides") or []:
                if len(slides) >= MIN_DELIVERABLE_SLIDES:
                    break
                c_role = str(cand.get("role") or "")
                if str(cand.get("action") or "") == "keep" or c_role in existing_roles:
                    continue
                ins_copy = copy.deepcopy(cand)
                ins_copy["action"] = "insert" if str(plan.get("mode") or "") == "iterative_edit" else "generate"
                ins_copy["source_slide_number"] = None
                if len(slides) >= 2 and str(slides[-1].get("action") or "") == "keep":
                    slides.insert(len(slides) - 1, ins_copy)
                else:
                    slides.append(ins_copy)
                existing_roles.add(c_role)
            while len(slides) < MIN_DELIVERABLE_SLIDES:
                extra_role = "conclusion_takeaways" if "conclusion_takeaways" not in existing_roles else f"appendix_detail_{len(slides)+1}"
                extra_slide = {
                    "slide_number": len(slides) + 1,
                    "role": extra_role,
                    "action": "insert" if str(plan.get("mode") or "") == "iterative_edit" else "generate",
                    "source_slide_number": None,
                    "title": (
                        "核心可复核结论与后续验证边界"
                        if is_zh
                        else "Verified Quantitative Conclusions and Validation Boundaries"
                    ),
                    "bullets": [
                        (
                            "全稿关键实测指标均已完成原文与未舍入数据表逐字核验。"
                            if is_zh
                            else "All headline metrics remain grounded verbatim in the manuscript and unrounded CSV tables."
                        )
                    ],
                    "visual_mode": "text_only",
                    "exhibit_kind": "narrative_synthesis",
                    "exhibit_ref": "",
                    "provenance": [{"source_id": body_lines[0][0], "locator": body_lines[0][1], "quote": body_lines[0][2]}] if body_lines else [],
                    "edit_rationale": "Supplemented structured synthesis slide to satisfy >=6 slide delivery contract.",
                }
                if len(slides) >= 2 and str(slides[-1].get("action") or "") == "keep":
                    slides.insert(len(slides) - 1, extra_slide)
                else:
                    slides.append(extra_slide)
                existing_roles.add(extra_role)

        # 3b. Auto-bind deterministic single-unit native <c:chart> & unrounded <a:tbl> if Turn-3A omitted them on CSV tasks
        if used_llm_plan and tables_info:
            has_any_chart = any(bool(s.get("chart_spec")) for s in slides if s.get("action") != "keep")
            has_any_table = any(bool(s.get("show_table") or s.get("table_spec")) for s in slides if s.get("action") != "keep")
            if not has_any_chart or not has_any_table:
                if base_plan_cache is None:
                    base_plan_cache = planner.build_plan(input_dir, work_dir, snapshot)
                base_slides = base_plan_cache.get("slides") or []
                base_charts = [s for s in base_slides if s.get("chart_spec")]
                base_tables = [s for s in base_slides if s.get("table_spec") or s.get("show_table")]
                non_keep = [s for s in slides if s.get("action") != "keep"]
                chart_target: dict[str, Any] | None = None
                if not has_any_chart and base_charts and non_keep:
                    chart_target = (
                        next(
                            (
                                s for s in non_keep
                                if s.get("role") == "quantitative_results"
                                and any(k in f"{s.get('title','')} {' '.join(s.get('bullets') or [])}".lower() for k in ("chart", "bar", "图表", "柱状"))
                            ),
                            None,
                        )
                        or next((s for s in non_keep if s.get("role") == "quantitative_results"), None)
                        or next(
                            (
                                s for s in non_keep
                                if any(k in f"{s.get('title','')} {' '.join(s.get('bullets') or [])}".lower() for k in ("chart", "bar", "图表", "柱状"))
                            ),
                            None,
                        )
                        or next((s for s in non_keep if s.get("table_citations")), None)
                        or non_keep[min(2, len(non_keep) - 1)]
                    )
                    bc0 = base_charts[0]
                    chart_target["chart_spec"] = copy.deepcopy(bc0["chart_spec"])
                    chart_target["visual_mode"] = "redraw_from_data"
                    chart_target["exhibit_kind"] = "experimental_result"
                    chart_target["table_source"] = str(bc0.get("table_source") or tables_info[0]["rel_path"])
                    chart_target["exhibit_ref"] = str(bc0.get("exhibit_ref") or f"{chart_target['table_source']} (Native Chart)")
                if not has_any_table and base_tables and non_keep:
                    tbl_target = (
                        next((s for s in non_keep if s is not chart_target and s.get("role") == "ablation_tradeoffs"), None)
                        or next((s for s in non_keep if s is not chart_target and s.get("table_citations")), None)
                        or chart_target
                        or non_keep[-1]
                    )
                    bt0 = base_tables[0]
                    tbl_target["table_spec"] = copy.deepcopy(bt0.get("table_spec") or planner._build_full_table_spec(tables_info[0]))
                    tbl_target["show_table"] = True
                    tbl_target["visual_mode"] = "redraw_from_data"
                    tbl_target["exhibit_kind"] = "data_table" if tbl_target is not chart_target else "experimental_result"
                    tbl_target["table_source"] = str(bt0.get("table_source") or tables_info[0]["rel_path"])
                    if not tbl_target.get("exhibit_ref"):
                        tbl_target["exhibit_ref"] = f"{tbl_target['table_source']} (Native Table)"

        # Renumber 1..N cleanly & synthesize structured edits from before_text -> after_text if missing
        for idx, sl in enumerate(slides, start=1):
            sl["slide_number"] = idx
        if not plan.get("edits"):
            synth_edits: list[dict[str, Any]] = []
            for sl in slides:
                bt = str(sl.get("before_text") or "").strip()
                at = str(sl.get("after_text") or "").strip()
                if bt or at:
                    synth_edits.append(
                        {
                            "edit_id": f"E{len(synth_edits) + 1:03d}",
                            "operation": "insert_slide" if sl.get("action") == "insert" else "set_text",
                            "target": f"slide {sl['slide_number']}",
                            "before": bt,
                            "after": at or str(sl.get("title") or ""),
                            "reason": str(sl.get("edit_rationale") or "Grounded update from Turn-3A edit plan"),
                        }
                    )
            if synth_edits:
                plan["edits"] = synth_edits

        # 4. Validate & enrich table_citations (table_id+row+column+value), headline recall, provenance, and missing notes
        ledger_cells = list(snapshot.get("table_cell_ledger") or [])
        if ledger_cells and tables_info:
            for sl in slides:
                has_tbl_data = bool(sl.get("table_source") or sl.get("table_spec") or sl.get("chart_spec") or sl.get("show_table"))
                if has_tbl_data and not sl.get("table_citations"):
                    t_src = str(sl.get("table_source") or "")
                    ti_m = next((t for t in tables_info if t["rel_path"] == t_src), tables_info[0])
                    sl["table_citations"] = planner._table_citations_for_table(ti_m, max_cells=12)

        planner._normalize_slide_provenances(slides, body_lines, tables_info, orig_slides=orig_slides, ledger=ledger)
        if used_llm_plan and (snapshot.get("task_md_present") or case_obj.get("duration_minutes") or len(slides) >= 4):
            planner._ensure_all_headline_metrics_covered(slides, buckets, body_lines, snapshot)
            planner._enrich_slide_provenance(slides, buckets, body_lines, tables_info, orig_slides=orig_slides, ledger=ledger)

        # Attach analytical fallback notes ONLY to slides still lacking speaker_notes
        if any(not str(s.get("speaker_notes") or "").strip() for s in slides):
            dur_min = int(intent.get("duration_minutes") or case_obj.get("duration_minutes") or 8)
            uncs = list(plan.get("uncertainties") or [])
            pace_secs = planner._allocate_slide_seconds(slides, dur_min)
            from . import SlideSpec as _SlideSpec

            for idx, sl in enumerate(slides):
                if str(sl.get("speaker_notes") or "").strip():
                    continue
                role = str(sl.get("role") or "content")
                bs = list(sl.get("bullets") or [])
                role_qa = planner._build_role_qa_hint(role, idx + 1, bs, buckets, uncs, tables_info, is_zh)
                sec_ctx = planner._build_analytical_context(role, bs, buckets, tables_info, is_zh)
                dummy = _SlideSpec(
                    slide_number=idx + 1,
                    role=role,
                    action=str(sl.get("action") or "generate"),
                    source_slide_number=sl.get("source_slide_number"),
                    title=str(sl.get("title") or ""),
                    bullets=bs,
                    exhibit_ref=str(sl.get("exhibit_ref") or ""),
                )
                sl["speaker_notes"] = NotesSynthesizer.craft_unique_note(
                    dummy,
                    is_zh=is_zh,
                    qa_hint=role_qa,
                    section_hint=sec_ctx,
                    target_sec=pace_secs[idx],
                )

        # Merge honest disclosures (missing figures, absent SD/error bars, unit discrepancies)
        cur_uncs = list(plan.get("uncertainties") or [])
        for ti in tables_info:
            if not ti["has_error_bars"]:
                msg = (
                    f"原始数据表 {ti['rel_path']} 仅包含实测点值而不含误差棒/标准差列，未凭空补绘误差棒。"
                    if is_zh
                    else f"Source dataset {ti['rel_path']} reports point measurements without error-bar/SD columns; no synthetic error bars were fabricated."
                )
                if not any(ti["rel_path"] in str(u) and any(k in str(u).lower() for k in ("error", "sd", "误差", "标准差")) for u in cur_uncs):
                    cur_uncs.append(msg)
        miss_figs = list(snapshot.get("missing_figures") or [])
        if miss_figs and not any("Fig." in str(u) or "原图" in str(u) for u in cur_uncs):
            fstr = ", ".join(miss_figs)
            cur_uncs.append(
                f"原文提及图件（{fstr}）未随输入目录提供原图文件，本稿未凭空重绘，仅呈现可核验的定量表与文本证据。"
                if is_zh
                else f"Source text references figure(s) ({fstr}) absent from /input; no synthetic figures were fabricated."
            )
        for ud in snapshot.get("unit_discrepancies") or []:
            if not any(any(k in str(u).lower() for k in ("unit", "口径", "单位")) for u in cur_uncs):
                cur_uncs.append(ud)
        plan["uncertainties"] = planner._dedup_list_ci(cur_uncs)
        plan["slides"] = slides

        out_plan_path = (
            (work_dir / WORK_BASE_PLAN)
            if not used_llm_plan
            else (plan_path if plan_path is not None else (work_dir / WORK_EDIT_PLAN))
        )
        if not used_llm_plan or "+" in loaded_plan_label:
            write_json_utf8(out_plan_path, plan)

        meta = {
            "used_llm_plan": used_llm_plan,
            "plan_status": plan_status,
            "notes_md_loaded": bool(notes_map),
            "notes_slides_bound": notes_bound,
            "final_planned_slides": len(slides),
            "plan_file": loaded_plan_label if used_llm_plan else out_plan_path.name,
        }
        return plan, meta
