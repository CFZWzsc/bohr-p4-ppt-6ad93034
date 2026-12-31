#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""True <p:ph> OOXML deck composer, surgical iterative editor, and pure-stdlib PresentationML fallback."""
from __future__ import annotations

from dataclasses import dataclass, field
from difflib import SequenceMatcher
import io
import math
from pathlib import Path
import posixpath
import re
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

from . import (
    CANONICAL_ROLES,
    CanvasBox,
    ChartPayload,
    EMU_PER_IN,
    EMU_PER_PT,
    MAX_BULLETS_PER_SLIDE,
    MAX_WORDS_PER_SLIDE,
    MIN_FONT_PT,
    NS_A,
    NS_CT,
    NS_P,
    NS_R,
    NS_REL,
    SlideSpec,
    TablePayload,
    WIDE_CX,
    WIDE_CY,
    WORK_BASE_PLAN,
    WORK_EDIT_PLAN,
    WORK_EVIDENCE_INDEX,
    WORK_EXTRACTED_FIGS,
    WORK_MASTER_SPEC,
    WORK_RUN_STATE,
    extract_numeric_tokens,
    humanize_series_label,
    qn,
    read_json_safe,
    resolve_output_filenames,
    sha256_file,
    weighted_word_count,
    write_json_utf8,
)
from .context_ingestor import PptxSnapshotReader

TITLE_FONT_LADDER = (26.0, 22.0, 18.0, 16.0, 14.0, 13.0)
BODY_FONT_LADDER = (18.0, 16.0, 15.0, 14.0, 13.0)


def _visual_units(text: str) -> float:
    """Estimate character advance width in em units (CJK=1.0, ASCII=0.56)."""
    total = 0.0
    for ch in text:
        total += 1.0 if ord(ch) > 127 else 0.56
    return max(total, 1.0)


class TextFitCalculator:
    """Computes wrapped text heights and step-down font sizes without ever truncating text."""

    @staticmethod
    def estimate_lines(text: str, box_cx: int, font_pt: float) -> int:
        usable_pt = max(60.0, (box_cx / EMU_PER_PT) - 16.0)
        units_per_line = max(4.0, usable_pt / max(font_pt, MIN_FONT_PT))
        return max(1, math.ceil(_visual_units(text) / units_per_line))

    @classmethod
    def estimate_bullets_height(cls, bullets: list[str], box_cx: int, font_pt: float) -> int:
        if not bullets:
            return 0
        line_h = font_pt * 1.30 * EMU_PER_PT
        para_gap = font_pt * 0.42 * EMU_PER_PT
        total = 0.0
        for item in bullets:
            n_lines = cls.estimate_lines(item, box_cx, font_pt)
            total += n_lines * line_h + para_gap
        return int(total)

    @classmethod
    def choose_title_font(cls, title: str, box_cx: int, box_cy: int) -> float:
        for pt in TITLE_FONT_LADDER:
            n_lines = cls.estimate_lines(title, box_cx, pt)
            needed = n_lines * pt * 1.25 * EMU_PER_PT
            if needed <= box_cy * 0.96:
                return pt
        return MIN_FONT_PT

    @classmethod
    def fit_or_split_bullets(
        cls,
        bullets: list[str],
        box_cx: int,
        box_cy: int,
    ) -> tuple[float, list[list[str]]]:
        """Step down font size (>=13 pt); if still overflowing, split cleanly across continuation slides."""
        if not bullets:
            return 16.0, [[]]
        for pt in BODY_FONT_LADDER:
            if cls.estimate_bullets_height(bullets, box_cx, pt) <= box_cy * 0.92:
                return pt, [bullets]

        # At 13 pt floor, pack greedily into continuation pages with zero text truncation
        chunks: list[list[str]] = []
        current: list[str] = []
        for item in bullets:
            candidate = [*current, item]
            if current and cls.estimate_bullets_height(candidate, box_cx, MIN_FONT_PT) > box_cy * 0.88:
                chunks.append(current)
                current = [item]
            else:
                current = candidate
        if current:
            chunks.append(current)
        return MIN_FONT_PT, chunks


class NotesSynthesizer:
    """Ensures every slide has unique, natural spoken speaker notes without overwriting author prose."""

    _TOKEN_RE = re.compile(r"[a-z0-9_]+|[\u4e00-\u9fff]")

    @classmethod
    def _token_set(cls, text: str) -> set[str]:
        return set(cls._TOKEN_RE.findall((text or "").lower()))

    @staticmethod
    def _clean_phrase(text: str, limit: int = 120) -> str:
        clean = re.sub(r"\s+", " ", (text or "").strip())
        if len(clean) <= limit:
            return clean
        cut = clean[:limit]
        # Never slice mid-word for ASCII text
        if cut[-1].isalnum() and len(clean) > limit and clean[limit].isalnum():
            last_sp = cut.rfind(" ")
            if last_sp > limit // 2:
                cut = cut[:last_sp]
        return cut.rstrip(" ,;:-—")

    @classmethod
    def is_too_similar_to_body(
        cls,
        notes: str,
        body_text: str,
        bullets: list[str] | None = None,
    ) -> bool:
        """Return True ONLY on true verbatim copy-paste (symmetric Jaccard >= 0.85 AND >= 75% bullets copied)."""
        clean_n = re.sub(r"\s+", " ", (notes or "").strip()).lower()
        clean_b = re.sub(r"\s+", " ", (body_text or "").strip()).lower()
        if not clean_n or not clean_b:
            return False
        if clean_n == clean_b and len(clean_n) >= 10:
            return True
        tok_n = cls._token_set(clean_n)
        tok_b = cls._token_set(clean_b)
        if not tok_n or not tok_b:
            return False
        jaccard = len(tok_n & tok_b) / max(1, len(tok_n | tok_b))
        if jaccard < 0.85:
            return False

        raw_bullets = bullets if bullets is not None else [ln.strip() for ln in body_text.splitlines() if ln.strip()]
        nontrivial = [re.sub(r"\s+", " ", b.strip()).lower() for b in raw_bullets if len(b.strip()) >= 12]
        if not nontrivial:
            return jaccard >= 0.92
        note_sents = [s.strip() for s in re.split(r"[.!?。！？;\n]+", clean_n) if s.strip()]
        copied = 0
        for b in nontrivial:
            if b in clean_n or any(SequenceMatcher(None, b, s).ratio() >= 0.88 for s in note_sents):
                copied += 1
        return (copied / len(nontrivial)) >= 0.75

    @classmethod
    def _strip_draft_tags(cls, text: str) -> str:
        cleaned = re.sub(r"[\(\[（【]?\s*(?:OUTDATED|DRAFT|PRELIMINARY|TBD|PLACEHOLDER|待更新|草稿|旧版)\s*[\)\]）】]?", "", text or "", flags=re.I)
        return re.sub(r"\s+", " ", cleaned).strip(" :-—")

    @classmethod
    def _dedup_pm(cls, text: str) -> str:
        return re.sub(r"(±\s*\d+(?:\.\d+)?)\s*\1", r"\1", text or "")

    @classmethod
    def _filter_gain_metrics(cls, text: str) -> list[str]:
        """Extract genuine primary performance metrics while excluding test conditions, indices, and minor H2 byproducts."""
        scrubbed = re.sub(r"\bAM\s*1\.5\s*G?\b", " ", text or "", flags=re.I)
        scrubbed = re.sub(r"\b100\s*mW\s*(?:cm\^-2|/cm2|/cm\^2)\b", " ", scrubbed, flags=re.I)
        scrubbed = re.sub(r"\b\d+\s*-\s*bit\b", " ", scrubbed, flags=re.I)
        scrubbed = re.sub(r"\b(?:25|22|20)\s*°?\s*C\b|\b298\s*K\b|\b300\s*K\b", " ", scrubbed, flags=re.I)
        scrubbed = re.sub(r"\b(?:Run|Phase|Fig|Figure|Tab|Table|Slide)\.?\s*#?\s*\d+\b", " ", scrubbed, flags=re.I)
        scrubbed = re.sub(r"\b(?:19|20)\d{2}\b", " ", scrubbed)
        # Deprioritize H2/side-product clauses when primary metrics also exist in the text
        no_byprod = re.sub(
            r"(?:H2|氢气|析氢|副产物|副反应|byproduct|side[\s-]?product)[^，,。.;；\n]{0,36}",
            " ",
            scrubbed,
            flags=re.I,
        )
        raw_toks = extract_numeric_tokens(no_byprod) or extract_numeric_tokens(scrubbed)
        filtered: list[str] = []
        for tok in raw_toks:
            # Exclude bare unitless integers (e.g. 04, 12, 16, 240) and lone 1.5
            if re.fullmatch(r"[+-]?\d+", tok.strip()):
                continue
            if tok.strip() in {"1.5", "04", "12", "16"}:
                continue
            if tok not in filtered:
                filtered.append(tok)
        return filtered

    @classmethod
    def _clean_complete_sentence(cls, text: str, limit: int = 140, is_zh: bool = False) -> str:
        """Return a complete sentence/clause ending cleanly with punctuation — NEVER cut mid-sentence."""
        clean = re.sub(r"\s+", " ", (text or "").strip())
        if not clean:
            return ""
        # Split into complete sentences (protecting Fig. / vs.)
        sents = re.split(
            r"(?<=[。！？])\s*|(?<!\bFig\.)(?<!\bTab\.)(?<!\bvs\.)(?<=[.!?])\s+(?=[A-Z0-9\u4e00-\u9fff])",
            clean,
        )
        sents = [s.strip() for s in sents if s.strip()]
        if sents and len(sents[0]) <= limit:
            out = sents[0]
        elif len(clean) <= limit:
            out = clean
        else:
            # Trim at clause boundary before limit and strip trailing dangling prepositions/articles
            win = clean[:limit]
            cut = -1
            for sep in ("。", "；", "，", "; ", ", "):
                pos = win.rfind(sep)
                if pos >= limit // 2:
                    cut = pos
                    break
            out = (clean[:cut] if cut > 0 else win.rsplit(" ", 1)[0]).strip()
            out = re.sub(
                r"(?:\s+\b(?:in|of|the|a|an|to|for|with|and|or|from|on|at|by|that|which|is|are|was|were)\b)+$",
                "",
                out,
                flags=re.I,
            ).strip(" ,;:，；：-—([（【")
        if not out:
            return ""
        if is_zh and not out.endswith(("。", "！", "？")):
            out += "。"
        elif not is_zh and not out.endswith((".", "!", "?")):
            out += "."
        return out

    @classmethod
    def craft_unique_note(
        cls,
        spec: SlideSpec,
        prev_title: str = "",
        next_title: str = "",
        is_zh: bool = True,
        qa_hint: str = "",
        section_hint: str = "",
        target_sec: int | None = None,
    ) -> str:
        del prev_title, next_title  # Never emit mechanical "Building on X, we now turn to Y" boilerplate
        role = (spec.role or "content").lower()
        default_sec = 30 if role in {"title_hook", "title", "cover"} else (
            60 if role in {"quantitative_results", "ablation_tradeoffs"} else 45
        )
        pace_sec = max(25, int(target_sec)) if target_sec else default_sec
        nums = cls._filter_gain_metrics(" ".join(spec.bullets))
        if not nums:
            nums = cls._filter_gain_metrics(cls._strip_draft_tags(spec.title))
        src_hint = cls._strip_draft_tags(spec.exhibit_ref or (spec.table_payload.source_ref if spec.table_payload else ""))
        clean_qa = cls._clean_complete_sentence(cls._strip_draft_tags(qa_hint), limit=150, is_zh=is_zh)
        clean_sec = cls._clean_complete_sentence(cls._strip_draft_tags(section_hint), limit=165, is_zh=is_zh)
        num_str = ", ".join(nums[:3])

        if is_zh:
            pace = f"【预计 {pace_sec} 秒】"
            if role in {"title_hook", "title", "cover"}:
                tp = f"开场要点：{pace_sec} 秒内交待研究核心问题与本稿实测主线{('（关键指标 ' + num_str + '）') if num_str else ''}。"
                qa = f"答辩预案：{clean_qa or '若评委提前追问工况适用范围，先预告后文边界页与逐页证据溯源表。'}"
            elif role in {"problem_gap", "question"}:
                tp = f"讲解重点：点出传统方案受限于 {num_str or '既有活性与稳定性瓶颈'} 的物理根源，再引出本文切入点。"
                qa = f"答辩预案：{clean_qa or '若追问基线选取口径，说明对照体系均取自原文同一实测条件。'}"
            elif role in {"method_arch", "method"}:
                tp = f"讲解重点：说明核心结构/算法设计如何针对性破解前述瓶颈{('，强调 ' + num_str + ' 等关键设计参数') if num_str else ''}。"
                qa = f"答辩预案：{clean_qa or '若追问制备或部署开销，直接结合原文表征参数与工艺条件作答。'}"
            elif role in {"quantitative_results", "ablation_tradeoffs", "result"}:
                src_clause = f"图表与未舍入数据表均直连 {src_hint}" if src_hint else "所有数值与原文实测口径逐字一致"
                tp = f"讲解重点：先引导听众对比 {num_str or '核心主指标'} 的量级跃升，强调{src_clause}。"
                qa = f"答辩预案：{clean_qa or '若追问统计误差棒，诚实说明原始表仅提供实测点值，未凭空补绘误差棒。'}"
            elif role in {"limitations_scope", "limit"}:
                tp = f"讲解重点：坦诚界定当前实测工况边界{('（涉及 ' + num_str + '）') if num_str else ''}，明确哪些外推结论尚未验证。"
                qa = f"答辩预案：{clean_qa or '若追问下一阶段放大与极端工况验证，给出可核查的实验路线与验证指标。'}"
            else:
                tp = f"收束要点：将 {num_str or '主指标突破'} 与研究边界并列总结，突出可复核学术贡献。"
                qa = f"答辩预案：{clean_qa or '若评委核查任意数值出处，可直接定位至证据映射表与原始数据文件。'}"
            if clean_sec and clean_sec not in tp:
                tp = f"{tp} 补充依据：{clean_sec}"
            return cls._dedup_pm(f"{pace}{tp} {qa}")

        pace = f"[~{pace_sec}s]"
        if role in {"title_hook", "title", "cover"}:
            tp = f"Talking point: Frame the core scientific question and preview the verified quantitative arc{(' (' + num_str + ')') if num_str else ''}."
            qa = f"Q&A defense: {clean_qa or 'If asked about scope limits early, signpost the dedicated operating-boundary slide.'}"
        elif role in {"problem_gap", "question"}:
            tp = f"Talking point: Explain why prior baselines stall at {num_str or 'existing efficiency/power ceilings'} before introducing our design."
            qa = f"Q&A defense: {clean_qa or 'Confirm that all baseline figures are quoted directly under identical source measurement conditions.'}"
        elif role in {"method_arch", "method"}:
            tp = f"Talking point: Clarify how the proposed mechanism resolves the baseline bottleneck{(', highlighting ' + num_str) if num_str else ''}."
            qa = f"Q&A defense: {clean_qa or 'Address fabrication or implementation complexity directly using the reported prototype specifications.'}"
        elif role in {"quantitative_results", "ablation_tradeoffs", "result"}:
            src_clause = f"directly bound to {src_hint}" if src_hint else "preserved verbatim from the source measurements"
            tp = f"Talking point: Contrast the primary gain ({num_str or 'headline metrics'}) against baseline controls; figures are {src_clause}."
            qa = f"Q&A defense: {clean_qa or 'If asked about uncertainty bars, note transparently whether the source table reports point values without SD columns.'}"
        elif role in {"limitations_scope", "limit"}:
            tp = f"Talking point: State the tested operating envelope clearly{(' (' + num_str + ')') if num_str else ''} and separate measured evidence from Phase-2 work."
            qa = f"Q&A defense: {clean_qa or 'Outline the concrete next-stage test protocol addressing the listed environmental or scaling caveats.'}"
        else:
            tp = f"Talking point: Pair the verified benchmark gains ({num_str or 'headline outcomes'}) with explicit boundary conditions for a balanced takeaway."
            qa = f"Q&A defense: {clean_qa or 'Point reviewers to the companion evidence map and unrounded CSV records for any value audit.'}"
        if clean_sec and clean_sec not in tp:
            tp = f"{tp} Context: {clean_sec}"
        return cls._dedup_pm(f"{pace} {tp} {qa}")


@dataclass(slots=True)
class NormalizedBlueprint:
    mode: str
    language: str
    audience: str
    summary: str
    slides: list[SlideSpec]
    deleted_slides: list[int]
    uncertainties: list[str]
    source_plan_path: str
    edits: list[dict[str, Any]] = field(default_factory=list)
    claims: list[dict[str, Any]] = field(default_factory=list)
    content_map: dict[str, str] = field(default_factory=dict)
    keep_starting_master: bool = True
    planned_slide_count: int = 0


class ChartUnitGuard:
    """Enforces strict single-axis unit and <=10x scale homogeneity on native <c:chart> series."""

    _UNIT_ALIASES = {
        "%": "pct",
        "pct": "pct",
        "percent": "pct",
        "mw": "mw",
        "w": "w",
        "kw": "kw",
        "s": "s",
        "sec": "s",
        "ms": "ms",
        "min": "min",
        "h": "h",
        "hr": "h",
        "ev": "ev",
        "mev": "mev",
        "mv": "mv",
        "v": "v",
        "k": "k",
        "nm": "nm",
        "um": "um",
        "mm": "mm",
        "cm": "cm",
        "mpa": "mpa",
        "gpa": "gpa",
        "mah": "mah",
        "hz": "hz",
        "db": "db",
        "rate": "rate",
        "umol": "umol_rate",
        "yield": "yield",
        "selectivity": "pct",
        "retention": "pct",
        "efficiency": "pct",
        "pce": "pct",
        "f1": "f1",
        "auc": "auc",
        "rmse": "rmse",
        "mae": "mae",
        "latency": "latency",
        "speed": "latency",
        "power": "mw",
        "bandgap": "ev",
        "ea": "ev",
        "conductivity": "ms_cm",
    }

    @classmethod
    def infer_unit(cls, series_name: str, fallback_unit: str = "") -> str:
        raw = (series_name or "").strip()
        # 1. Parenthetical explicit unit: e.g., CH4_Selectivity(%), Power (mW), CH4_Yield(umol g^-1 h^-1)
        m_par = re.search(r"\(([^()]+)\)", raw)
        if m_par:
            inner = re.sub(r"\s+", " ", m_par.group(1)).strip().lower()
            if "umol" in inner or "μmol" in inner:
                return "umol_rate"
            if "ms" in inner and "cm" in inner:
                return "ms_cm"
            if inner in cls._UNIT_ALIASES:
                return cls._UNIT_ALIASES[inner]
            return inner
        # 2. Trailing underscore/hyphen/space token: e.g., Power_mW, Picking_RMSE_s, Latency_ms, CH4_selectivity_pct
        tokens = [t.lower() for t in re.split(r"[_\-\s/]+", raw) if t]
        if tokens:
            joined_toks = "_".join(tokens)
            if "umol" in tokens or "μmol" in tokens:
                return "umol_g_h"
            if len(tokens) >= 2 and f"{tokens[-2]}_{tokens[-1]}" == "ms_cm":
                return "ms_cm"
            if "pct" in tokens or "percent" in tokens or "selectivity" in joined_toks:
                return "pct"
            tail = tokens[-1]
            if tail in cls._UNIT_ALIASES:
                return cls._UNIT_ALIASES[tail]
            # Check semantic quantity token anywhere in column name
            for tok in reversed(tokens):
                if tok in cls._UNIT_ALIASES:
                    return cls._UNIT_ALIASES[tok]
        return fallback_unit.strip().lower() or "dimensionless"

    @classmethod
    def enforce_single_axis(
        cls,
        series: list[dict[str, Any]],
        source_ref: str = "",
        explicit_unit: str = "",
    ) -> tuple[list[dict[str, Any]], str, dict[str, Any]]:
        if not series:
            return [], explicit_unit, {}
        primary = series[0]
        p_name = str(primary.get("name") or "Series_1")
        p_unit = cls.infer_unit(p_name, explicit_unit)
        p_vals = [abs(float(v)) for v in (primary.get("values") or [])]
        p_max = max(p_vals) if p_vals else 0.0

        kept = [primary]
        omitted: list[str] = []
        reasons: list[str] = []

        for s in series[1:]:
            s_name = str(s.get("name") or "Series")
            s_unit = cls.infer_unit(s_name, "")
            s_vals = [abs(float(v)) for v in (s.get("values") or [])]
            s_max = max(s_vals) if s_vals else 0.0
            ratio = (max(p_max, s_max) / max(min(p_max, s_max), 1e-9)) if (p_max > 0 and s_max > 0) else 1.0

            if s_unit != p_unit or p_unit == "dimensionless":
                omitted.append(s_name)
                reasons.append(f"{s_name} (unit={s_unit}) != primary {p_name} (unit={p_unit})")
            elif ratio > 10.0:
                omitted.append(s_name)
                reasons.append(f"{s_name} scale ratio {ratio:.1f}x > 10x vs {p_name}")
            else:
                kept.append(s)

        policy = {
            "source_ref": source_ref,
            "plotted_series": [str(s.get("name") or "") for s in kept],
            "primary_unit": p_unit,
            "omitted_series": omitted,
            "omitted_reasons": reasons,
            "single_axis_homogeneous": True,
            "policy_note": (
                f"Single-axis <c:chart> plots only unit-homogeneous primary series ({', '.join(str(s.get('name')) for s in kept)}; unit={p_unit}); "
                f"mixed-unit/multi-scale columns ({', '.join(omitted)}) remain exclusively unrounded in the paired native <a:tbl>."
                if omitted
                else f"Single-axis <c:chart> verified unit-homogeneous ({', '.join(str(s.get('name')) for s in kept)}; unit={p_unit})."
            ),
        }
        return kept, p_unit, policy


class BlueprintNormalizer:
    """Loads p6ad_edit_plan.json (or integrates Turn-3A/3B plan) into a strictly normalized blueprint."""

    def load_or_build(
        self,
        input_dir: Path,
        work_dir: Path,
        snapshot: dict[str, Any],
        plan_path: Path | None = None,
        raw_plan_override: dict[str, Any] | None = None,
    ) -> NormalizedBlueprint:
        ledger_p = work_dir / WORK_EVIDENCE_INDEX
        ledger_txt = ledger_p.read_text(encoding="utf-8", errors="replace") if ledger_p.is_file() else ""
        if isinstance(raw_plan_override, dict) and isinstance(raw_plan_override.get("slides"), list) and raw_plan_override["slides"]:
            bp = self._from_raw_plan(raw_plan_override, input_dir, work_dir, snapshot, WORK_EDIT_PLAN, ledger_txt)
            return self._enforce_invariants(bp, snapshot)

        if plan_path is not None:
            target_plan = plan_path
        elif (work_dir / WORK_EDIT_PLAN).is_file():
            target_plan = work_dir / WORK_EDIT_PLAN
        elif (work_dir / WORK_BASE_PLAN).is_file():
            target_plan = work_dir / WORK_BASE_PLAN
        else:
            target_plan = work_dir / WORK_EDIT_PLAN
        raw_plan, _ = read_json_safe(target_plan)
        if isinstance(raw_plan, dict) and isinstance(raw_plan.get("slides"), list) and raw_plan["slides"]:
            bp = self._from_raw_plan(raw_plan, input_dir, work_dir, snapshot, str(target_plan.name), ledger_txt)
        else:
            from .deterministic_planner import DeterministicSlidePlanner

            auto_plan = DeterministicSlidePlanner().plan_and_save(input_dir, work_dir, snapshot)
            if isinstance(auto_plan, dict) and auto_plan.get("slides"):
                bp = self._from_raw_plan(auto_plan, input_dir, work_dir, snapshot, WORK_BASE_PLAN, ledger_txt)
            else:
                bp = self._synthesize_from_intake(input_dir, work_dir, snapshot)
        return self._enforce_invariants(bp, snapshot)

    def _index_tables(self, snapshot: dict[str, Any]) -> dict[str, dict[str, Any]]:
        by_key: dict[str, dict[str, Any]] = {}
        for tbl in snapshot.get("tables") or []:
            rel = str(tbl.get("rel_path") or "")
            tid = str(tbl.get("table_id") or "")
            if rel:
                by_key[rel] = tbl
                by_key[Path(rel).name] = tbl
            if tid:
                by_key[tid] = tbl
        return by_key

    def _resolve_table_payload(
        self,
        raw_slide: dict[str, Any],
        table_index: dict[str, dict[str, Any]],
        all_tables: list[dict[str, Any]],
    ) -> TablePayload | None:
        tspec = raw_slide.get("table_spec")
        if isinstance(tspec, dict) and tspec.get("headers") and tspec.get("rows"):
            return TablePayload(
                headers=[str(h) for h in tspec["headers"]],
                rows=[[str(c) for c in r] for r in tspec["rows"]],
                caption=str(tspec.get("caption") or raw_slide.get("exhibit_ref") or ""),
                source_ref=str(tspec.get("source_ref") or raw_slide.get("table_source") or ""),
            )
        ref_key = str(
            raw_slide.get("table_source")
            or raw_slide.get("data_file")
            or raw_slide.get("exhibit_ref")
            or ""
        ).strip()
        matched = table_index.get(ref_key) or table_index.get(Path(ref_key).name if ref_key else "")
        if matched is None and raw_slide.get("visual_mode") == "redraw_from_data" and not raw_slide.get("chart_spec"):
            if all_tables:
                matched = all_tables[0]
        if matched is not None:
            return TablePayload(
                headers=[str(h) for h in matched.get("headers", [])],
                rows=[[str(c) for c in r] for r in matched.get("rows", [])],
                caption=f"Source: {matched.get('rel_path', matched.get('table_id', 'data'))}",
                source_ref=str(matched.get("rel_path") or matched.get("table_id") or ""),
            )
        return None

    def _resolve_chart_payload(
        self,
        raw_slide: dict[str, Any],
        table_index: dict[str, dict[str, Any]],
    ) -> ChartPayload | None:
        cspec = raw_slide.get("chart_spec")
        if not isinstance(cspec, dict):
            return None
        ctype_str = str(cspec.get("chart_type") or cspec.get("type") or "bar")
        cats = [str(c) for c in (cspec.get("categories") or [])]
        series = [s for s in (cspec.get("series") or []) if isinstance(s, dict) and s.get("values")]
        if cats and series:
            src_ref = str(cspec.get("source_ref") or raw_slide.get("table_source") or "")
            kept_series, unit_str, policy = ChartUnitGuard.enforce_single_axis(
                series, source_ref=src_ref, explicit_unit=str(cspec.get("unit") or "")
            )
            return ChartPayload(
                chart_type=ctype_str,
                title=str(cspec.get("title") or raw_slide.get("title") or raw_slide.get("headline") or "Data Comparison"),
                categories=cats,
                series=kept_series,
                unit=unit_str,
                source_ref=src_ref,
                homogeneity_policy=policy,
            )
        # Try deriving chart from referenced CSV if chart_spec named a source file (or first CSV)
        src_key = str(cspec.get("source_ref") or raw_slide.get("table_source") or raw_slide.get("data_file") or "").strip()
        tbl = table_index.get(src_key) or table_index.get(Path(src_key).name if src_key else "")
        if tbl is None and table_index:
            tbl = next(iter(table_index.values()))
        if tbl and len(tbl.get("headers", [])) >= 2 and tbl.get("rows"):
            return self._chart_from_table(tbl, ctype_str, str(cspec.get("title") or ""))
        return None

    def _chart_from_table(self, tbl: dict[str, Any], chart_type: str, title: str) -> ChartPayload | None:
        headers = tbl.get("headers") or []
        rows = tbl.get("rows") or []
        cats = [str(r[0]) for r in rows if r]
        series_list: list[dict[str, Any]] = []
        for col_i in range(1, min(len(headers), 8)):
            vals: list[float] = []
            ok_col = True
            for r in rows:
                if col_i >= len(r):
                    ok_col = False
                    break
                m = re.search(r"[+-]?\d+(?:\.\d+)?", str(r[col_i]))
                if not m:
                    ok_col = False
                    break
                vals.append(float(m.group(0)))
            if ok_col and len(vals) == len(cats):
                series_list.append({"name": str(headers[col_i]), "values": vals})
        if not series_list:
            return None
        src_ref = str(tbl.get("rel_path") or "")
        kept_series, unit_str, policy = ChartUnitGuard.enforce_single_axis(series_list, source_ref=src_ref)
        return ChartPayload(
            chart_type=chart_type,
            title=title or f"{kept_series[0]['name']} Comparison",
            categories=cats,
            series=kept_series,
            unit=unit_str,
            source_ref=src_ref,
            homogeneity_policy=policy,
        )

    def _from_raw_plan(
        self,
        raw: dict[str, Any],
        input_dir: Path,
        work_dir: Path,
        snapshot: dict[str, Any],
        plan_name: str,
        ledger_text: str = "",
    ) -> NormalizedBlueprint:
        intent = snapshot.get("intent") or {}
        raw_mode = str(raw.get("mode") or intent.get("mode") or "fresh_generation").strip().lower()
        mode = "iterative_edit" if raw_mode in {"localized_edit", "iterative_edit", "inplace_edit"} else "fresh_generation"
        language = str(raw.get("language") or intent.get("language") or "zh-CN")
        audience = str(raw.get("audience") or intent.get("audience") or "评审专家组")
        summary = str(raw.get("summary") or snapshot.get("case", {}).get("task_instruction") or "")
        keep_starting_master = bool(raw.get("keep_starting_master", True))
        all_tables = snapshot.get("tables") or []
        table_index = self._index_tables(snapshot)
        uncertainties = [str(u) for u in (raw.get("uncertainties") or []) if str(u).strip()]

        specs: list[SlideSpec] = []
        for idx, item in enumerate(raw.get("slides") or [], start=1):
            if not isinstance(item, dict):
                continue
            action = str(item.get("action") or ("generate" if mode == "fresh_generation" else "edit")).lower()
            if action == "delete":
                continue
            bullets_raw = item.get("bullets") or item.get("points") or []
            bullets = [str(b).strip() for b in bullets_raw if str(b).strip()]
            requested_vm = str(item.get("visual_mode") or item.get("figure_mode") or "text_only").strip()
            chart_pl = self._resolve_chart_payload(item, table_index)
            explicit_tbl = isinstance(item.get("table_spec"), dict) or bool(item.get("show_table"))
            table_pl = (
                self._resolve_table_payload(item, table_index, all_tables)
                if (chart_pl is None or explicit_tbl)
                else None
            )
            img_rel = str(item.get("image_path") or "").strip()
            if img_rel:
                if (input_dir / img_rel).is_file():
                    pass
                elif (work_dir / img_rel).is_file():
                    pass
                elif (work_dir / WORK_EXTRACTED_FIGS / Path(img_rel).name).is_file():
                    img_rel = f"{WORK_EXTRACTED_FIGS}/{Path(img_rel).name}"
                else:
                    alt = next((p for p in input_dir.rglob(Path(img_rel).name) if p.is_file()), None)
                    img_rel = alt.relative_to(input_dir).as_posix() if alt else ""

            if table_pl or chart_pl:
                vmode = "redraw_from_data"
            elif img_rel:
                vmode = "cite_original"
            else:
                vmode = "text_only"
                if requested_vm == "redraw_from_data":
                    uncertainties.append(f"visual_policy_warning:slide_{idx}_redraw_from_data_missing_tabular_source")

            exhibit_kind = str(item.get("exhibit_kind") or ("data_table" if table_pl else ("experimental_result" if chart_pl else "narrative_synthesis")))
            if vmode == "text_only" and exhibit_kind in {"schematic_diagram", "data_table"}:
                exhibit_kind = "narrative_synthesis"

            exhibit_ref = str(item.get("exhibit_ref") or (table_pl.source_ref if table_pl else (chart_pl.source_ref if chart_pl else ""))).strip()
            # Guard against invented "Fig. 1" / "Figure 1" when source manuscript defines no such figure
            if re.search(r"\bfig(?:ure)?\.?\s*1\b", exhibit_ref, re.I) and not re.search(r"(?:\bfig(?:ure)?\.?\s*1\b|图\s*1)", ledger_text, re.I):
                src_csv = (table_pl.source_ref if table_pl else "") or (chart_pl.source_ref if chart_pl else "")
                if src_csv:
                    kind_lbl = "Native Table & Chart" if (table_pl and chart_pl) else ("Native Table" if table_pl else "Native Chart")
                    exhibit_ref = f"{src_csv} ({kind_lbl})"
                elif not img_rel:
                    exhibit_ref = ""

            prov_raw = item.get("provenance") or item.get("evidence") or []
            if isinstance(prov_raw, str) or isinstance(prov_raw, dict):
                prov_raw = [prov_raw]
            elif not isinstance(prov_raw, list):
                prov_raw = []
            prov: list[dict[str, str]] = []
            for p in prov_raw:
                if isinstance(p, str):
                    s_p = p.strip()
                    if not s_p:
                        continue
                    m_loc = re.match(r"^\[?([A-Za-z]+\d+:[A-Za-z]\d+)\]?(?:\s*[:：\-]?\s*(.*))?$", s_p)
                    if m_loc:
                        loc_val = m_loc.group(1).strip()
                        src_id_val = loc_val.split(":")[0]
                        q_val = (m_loc.group(2) or "").strip()
                        if not q_val and ledger_text:
                            m_l = re.search(rf"^\[{re.escape(loc_val)}\]\s*(.+)$", ledger_text, re.M)
                            if m_l:
                                q_val = m_l.group(1).strip()
                        prov.append({"source_id": src_id_val, "locator": loc_val, "quote": q_val})
                    else:
                        prov.append({"source_id": "S1", "locator": "S1:L001", "quote": s_p})
                    continue
                if not isinstance(p, dict):
                    continue
                loc_val = str(p.get("locator") or p.get("paragraph_id") or p.get("chunk_id") or "S1:L001").strip().strip("[]")
                src_id_val = str(p.get("source_id") or (loc_val.split(":")[0] if ":" in loc_val else "S1")).strip().strip("[]")
                q_val = str(p.get("quote") or "").strip()
                if not q_val and ledger_text and loc_val:
                    m_l = re.search(rf"^\[{re.escape(loc_val)}\]\s*(.+)$", ledger_text, re.M)
                    if m_l:
                        q_val = m_l.group(1).strip()
                rec: dict[str, str] = {
                    "source_id": src_id_val,
                    "locator": loc_val,
                    "quote": q_val,
                }
                if p.get("page") is not None:
                    rec["page"] = str(p["page"])
                prov.append(rec)

            tc_raw = item.get("table_citations") or []
            table_cites: list[dict[str, str]] = []
            for tc in tc_raw:
                if isinstance(tc, dict) and tc.get("value") is not None:
                    table_cites.append(
                        {
                            "table_id": str(tc.get("table_id") or "T1"),
                            "row": str(tc.get("row") or ""),
                            "column": str(tc.get("column") or ""),
                            "value": str(tc.get("value") or ""),
                        }
                    )

            src_num = item.get("source_slide_number")
            if src_num is None:
                src_num = item.get("source_slide_no")
            specs.append(
                SlideSpec(
                    slide_number=idx,
                    role=str(item.get("role") or CANONICAL_ROLES[min(idx - 1, len(CANONICAL_ROLES) - 1)]),
                    action=action,
                    source_slide_number=int(src_num) if src_num is not None else None,
                    title=str(item.get("title") or item.get("action_title") or item.get("headline") or f"Slide {idx}").strip(),
                    subtitle=str(item.get("subtitle") or "").strip(),
                    bullets=bullets,
                    visual_mode=vmode,
                    exhibit_kind=exhibit_kind,
                    exhibit_ref=exhibit_ref,
                    table_payload=table_pl,
                    chart_payload=chart_pl,
                    image_path=img_rel,
                    speaker_notes=str(item.get("speaker_notes") or item.get("notes") or "").strip(),
                    provenance=prov,
                    table_citations=table_cites,
                    edit_rationale=str(item.get("edit_rationale") or item.get("rationale") or ""),
                    before_text=str(item.get("before_text") or "").strip(),
                    after_text=str(item.get("after_text") or "").strip(),
                    kind=str(item.get("kind") or "").strip(),
                    requested_visual_mode=requested_vm,
                )
            )

        deleted = [int(x) for x in (raw.get("deleted_slides") or []) if str(x).isdigit()]
        for item in raw.get("slides") or []:
            if isinstance(item, dict) and str(item.get("action", "")).lower() == "delete":
                sn = item.get("source_slide_number")
                if sn is None:
                    sn = item.get("source_slide_no")
                if sn is None:
                    sn = item.get("slide_number")
                if sn is not None and int(sn) not in deleted:
                    deleted.append(int(sn))

        edits = [e for e in (raw.get("edits") or []) if isinstance(e, dict)]
        claims = [c for c in (raw.get("claims") or []) if isinstance(c, dict)]
        raw_cm = raw.get("content_map")
        content_map = {str(k): str(v) for k, v in raw_cm.items()} if isinstance(raw_cm, dict) else {}
        return NormalizedBlueprint(
            mode=mode,
            language=language,
            audience=audience,
            summary=summary,
            slides=specs,
            deleted_slides=deleted,
            uncertainties=uncertainties,
            source_plan_path=plan_name,
            edits=edits,
            claims=claims,
            content_map=content_map,
            keep_starting_master=keep_starting_master,
        )

    def _parse_ledger_lines(self, ledger_path: Path) -> list[tuple[str, str, str]]:
        """Parse [ID:LOC] verbatim text lines from p6ad_evidence_index.txt (bounded for pathological inputs)."""
        if not ledger_path.is_file():
            return []
        entries: list[tuple[str, str, str]] = []
        pat = re.compile(r"^\[([A-Z0-9]+):([A-Z0-9]+)\]\s*(.+)$")
        with ledger_path.open("r", encoding="utf-8", errors="replace") as fh:
            for line in fh:
                m = pat.match(line.strip())
                if not m:
                    continue
                body_txt = m.group(3).strip()
                if len(body_txt) > 400:
                    cut = body_txt[:400]
                    sp = cut.rfind(" ")
                    body_txt = (cut[:sp] if sp >= 220 else cut).strip()
                entries.append((m.group(1), f"{m.group(1)}:{m.group(2)}", body_txt))
                if len(entries) >= 260:
                    break
        return entries

    def _synthesize_from_intake(
        self,
        input_dir: Path,
        work_dir: Path,
        snapshot: dict[str, Any],
    ) -> NormalizedBlueprint:
        intent = snapshot.get("intent") or {}
        mode = str(intent.get("mode") or "fresh_generation")
        language = str(intent.get("language") or "zh-CN")
        is_zh = language.lower().startswith("zh")
        audience = str(intent.get("audience") or ("评审专家组" if is_zh else "Review Panel"))
        ledger = self._parse_ledger_lines(work_dir / WORK_EVIDENCE_INDEX)
        text_lines = [e for e in ledger if e[0].startswith("S") and not e[2].startswith("#")]
        headings = [e for e in ledger if e[0].startswith("S") and e[2].startswith("#")]
        tables = snapshot.get("tables") or []
        images = snapshot.get("images") or []
        starting = next((d for d in (snapshot.get("decks") or []) if d.get("role") == "starting_deck" and d.get("slides")), None)

        if mode == "iterative_edit" and starting is not None:
            return self._synthesize_edit_blueprint(starting, text_lines, tables, language, audience, is_zh)

        # Fresh academic deck arc grounded verbatim in source lines & CSV tables
        main_title = (
            headings[0][2].lstrip("#").strip()
            if headings
            else (text_lines[0][2][:72] if text_lines else snapshot.get("case_id", "Academic Presentation"))
        )
        budget = intent.get("slide_budget") or [6, 7]
        target_n = max(4, min(8, int(budget[0])))

        # Partition text lines cleanly across narrative roles
        body_pool = [e for e in text_lines if e[2] != main_title]
        def _take(start_frac: float, end_frac: float, limit: int = 4) -> list[tuple[str, str, str]]:
            if not body_pool:
                return []
            i0 = int(len(body_pool) * start_frac)
            i1 = max(i0 + 1, int(len(body_pool) * end_frac))
            return body_pool[i0:i1][:limit]

        slides: list[SlideSpec] = []
        # Slide 1: Cover / Title Hook
        s1_prov = [{"source_id": headings[0][0], "locator": headings[0][1], "quote": headings[0][2]}] if headings else (
            [{"source_id": text_lines[0][0], "locator": text_lines[0][1], "quote": text_lines[0][2]}] if text_lines else []
        )
        slides.append(
            SlideSpec(
                slide_number=1,
                role="title_hook",
                action="generate",
                source_slide_number=None,
                title=main_title,
                subtitle=f"{audience} | {intent.get('duration_minutes', 8)} min | {snapshot.get('case_id', '')}",
                bullets=[e[2] for e in _take(0.0, 0.16, 2)],
                visual_mode="text_only",
                exhibit_kind="narrative_synthesis",
                provenance=s1_prov,
                edit_rationale="Cover framing anchored to manuscript title and target audience.",
            )
        )

        # Slide 2: Problem & Research Gap
        p2 = _take(0.0, 0.28, 3)
        slides.append(
            SlideSpec(
                slide_number=2,
                role="problem_gap",
                action="generate",
                source_slide_number=None,
                title="研究痛点与现有方案瓶颈" if is_zh else "Research Problem and Bottleneck",
                bullets=[e[2] for e in p2] or [str(snapshot.get("case", {}).get("task_instruction") or main_title)],
                provenance=[{"source_id": e[0], "locator": e[1], "quote": e[2]} for e in p2[:2]],
                edit_rationale="Distill problem statement directly from manuscript opening.",
            )
        )

        # Slide 3: Method / Mechanism Architecture
        p3 = _take(0.25, 0.55, 3)
        img_rel = str(images[0]["rel_path"]) if images and (input_dir / str(images[0]["rel_path"])).is_file() else ""
        slides.append(
            SlideSpec(
                slide_number=3,
                role="method_arch",
                action="generate",
                source_slide_number=None,
                title="核心方法设计与机理调控路线" if is_zh else "Method Design and Mechanism Architecture",
                bullets=[e[2] for e in p3] or ["Method grounded in source manuscript."],
                visual_mode="cite_original" if img_rel else "text_only",
                exhibit_kind="schematic_diagram" if img_rel else "narrative_synthesis",
                exhibit_ref=img_rel,
                image_path=img_rel,
                provenance=[{"source_id": e[0], "locator": e[1], "quote": e[2]} for e in p3[:2]],
                edit_rationale="Present method framework with verbatim mechanism terms.",
            )
        )

        # Slide 4: Quantitative Results (Native CSV Table Binding!)
        p4 = _take(0.50, 0.78, 3)
        tbl_pl: TablePayload | None = None
        tbl_prov: list[dict[str, str]] = []
        if tables:
            t0 = tables[0]
            tbl_pl = TablePayload(
                headers=[str(h) for h in t0["headers"]],
                rows=[[str(c) for c in r] for r in t0["rows"]],
                caption=f"Source: {t0['rel_path']}",
                source_ref=str(t0["rel_path"]),
            )
            tbl_prov.append(
                {
                    "source_id": str(t0["table_id"]),
                    "locator": f"{t0['table_id']}:R001",
                    "quote": " | ".join(str(c) for c in t0["rows"][0]) if t0["rows"] else " | ".join(t0["headers"]),
                }
            )
        slides.append(
            SlideSpec(
                slide_number=4,
                role="quantitative_results",
                action="generate",
                source_slide_number=None,
                title="定量实测性能对比与核心指标增益" if is_zh else "Quantitative Experimental Results Comparison",
                bullets=[e[2] for e in p4[:3]] or ["Exact metrics bound verbatim from dataset."],
                visual_mode="redraw_from_data" if tbl_pl else "text_only",
                exhibit_kind="data_table" if tbl_pl else "experimental_result",
                exhibit_ref=tbl_pl.source_ref if tbl_pl else "",
                table_payload=tbl_pl,
                provenance=tbl_prov + [{"source_id": e[0], "locator": e[1], "quote": e[2]} for e in p4[:2]],
                edit_rationale="Bind exact unrounded CSV metrics into native OOXML table.",
            )
        )

        # Slide 5: Ablation / Trade-offs (if target_n >= 6 or second table present)
        if target_n >= 6 or len(tables) >= 2:
            p5 = _take(0.68, 0.88, 3)
            t_chart: ChartPayload | None = None
            if tables:
                t_chart = self._chart_from_table(tables[min(1, len(tables) - 1)], "bar", "Quantitative Ablation")
            slides.append(
                SlideSpec(
                    slide_number=len(slides) + 1,
                    role="ablation_tradeoffs",
                    action="generate",
                    source_slide_number=None,
                    title="消融验证与关键参数权衡分析" if is_zh else "Ablation Study and Key Trade-offs",
                    bullets=[e[2] for e in p5] or ["Ablation comparison grounded in source measurements."],
                    visual_mode="redraw_from_data" if t_chart else "text_only",
                    exhibit_kind="experimental_result",
                    exhibit_ref=t_chart.source_ref if t_chart else "",
                    chart_payload=t_chart,
                    provenance=[{"source_id": e[0], "locator": e[1], "quote": e[2]} for e in p5[:2]],
                    edit_rationale="Highlight ablation drivers with native data-bound visual.",
                )
            )

        # Slide 6: Limitations & Scope Boundaries
        p6 = _take(0.80, 1.0, 3)
        slides.append(
            SlideSpec(
                slide_number=len(slides) + 1,
                role="limitations_scope",
                action="generate",
                source_slide_number=None,
                title="实验局限、工况边界与后续验证计划" if is_zh else "Limitations, Boundaries, and Future Work",
                bullets=[e[2] for e in p6] or ["Boundary conditions explicitly bounded by provided measurements."],
                provenance=[{"source_id": e[0], "locator": e[1], "quote": e[2]} for e in p6[:2]],
                edit_rationale="Disclose scope boundaries transparently.",
            )
        )

        # Slide 7 (if budget allows): Conclusion & Takeaways
        if len(slides) < target_n:
            summary_bullets = [e[2] for e in (p4[:1] + p6[:1])] or [main_title]
            slides.append(
                SlideSpec(
                    slide_number=len(slides) + 1,
                    role="conclusion_takeaways",
                    action="generate",
                    source_slide_number=None,
                    title="核心结论与学术贡献总结" if is_zh else "Key Conclusions and Takeaways",
                    bullets=summary_bullets,
                    provenance=[{"source_id": e[0], "locator": e[1], "quote": e[2]} for e in (p4[:1] + p6[:1])],
                    edit_rationale="Synthesize verifiable takeaways for Q&A.",
                )
            )

        return NormalizedBlueprint(
            mode="fresh_generation",
            language=language,
            audience=audience,
            summary=f"{main_title} ({len(slides)} slides)",
            slides=slides,
            deleted_slides=[],
            uncertainties=[],
            source_plan_path="auto_synthesized",
        )

    def _synthesize_edit_blueprint(
        self,
        starting: dict[str, Any],
        text_lines: list[tuple[str, str, str]],
        tables: list[dict[str, Any]],
        language: str,
        audience: str,
        is_zh: bool,
    ) -> NormalizedBlueprint:
        orig_slides = starting.get("slides") or []
        specs: list[SlideSpec] = []
        for idx, sl in enumerate(orig_slides, start=1):
            # Keep untouched slides by default; surgically update middle data slide if CSV provided
            should_edit = bool(tables) and (idx == min(2, len(orig_slides)))
            tbl_pl: TablePayload | None = None
            if should_edit and tables:
                t0 = tables[0]
                tbl_pl = TablePayload(
                    headers=[str(h) for h in t0["headers"]],
                    rows=[[str(c) for c in r] for r in t0["rows"]],
                    caption=f"Source: {t0['rel_path']}",
                    source_ref=str(t0["rel_path"]),
                )
            prov = (
                [{"source_id": text_lines[0][0], "locator": text_lines[0][1], "quote": text_lines[0][2]}]
                if text_lines
                else []
            )
            specs.append(
                SlideSpec(
                    slide_number=idx,
                    role=CANONICAL_ROLES[min(idx - 1, len(CANONICAL_ROLES) - 1)],
                    action="edit" if should_edit else "keep",
                    source_slide_number=int(sl["slide_number"]),
                    title=str(sl.get("title") or f"Slide {idx}"),
                    bullets=list(sl.get("body_lines") or []),
                    visual_mode="redraw_from_data" if tbl_pl else "text_only",
                    exhibit_kind="data_table" if tbl_pl else "narrative_synthesis",
                    exhibit_ref=tbl_pl.source_ref if tbl_pl else "",
                    table_payload=tbl_pl,
                    speaker_notes=str(sl.get("notes_text") or ""),
                    provenance=prov,
                    edit_rationale="Bind verified CSV table in-place." if should_edit else "Preserved untouched from v0 baseline.",
                )
            )
        return NormalizedBlueprint(
            mode="iterative_edit",
            language=language,
            audience=audience,
            summary=f"Surgical iterative update on {starting.get('rel_path', 'starting_deck.pptx')}",
            slides=specs,
            deleted_slides=[],
            uncertainties=[],
            source_plan_path="auto_synthesized_edit",
        )

    @staticmethod
    def _balanced_partition(items: list[str], k: int) -> list[list[str]]:
        """Split items into k symmetric chunks differing in size by at most 1 (no 1-item orphans for n>=2k)."""
        k = max(1, min(k, len(items)))
        q, r = divmod(len(items), k)
        parts: list[list[str]] = []
        pos = 0
        for i in range(k):
            sz = q + (1 if i < r else 0)
            parts.append(items[pos : pos + sz])
            pos += sz
        return parts

    @classmethod
    def _split_bullets_symmetrically(
        cls,
        bullets: list[str],
        body_w: int,
        body_h: int,
        word_cap: int,
        bullet_cap: int = MAX_BULLETS_PER_SLIDE,
    ) -> tuple[float, list[list[str]]]:
        """Enforce <=5 bullets/slide & word/height caps with symmetric balancing (NEVER 1-bullet orphan tails)."""
        if not bullets:
            return 16.0, [[]]
        n = len(bullets)

        def _best_font(ch: list[str]) -> float | None:
            for pt in BODY_FONT_LADDER:
                if TextFitCalculator.estimate_bullets_height(ch, body_w, pt) <= body_h * 0.92:
                    return pt
            return None

        # Single-slide fast path when all density & height gates already pass
        if n <= bullet_cap and weighted_word_count(" ".join(bullets)) <= word_cap:
            pt_one = _best_font(bullets)
            if pt_one is not None:
                return pt_one, [bullets]
        if n <= 1:
            return MIN_FONT_PT, [bullets]

        # Symmetric partitioning: k starts at minimum chunks needed for bullet_cap, capped at n//2 (so every chunk >= 2)
        min_k = max(2, math.ceil(n / max(1, bullet_cap)))
        max_balanced_k = max(min_k, n // 2) if n >= 4 else min_k

        for k in range(min_k, max_balanced_k + 1):
            parts = cls._balanced_partition(bullets, k)
            if all(
                len(p) <= bullet_cap
                and weighted_word_count(" ".join(p)) <= word_cap
                and TextFitCalculator.estimate_bullets_height(p, body_w, MIN_FONT_PT) <= body_h * 0.92
                for p in parts
            ):
                fonts = [_best_font(p) or MIN_FONT_PT for p in parts]
                return min(fonts), parts

        # Fallback: preserve >=2 bullets per chunk at max_balanced_k whenever height fits at 13 pt
        balanced_fallback = cls._balanced_partition(bullets, max_balanced_k)
        if all(
            len(p) <= bullet_cap and TextFitCalculator.estimate_bullets_height(p, body_w, MIN_FONT_PT) <= body_h * 0.95
            for p in balanced_fallback
        ):
            return MIN_FONT_PT, balanced_fallback

        # Extreme long-bullet fallback (still rebalance final 1-item tail when possible)
        _, raw_chunks = TextFitCalculator.fit_or_split_bullets(bullets, body_w, body_h)
        if len(raw_chunks) >= 2 and len(raw_chunks[-1]) == 1 and len(raw_chunks[-2]) >= 3:
            moved = raw_chunks[-2].pop()
            raw_chunks[-1].insert(0, moved)
        return MIN_FONT_PT, raw_chunks

    @staticmethod
    def _derive_continuation_notes(
        parent_notes: str,
        parent_title: str,
        chunks: list[list[str]],
        is_zh: bool,
    ) -> list[str]:
        """Distribute parent speaker notes across split continuation slides without generic boilerplate."""
        n_parts = len(chunks)
        if n_parts <= 1:
            return [parent_notes]
        clean_parent = re.sub(r"\s+", " ", (parent_notes or "").strip())
        if not clean_parent:
            return ["" for _ in range(n_parts)]
        sents = [s.strip() for s in re.split(r"(?<=[.!?。！？])\s+", clean_parent) if s.strip()]
        if len(sents) >= n_parts:
            q, r = divmod(len(sents), n_parts)
            out_notes: list[str] = []
            pos = 0
            for i in range(n_parts):
                sz = q + (1 if i < r else 0)
                seg = " ".join(sents[pos : pos + sz])
                pos += sz
                if i > 0:
                    prefix = (
                        f"承接上一页“{NotesSynthesizer._clean_phrase(parent_title, 48)}”的讨论，"
                        if is_zh
                        else f"Continuing from the previous part of {NotesSynthesizer._clean_phrase(parent_title, 60)}, "
                    )
                    seg = prefix + seg
                out_notes.append(seg)
            return out_notes

        # Single-sentence parent notes: keep parent on Part 1 and craft grounded continuations from parent context + chunk metrics
        derived: list[str] = [clean_parent]
        for idx in range(1, n_parts):
            nums = extract_numeric_tokens(" ".join(chunks[idx]))
            num_hint = (", ".join(nums[:3])) if nums else ""
            if is_zh:
                detail = f"重点衔接并核对本续页涉及的 {num_hint} 等实测依据。" if num_hint else "重点补充本续页余下核心论据与边界说明。"
                derived.append(f"承接上一页关于“{NotesSynthesizer._clean_phrase(parent_title, 54)}”的阐述（第 {idx + 1}/{n_parts} 部分），{detail}")
            else:
                detail = f"highlighting the verified metrics ({num_hint}) carried over to this slide." if num_hint else "completing the remaining supporting evidence and boundary scope."
                derived.append(
                    f"Continuing our discussion of {NotesSynthesizer._clean_phrase(parent_title, 64)} (Part {idx + 1}/{n_parts}), {detail}"
                )
        return derived

    def _enforce_invariants(self, bp: NormalizedBlueprint, snapshot: dict[str, Any]) -> NormalizedBlueprint:
        """Guarantee symmetric <=5-bullet splitting (no 1-bullet orphans), unique roles, and grounded notes."""
        bp.planned_slide_count = len(bp.slides)
        is_zh = bp.language.lower().startswith("zh")
        expanded: list[SlideSpec] = []
        used_roles: set[str] = set()

        # Default placeholder dimensions for overflow estimation (16:9 widescreen)
        title_w = int(WIDE_CX * 0.88)
        title_h = int(WIDE_CY * 0.14)

        for spec in bp.slides:
            # Never split keep slides (preserve starting deck untouched!)
            if spec.action == "keep":
                role = self._make_unique_role(spec.role, used_roles)
                spec.role = role
                expanded.append(spec)
                continue

            has_visual = bool(spec.table_payload or spec.chart_payload or spec.image_path)
            body_w = int(WIDE_CX * (0.41 if has_visual else 0.86))
            body_h = int(WIDE_CY * 0.64)
            spec.title_font_pt = TextFitCalculator.choose_title_font(spec.title, title_w, title_h)

            # Enforce uniform <=5 bullet ceiling on ALL slides (including conclusion & recap) with symmetric balancing
            word_cap = max(70, MAX_WORDS_PER_SLIDE - weighted_word_count(spec.title) - 10)
            font_pt, chunks = self._split_bullets_symmetrically(
                spec.bullets, body_w, body_h, word_cap=word_cap, bullet_cap=MAX_BULLETS_PER_SLIDE
            )
            cont_notes = self._derive_continuation_notes(spec.speaker_notes, spec.title, chunks, is_zh)

            for part_idx, chunk in enumerate(chunks):
                base_role = spec.role if part_idx == 0 else f"{spec.role}_cont{part_idx + 1}"
                role = self._make_unique_role(base_role, used_roles)
                title_text = (
                    spec.title
                    if part_idx == 0
                    else (f"{spec.title}（续 {part_idx + 1}/{len(chunks)}）" if is_zh else f"{spec.title} (Cont. {part_idx + 1}/{len(chunks)})")
                )
                expanded.append(
                    SlideSpec(
                        slide_number=len(expanded) + 1,
                        role=role,
                        action=spec.action if part_idx == 0 else "insert",
                        source_slide_number=spec.source_slide_number if part_idx == 0 else None,
                        title=title_text,
                        subtitle=spec.subtitle if part_idx == 0 else "",
                        bullets=chunk,
                        visual_mode=spec.visual_mode if part_idx == 0 else "text_only",
                        exhibit_kind=spec.exhibit_kind if part_idx == 0 else "narrative_synthesis",
                        exhibit_ref=spec.exhibit_ref if part_idx == 0 else "",
                        table_payload=spec.table_payload if part_idx == 0 else None,
                        chart_payload=spec.chart_payload if part_idx == 0 else None,
                        image_path=spec.image_path if part_idx == 0 else "",
                        speaker_notes=cont_notes[part_idx],
                        provenance=list(spec.provenance),
                        table_citations=list(spec.table_citations) if part_idx == 0 else [],
                        edit_rationale=spec.edit_rationale if part_idx == 0 else "Symmetric continuation split to preserve >=13pt typography and <=5 bullet visual density without truncation.",
                        before_text=spec.before_text if part_idx == 0 else "",
                        after_text=spec.after_text if part_idx == 0 else "",
                        target_font_pt=font_pt,
                        title_font_pt=spec.title_font_pt,
                        kind=spec.kind,
                        requested_visual_mode=spec.requested_visual_mode if part_idx == 0 else "text_only",
                    )
                )

        # Enforce normalized exhibit_kind on text_only slides
        for sp in expanded:
            if sp.visual_mode == "text_only" and sp.table_payload is None and sp.chart_payload is None and not sp.image_path:
                if sp.exhibit_kind in {"schematic_diagram", "data_table"}:
                    sp.exhibit_kind = "narrative_synthesis"

        # Enforce unique, non-repeating speaker notes for all non-keep slides
        seen_notes: set[str] = set()
        for idx, sp in enumerate(expanded):
            sp.slide_number = idx + 1
            if sp.action == "keep" and sp.speaker_notes:
                seen_notes.add(sp.speaker_notes.strip())
                continue
            prev_t = expanded[idx - 1].title if idx > 0 else ""
            next_t = expanded[idx + 1].title if idx + 1 < len(expanded) else ""
            body_joined = "\n".join(sp.bullets)
            note = sp.speaker_notes.strip()
            if (
                not note
                or note in seen_notes
                or NotesSynthesizer.is_too_similar_to_body(note, body_joined, sp.bullets)
            ):
                note = NotesSynthesizer.craft_unique_note(sp, prev_t, next_t, is_zh)
            if note in seen_notes:
                note = f"{note} [Slide {sp.slide_number} / {sp.role}]"
            sp.speaker_notes = note
            seen_notes.add(note)

        bp.slides = expanded
        return bp

    @staticmethod
    def _make_unique_role(role: str, used: set[str]) -> str:
        clean = re.sub(r"[^a-zA-Z0-9_]+", "_", role.strip().lower()).strip("_") or "content_slide"
        cand = clean
        seq = 2
        while cand in used:
            cand = f"{clean}_{seq}"
            seq += 1
        used.add(cand)
        return cand


def _potx_to_pptx_stream(path: Path) -> io.BytesIO:
    """Convert .potx content type in memory so python-pptx opens templates cleanly."""
    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "[Content_Types].xml":
                raw = raw.replace(
                    b"presentationml.template.main+xml",
                    b"presentationml.presentation.main+xml",
                )
            zout.writestr(item, raw)
    buf.seek(0)
    return buf


class PptxNativeComposer:
    """python-pptx composer using strictly native <p:ph> placeholders (bare_txbox == 0)."""

    def compose(
        self,
        bp: NormalizedBlueprint,
        input_dir: Path,
        out_pptx: Path,
        template_path: Path | None,
        starting_deck_path: Path | None,
        work_dir: Path | None = None,
    ) -> dict[str, Any]:
        try:
            from pptx import Presentation  # type: ignore
            from pptx.dml.color import RGBColor  # type: ignore
            from pptx.enum.chart import XL_CHART_TYPE  # type: ignore
            from pptx.chart.data import CategoryChartData  # type: ignore
            from pptx.util import Emu, Pt  # type: ignore
        except ImportError as exc:
            raise ImportError("python-pptx not installed") from exc

        is_edit = (
            bp.mode == "iterative_edit"
            and starting_deck_path is not None
            and starting_deck_path.is_file()
            and (bp.keep_starting_master or template_path is None)
        )
        if is_edit:
            prs = Presentation(str(starting_deck_path))
        elif template_path is not None and template_path.is_file():
            if template_path.suffix.lower() == ".potx":
                prs = Presentation(_potx_to_pptx_stream(template_path))
            else:
                prs = Presentation(str(template_path))
            # Clear template sample slides while preserving masters & layouts
            self._clear_all_slides(prs)
        else:
            prs = Presentation()
            orig_w = max(1, int(prs.slide_width))
            prs.slide_width = Emu(WIDE_CX)
            prs.slide_height = Emu(WIDE_CY)
            self._widen_default_placeholders(prs, WIDE_CX / orig_w)

        self._strip_screen4x3_conflict(prs)
        sld_cx = int(prs.slide_width)
        sld_cy = int(prs.slide_height)

        if is_edit:
            self._apply_surgical_edits(prs, bp, input_dir, work_dir, sld_cx, sld_cy, RGBColor, Pt, Emu, CategoryChartData, XL_CHART_TYPE)
        else:
            for spec in bp.slides:
                layout = self._pick_layout(prs, spec)
                slide = prs.slides.add_slide(layout)
                self._populate_slide(slide, spec, input_dir, work_dir, sld_cx, sld_cy, RGBColor, Pt, Emu, CategoryChartData, XL_CHART_TYPE, is_in_place=False)

        out_pptx.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(out_pptx))
        return {
            "backend": "python_pptx",
            "mode": "iterative_edit" if is_edit else "fresh_generation",
            "slide_count": len(prs.slides),
        }

    def _strip_screen4x3_conflict(self, prs: Any) -> None:
        sld_sz = prs.element.find(f"{{{NS_P}}}sldSz")
        if sld_sz is not None:
            cx = int(sld_sz.attrib.get("cx", str(WIDE_CX)))
            cy = int(sld_sz.attrib.get("cy", str(WIDE_CY)))
            if cx / max(cy, 1) >= 1.5 and sld_sz.attrib.get("type") == "screen4x3":
                del sld_sz.attrib["type"]

    @staticmethod
    def _widen_default_placeholders(prs: Any, scale_x: float) -> None:
        if scale_x <= 1.01:
            return
        for lay in prs.slide_layouts:
            for ph in lay.placeholders:
                try:
                    ph.left = int(round(int(ph.left) * scale_x))
                    ph.width = int(round(int(ph.width) * scale_x))
                    ptype = str(ph.placeholder_format.type)
                    if "TITLE" in ptype and "CENTER" not in ptype and "SUBTITLE" not in ptype:
                        ph.top = int(0.35 * EMU_PER_IN)
                        ph.height = int(0.95 * EMU_PER_IN)
                    elif any(k in ptype for k in ("BODY", "OBJECT")) and "SUBTITLE" not in ptype:
                        ph.top = int(1.42 * EMU_PER_IN)
                        ph.height = int(5.45 * EMU_PER_IN)
                except Exception:  # noqa: BLE001
                    pass

    def _clear_all_slides(self, prs: Any) -> None:
        sld_id_lst = prs.slides._sldIdLst
        for sld_id in list(sld_id_lst):
            rid = sld_id.get(qn("r", "id"))
            if rid:
                prs.part.drop_rel(rid)
            sld_id_lst.remove(sld_id)

    def _pick_layout(self, prs: Any, spec: SlideSpec) -> Any:
        layouts = list(prs.slide_layouts)
        if not layouts:
            raise RuntimeError("Presentation has no slide_layouts")
        cover_chars = len(spec.subtitle) + sum(len(b) for b in spec.bullets)
        wants_cover = (
            spec.role in {"title_hook", "title", "cover"}
            and not (spec.table_payload or spec.chart_payload or spec.image_path)
            and cover_chars <= 220
        )
        wants_two = bool((spec.table_payload or spec.chart_payload or spec.image_path) and spec.bullets)

        scored: list[tuple[int, int, Any]] = []
        for idx, lay in enumerate(layouts):
            phs = list(lay.placeholders)
            ph_types = [str(p.placeholder_format.type) for p in phs]
            lay_name_low = str(getattr(lay, "name", "") or "").lower()
            is_cover_layout = (
                any("CENTER_TITLE" in t or "SUBTITLE" in t for t in ph_types)
                or "title slide" in lay_name_low
                or "封面" in lay_name_low
            )
            has_title = any("TITLE" in t and "SUBTITLE" not in t for t in ph_types)
            body_cnt = sum(
                1
                for t in ph_types
                if "SUBTITLE" not in t
                and any(k in t for k in ("BODY", "OBJECT", "PICTURE", "TABLE", "CHART"))
            )
            score = 0
            if wants_cover:
                if is_cover_layout:
                    score += 70
                elif has_title:
                    score += 20
            else:
                if is_cover_layout:
                    score -= 50
                if wants_two:
                    if has_title and body_cnt >= 2:
                        score += 75
                    elif has_title and body_cnt == 1:
                        score += 55
                else:
                    if has_title and body_cnt == 1:
                        score += 75
                    elif has_title and body_cnt >= 2:
                        score += 55
                    elif has_title:
                        score += 20
            if not phs:
                score -= 100
            scored.append((score, -idx, lay))
        scored.sort(reverse=True)
        return scored[0][2]

    def _find_title_and_body_placeholders(self, slide: Any) -> tuple[Any | None, list[Any]]:
        title_ph = None
        bodies: list[Any] = []
        for ph in slide.placeholders:
            ptype = str(ph.placeholder_format.type)
            if any(k in ptype for k in ("DATE", "FOOTER", "SLIDE_NUMBER", "HEADER")):
                continue
            if ("TITLE" in ptype and "SUBTITLE" not in ptype) and title_ph is None:
                title_ph = ph
            else:
                bodies.append(ph)
        bodies.sort(key=lambda p: (int(getattr(p, "left", 0) or 0), int(p.placeholder_format.idx)))
        return title_ph, bodies

    def _populate_slide(
        self,
        slide: Any,
        spec: SlideSpec,
        input_dir: Path,
        work_dir: Path | None,
        sld_cx: int,
        sld_cy: int,
        RGBColor: Any,
        Pt: Any,
        Emu: Any,
        CategoryChartData: Any,
        XL_CHART_TYPE: Any,
        is_in_place: bool,
    ) -> None:
        title_ph, body_phs = self._find_title_and_body_placeholders(slide)
        has_visual = bool(spec.table_payload or spec.chart_payload or spec.image_path)

        # 1. Populate title placeholder (never bare textbox!)
        if title_ph is not None and title_ph.has_text_frame:
            tf = title_ph.text_frame
            tf.word_wrap = True
            tf.clear()
            p0 = tf.paragraphs[0]
            run = p0.add_run()
            run.text = spec.title
            run.font.size = Pt(max(MIN_FONT_PT, spec.title_font_pt))
            run.font.bold = True

        # 2. Populate primary body placeholder (and subtitle on cover)
        content_lines = ([spec.subtitle] if spec.subtitle else []) + list(spec.bullets)
        visual_box: CanvasBox | None = None

        if body_phs:
            primary_body = body_phs[0]
            if has_visual and len(body_phs) >= 2:
                # Two-column template layout: left placeholder for text, right placeholder region for visual
                right_ph = body_phs[1]
                visual_box = CanvasBox(
                    x=int(right_ph.left),
                    y=int(right_ph.top),
                    cx=int(right_ph.width),
                    cy=int(right_ph.height),
                )
                self._remove_shape_element(right_ph)
                for extra in body_phs[2:]:
                    if not is_in_place:
                        self._remove_shape_element(extra)
            elif has_visual:
                # Single body placeholder: split cleanly into left text (40%) + >=0.36" gutter + right visual (56%)
                bx = int(primary_body.left)
                by = int(primary_body.top)
                bcx = int(primary_body.width)
                bcy = int(primary_body.height)
                gutter = int(0.36 * EMU_PER_IN)
                if content_lines:
                    left_w = int((bcx - gutter) * 0.40)
                    right_w = bcx - gutter - left_w
                    primary_body.width = Emu(left_w)
                    visual_box = CanvasBox(x=bx + left_w + gutter, y=by, cx=right_w, cy=bcy)
                else:
                    visual_box = CanvasBox(x=bx, y=by, cx=bcx, cy=bcy)
                    if not is_in_place:
                        self._remove_shape_element(primary_body)
                        primary_body = None
            else:
                for extra in body_phs[1:]:
                    if not is_in_place:
                        self._remove_shape_element(extra)

            if primary_body is not None and primary_body.has_text_frame and content_lines:
                tf = primary_body.text_frame
                tf.word_wrap = True
                tf.clear()
                # Re-verify fit against actual placeholder dimensions
                eff_pt = max(MIN_FONT_PT, spec.target_font_pt)
                for cand_pt in BODY_FONT_LADDER:
                    if cand_pt <= eff_pt and TextFitCalculator.estimate_bullets_height(
                        content_lines, int(primary_body.width), cand_pt
                    ) <= int(primary_body.height) * 0.94:
                        eff_pt = cand_pt
                        break
                else:
                    eff_pt = MIN_FONT_PT
                for idx_l, line in enumerate(content_lines):
                    para = tf.paragraphs[0] if idx_l == 0 else tf.add_paragraph()
                    para.space_after = Pt(6)
                    r = para.add_run()
                    r.text = line
                    r.font.size = Pt(eff_pt)
            elif primary_body is not None and not content_lines and not is_in_place:
                self._remove_shape_element(primary_body)

        # 3. Attach native OOXML Table / Chart (or BOTH stacked non-overlapping!) / Original Image in visual_box
        if has_visual:
            safe_bottom = sld_cy - int(0.48 * EMU_PER_IN)
            title_bot = int(1.38 * EMU_PER_IN)
            if title_ph is not None:
                try:
                    title_bot = max(title_bot, int(title_ph.top) + int(title_ph.height) + int(0.12 * EMU_PER_IN))
                except Exception:  # noqa: BLE001
                    pass
            if visual_box is None:
                visual_box = CanvasBox(
                    x=int(sld_cx * 0.48),
                    y=title_bot,
                    cx=int(sld_cx * 0.46),
                    cy=max(int(3.6 * EMU_PER_IN), safe_bottom - title_bot),
                )
            visual_box = visual_box.clamped(sld_cx, sld_cy, margin=int(0.35 * EMU_PER_IN))
            # Guarantee ample vertical height for stacked chart+table & clean >=0.48" footer clearance
            eff_y = min(visual_box.y, max(title_bot, int(1.42 * EMU_PER_IN)))
            if visual_box.bottom > safe_bottom or (spec.chart_payload is not None and spec.table_payload is not None and visual_box.cy < int(4.4 * EMU_PER_IN)):
                eff_cy = max(int(3.2 * EMU_PER_IN), safe_bottom - eff_y)
                visual_box = CanvasBox(visual_box.x, eff_y, visual_box.cx, eff_cy)
            if spec.chart_payload is not None and spec.table_payload is not None:
                vgap = int(0.18 * EMU_PER_IN)
                avail_h = max(int(3.2 * EMU_PER_IN), safe_bottom - visual_box.y)
                top_h = max(int(2.35 * EMU_PER_IN), int((avail_h - vgap) * 0.56))
                bot_h = max(int(1.45 * EMU_PER_IN), avail_h - vgap - top_h)
                if visual_box.y + top_h + vgap + bot_h > safe_bottom:
                    bot_h = max(int(1.25 * EMU_PER_IN), safe_bottom - visual_box.y - top_h - vgap)
                chart_box = CanvasBox(visual_box.x, visual_box.y, visual_box.cx, top_h)
                table_box = CanvasBox(visual_box.x, visual_box.y + top_h + vgap, visual_box.cx, bot_h)
                self._add_native_chart(slide, spec.chart_payload, chart_box, RGBColor, Pt, Emu, CategoryChartData, XL_CHART_TYPE)
                self._add_native_table(slide, spec.table_payload, table_box, RGBColor, Pt, Emu)
            elif spec.chart_payload is not None:
                self._add_native_chart(slide, spec.chart_payload, visual_box, RGBColor, Pt, Emu, CategoryChartData, XL_CHART_TYPE)
            elif spec.table_payload is not None:
                self._add_native_table(slide, spec.table_payload, visual_box, RGBColor, Pt, Emu)
            elif spec.image_path:
                img_file = input_dir / spec.image_path
                if not img_file.is_file() and work_dir is not None:
                    alt_w = work_dir / spec.image_path
                    if alt_w.is_file():
                        img_file = alt_w
                if img_file.is_file():
                    self._add_locked_picture(slide, img_file, visual_box, Emu)

        # 4. Write physically separated speaker notes into notesSlide
        if spec.speaker_notes:
            notes_slide = slide.notes_slide
            ntf = notes_slide.notes_text_frame
            if ntf is not None:
                ntf.clear()
                ntf.paragraphs[0].text = spec.speaker_notes
            else:
                self._inject_notes_placeholder_xml(notes_slide, spec.speaker_notes)

    @staticmethod
    def _inject_notes_placeholder_xml(notes_slide: Any, text: str) -> None:
        try:
            from pptx.oxml import parse_xml  # type: ignore

            esc = (
                text.replace("&", "&amp;")
                .replace("<", "&lt;")
                .replace(">", "&gt;")
                .replace('"', "&quot;")
            )
            sp_xml = (
                f'<p:sp xmlns:p="{NS_P}" xmlns:a="{NS_A}">'
                '<p:nvSpPr><p:cNvPr id="90" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
                '<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>'
                f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="1200"/><a:t>{esc}</a:t></a:r></a:p></p:txBody></p:sp>'
            )
            notes_slide.shapes._spTree.append(parse_xml(sp_xml))
        except Exception:  # noqa: BLE001
            pass

    def _add_native_table(
        self,
        slide: Any,
        payload: TablePayload,
        box: CanvasBox,
        RGBColor: Any,
        Pt: Any,
        Emu: Any,
    ) -> None:
        ncols = max(1, len(payload.headers))
        data_rows = payload.rows[:10]
        has_caption = bool(payload.caption)
        nrows = 1 + len(data_rows) + (1 if has_caption else 0)
        row_h = min(int(box.cy / max(nrows, 1)), int(0.55 * EMU_PER_IN))
        tbl_h = min(box.cy, max(row_h * nrows, int(1.6 * EMU_PER_IN)))

        gf = slide.shapes.add_table(nrows, ncols, Emu(box.x), Emu(box.y), Emu(box.cx), Emu(tbl_h))
        tbl = gf.table
        # Content-proportional column widths so headers and values wrap cleanly without mashing
        col_weights: list[float] = []
        for ci in range(ncols):
            h_len = _visual_units(str(payload.headers[ci]) if ci < len(payload.headers) else "")
            cell_max = max(
                (_visual_units(str(r[ci])) for r in data_rows if ci < len(r)),
                default=4.0,
            )
            w_val = max(6.0, min(22.0, max(h_len * 0.85, cell_max * 1.15)))
            if ci == 0:
                w_val = max(w_val, 10.0)
            col_weights.append(w_val)
        tot_w = sum(col_weights) or float(ncols)
        assigned = 0
        for ci in range(ncols):
            cw = int(box.cx * (col_weights[ci] / tot_w)) if ci < ncols - 1 else max(int(0.5 * EMU_PER_IN), box.cx - assigned)
            tbl.columns[ci].width = Emu(cw)
            assigned += cw

        header_bg = RGBColor(0x1B, 0x36, 0x5D)
        header_fg = RGBColor(0xFF, 0xFF, 0xFF)
        zebra_a = RGBColor(0xFF, 0xFF, 0xFF)
        zebra_b = RGBColor(0xF0, 0xF4, 0xF8)
        body_fg = RGBColor(0x1A, 0x20, 0x2C)
        cap_bg = RGBColor(0xE6, 0xEE, 0xF6)
        pad_lr = Emu(45720)
        pad_tb = Emu(27432)

        def _prep_cell(cell_obj: Any, bg_rgb: Any) -> Any:
            cell_obj.fill.solid()
            cell_obj.fill.fore_color.rgb = bg_rgb
            cell_obj.margin_left = pad_lr
            cell_obj.margin_right = pad_lr
            cell_obj.margin_top = pad_tb
            cell_obj.margin_bottom = pad_tb
            cell_obj.text = ""
            cell_obj.text_frame.word_wrap = True
            return cell_obj.text_frame.paragraphs[0]

        for ci, htxt in enumerate(payload.headers[:ncols]):
            p = _prep_cell(tbl.cell(0, ci), header_bg)
            r = p.add_run()
            r.text = str(htxt)
            r.font.bold = True
            r.font.size = Pt(MIN_FONT_PT)
            r.font.color.rgb = header_fg

        for ri, row in enumerate(data_rows, start=1):
            bg = zebra_a if ri % 2 == 1 else zebra_b
            for ci in range(ncols):
                val = str(row[ci]) if ci < len(row) else ""
                p = _prep_cell(tbl.cell(ri, ci), bg)
                r = p.add_run()
                r.text = val
                r.font.size = Pt(MIN_FONT_PT)
                r.font.color.rgb = body_fg

        if has_caption:
            cap_row = nrows - 1
            if ncols > 1:
                tbl.cell(cap_row, 0).merge(tbl.cell(cap_row, ncols - 1))
            p = _prep_cell(tbl.cell(cap_row, 0), cap_bg)
            r = p.add_run()
            r.text = payload.caption
            r.font.italic = True
            r.font.size = Pt(MIN_FONT_PT)
            r.font.color.rgb = body_fg

    def _add_native_chart(
        self,
        slide: Any,
        payload: ChartPayload,
        box: CanvasBox,
        RGBColor: Any,
        Pt: Any,
        Emu: Any,
        CategoryChartData: Any,
        XL_CHART_TYPE: Any,
    ) -> None:
        is_zh_chart = bool(re.search(r"[\u4e00-\u9fff]", f"{payload.title} {' '.join(payload.categories)}"))
        clean_title = humanize_series_label(payload.title, is_zh=is_zh_chart) if "_" in (payload.title or "") else payload.title
        cdata = CategoryChartData()
        cdata.categories = payload.categories
        clean_series_names: list[str] = []
        all_vals: list[float] = []
        for s in payload.series:
            sname = humanize_series_label(str(s.get("name") or "Series"), is_zh=is_zh_chart)
            vals = [float(v) for v in s.get("values") or []]
            clean_series_names.append(sname)
            all_vals.extend(vals)
            cdata.add_series(sname, vals)
        ctype = XL_CHART_TYPE.LINE_MARKERS if "line" in payload.chart_type.lower() else XL_CHART_TYPE.COLUMN_CLUSTERED
        chart_shape = slide.shapes.add_chart(ctype, Emu(box.x), Emu(box.y), Emu(box.cx), Emu(box.cy), cdata)
        chart = chart_shape.chart
        dark_ink = RGBColor(0x1A, 0x20, 0x2C)
        chart.has_legend = len(payload.series) > 1
        if chart.has_legend:
            try:
                chart.legend.font.size = Pt(MIN_FONT_PT)
                chart.legend.font.color.rgb = dark_ink
            except Exception:  # noqa: BLE001
                pass
        if clean_title:
            chart.has_title = True
            chart.chart_title.text_frame.text = clean_title
            for p in chart.chart_title.text_frame.paragraphs:
                p.font.size = Pt(14)
                p.font.bold = True
                p.font.color.rgb = dark_ink
        is_pct_chart = (
            payload.unit == "pct"
            or "%" in f"{clean_title} {' '.join(clean_series_names)}"
            or "选择性" in f"{clean_title} {' '.join(clean_series_names)}"
            or "selectiv" in f"{clean_title} {' '.join(clean_series_names)}".lower()
        )
        if is_pct_chart and all_vals and min(all_vals) >= 0.0 and max(all_vals) <= 100.0:
            try:
                chart.value_axis.minimum_scale = 0.0
                chart.value_axis.maximum_scale = 100.0
                chart.value_axis.major_unit = 20.0
            except Exception:  # noqa: BLE001
                pass
        for ax_attr in ("category_axis", "value_axis"):
            try:
                ax = getattr(chart, ax_attr, None)
                if ax is not None:
                    ax.tick_labels.font.size = Pt(MIN_FONT_PT)
                    ax.tick_labels.font.color.rgb = dark_ink
            except Exception:  # noqa: BLE001
                pass
        for plot in chart.plots:
            plot.has_data_labels = True
            try:
                plot.data_labels.font.size = Pt(MIN_FONT_PT)
                plot.data_labels.font.color.rgb = dark_ink
            except Exception:  # noqa: BLE001
                pass

    def _add_locked_picture(self, slide: Any, img_file: Path, box: CanvasBox, Emu: Any) -> None:
        w_px, h_px = 4, 3
        try:
            from PIL import Image  # type: ignore

            with Image.open(img_file) as im:
                w_px, h_px = im.size
        except Exception:  # noqa: BLE001
            pass
        aspect = w_px / max(h_px, 1)
        if box.cx / max(box.cy, 1) >= aspect:
            draw_h = box.cy
            draw_w = int(draw_h * aspect)
        else:
            draw_w = box.cx
            draw_h = int(draw_w / max(aspect, 0.1))
        dx = box.x + (box.cx - draw_w) // 2
        dy = box.y + (box.cy - draw_h) // 2
        slide.shapes.add_picture(str(img_file), Emu(dx), Emu(dy), width=Emu(draw_w), height=Emu(draw_h))

    def _apply_surgical_edits(
        self,
        prs: Any,
        bp: NormalizedBlueprint,
        input_dir: Path,
        work_dir: Path | None,
        sld_cx: int,
        sld_cy: int,
        RGBColor: Any,
        Pt: Any,
        Emu: Any,
        CategoryChartData: Any,
        XL_CHART_TYPE: Any,
    ) -> None:
        sld_id_lst = prs.slides._sldIdLst
        orig_ids = list(sld_id_lst)
        orig_slides = list(prs.slides)
        id_by_orig_num = {idx + 1: orig_ids[idx] for idx in range(len(orig_ids))}
        slide_by_orig_num = {idx + 1: orig_slides[idx] for idx in range(len(orig_slides))}

        final_order_ids: list[Any] = []
        used_orig_nums: set[int] = set()

        for spec in bp.slides:
            match spec.action:
                case "keep":
                    src = spec.source_slide_number
                    if src in id_by_orig_num:
                        final_order_ids.append(id_by_orig_num[src])
                        used_orig_nums.add(src)
                case "edit":
                    src = spec.source_slide_number
                    if src in slide_by_orig_num:
                        target_slide = slide_by_orig_num[src]
                        self._populate_slide(
                            target_slide, spec, input_dir, work_dir, sld_cx, sld_cy,
                            RGBColor, Pt, Emu, CategoryChartData, XL_CHART_TYPE, is_in_place=True
                        )
                        final_order_ids.append(id_by_orig_num[src])
                        used_orig_nums.add(src)
                    else:
                        lay = self._pick_layout(prs, spec)
                        new_sl = prs.slides.add_slide(lay)
                        self._populate_slide(
                            new_sl, spec, input_dir, work_dir, sld_cx, sld_cy,
                            RGBColor, Pt, Emu, CategoryChartData, XL_CHART_TYPE, is_in_place=False
                        )
                        final_order_ids.append(list(sld_id_lst)[-1])
                case _:
                    lay = self._pick_layout(prs, spec)
                    new_sl = prs.slides.add_slide(lay)
                    self._populate_slide(
                        new_sl, spec, input_dir, work_dir, sld_cx, sld_cy,
                        RGBColor, Pt, Emu, CategoryChartData, XL_CHART_TYPE, is_in_place=False
                    )
                    final_order_ids.append(list(sld_id_lst)[-1])

        # Drop deleted or unreferenced original slides cleanly without harming masters
        for orig_num, sld_id in id_by_orig_num.items():
            if orig_num not in used_orig_nums or orig_num in bp.deleted_slides:
                rid = sld_id.get(qn("r", "id"))
                if rid:
                    try:
                        prs.part.drop_rel(rid)
                    except KeyError:
                        pass
                if sld_id.getparent() is sld_id_lst:
                    sld_id_lst.remove(sld_id)

        # Reorder <p:sldIdLst> to exact blueprint order
        for sld_id in list(sld_id_lst):
            sld_id_lst.remove(sld_id)
        for sld_id in final_order_ids:
            sld_id_lst.append(sld_id)

    @staticmethod
    def _remove_shape_element(shape: Any) -> None:
        el = shape._element
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


class OoxmlZipComposer:
    """100% pure-stdlib PresentationML ZIP composer & surgical editor (zero third-party deps)."""

    def compose(
        self,
        bp: NormalizedBlueprint,
        out_pptx: Path,
        starting_deck_path: Path | None = None,
    ) -> dict[str, Any]:
        if bp.mode == "iterative_edit" and starting_deck_path is not None and starting_deck_path.is_file():
            return self._edit_existing_zip(bp, starting_deck_path, out_pptx)
        return self._build_fresh_zip(bp, out_pptx)

    def _build_fresh_zip(self, bp: NormalizedBlueprint, out_pptx: Path) -> dict[str, Any]:
        out_pptx.parent.mkdir(parents=True, exist_ok=True)
        slides = bp.slides
        with zipfile.ZipFile(out_pptx, "w", zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("[Content_Types].xml", self._content_types_xml(len(slides)))
            zf.writestr("_rels/.rels", self._root_rels_xml())
            zf.writestr("ppt/presentation.xml", self._presentation_xml(len(slides)))
            zf.writestr("ppt/_rels/presentation.xml.rels", self._presentation_rels_xml(len(slides)))
            zf.writestr("ppt/theme/theme1.xml", self._theme_xml())
            zf.writestr("ppt/slideMasters/slideMaster1.xml", self._slide_master_xml())
            zf.writestr("ppt/slideMasters/_rels/slideMaster1.xml.rels", self._slide_master_rels_xml())
            zf.writestr("ppt/slideLayouts/slideLayout1.xml", self._slide_layout_xml("Title Slide", is_cover=True))
            zf.writestr("ppt/slideLayouts/_rels/slideLayout1.xml.rels", self._layout_rels_xml())
            zf.writestr("ppt/slideLayouts/slideLayout2.xml", self._slide_layout_xml("Title and Content", is_cover=False))
            zf.writestr("ppt/slideLayouts/_rels/slideLayout2.xml.rels", self._layout_rels_xml())
            zf.writestr("ppt/notesMasters/notesMaster1.xml", self._notes_master_xml())
            zf.writestr("ppt/notesMasters/_rels/notesMaster1.xml.rels", self._notes_master_rels_xml())

            for idx, spec in enumerate(slides, start=1):
                is_cover = spec.role == "title_hook" and spec.table_payload is None
                layout_num = 1 if is_cover else 2
                zf.writestr(f"ppt/slides/slide{idx}.xml", self._slide_xml(spec, is_cover))
                zf.writestr(f"ppt/slides/_rels/slide{idx}.xml.rels", self._slide_rels_xml(layout_num, idx))
                zf.writestr(f"ppt/notesSlides/notesSlide{idx}.xml", self._notes_slide_xml(spec.speaker_notes, idx))
                zf.writestr(f"ppt/notesSlides/_rels/notesSlide{idx}.xml.rels", self._notes_slide_rels_xml(idx))

        return {"backend": "stdlib_ooxml", "mode": "fresh_generation", "slide_count": len(slides)}

    def _edit_existing_zip(self, bp: NormalizedBlueprint, src_pptx: Path, out_pptx: Path) -> dict[str, Any]:
        """Pure-stdlib surgical edit: copies keep slides byte-for-byte unchanged, updates edit slides in XML."""
        out_pptx.parent.mkdir(parents=True, exist_ok=True)
        with zipfile.ZipFile(src_pptx, "r") as zin:
            parts = {name: zin.read(name) for name in zin.namelist()}

        pres_root = ET.fromstring(parts["ppt/presentation.xml"])
        pres_rels_root = ET.fromstring(parts["ppt/_rels/presentation.xml.rels"])
        rid_to_target = {
            rel.attrib["Id"]: posixpath.normpath(posixpath.join("ppt", rel.attrib["Target"].lstrip("/")))
            for rel in pres_rels_root.findall(f"{{{NS_REL}}}Relationship")
            if "Id" in rel.attrib and "Target" in rel.attrib
        }
        sld_id_lst = pres_root.find(f"{{{NS_P}}}sldIdLst")
        orig_sld_ids = list(sld_id_lst.findall(f"{{{NS_P}}}sldId")) if sld_id_lst is not None else []
        orig_map = {idx + 1: el for idx, el in enumerate(orig_sld_ids)}

        for spec in bp.slides:
            if spec.action == "edit" and spec.source_slide_number in orig_map:
                rid = orig_map[spec.source_slide_number].attrib.get(qn("r", "id"), "")
                spart = rid_to_target.get(rid, "")
                if spart in parts:
                    parts[spart] = self._patch_slide_xml_placeholders(parts[spart], spec)

        # Preserve order / drops cleanly
        if sld_id_lst is not None:
            desired_els = [
                orig_map[s.source_slide_number]
                for s in bp.slides
                if s.source_slide_number in orig_map and s.source_slide_number not in bp.deleted_slides
            ]
            if desired_els:
                for ch in list(sld_id_lst):
                    sld_id_lst.remove(ch)
                for ch in desired_els:
                    sld_id_lst.append(ch)
            # Strip screen4x3 conflict if widescreen
            sld_sz = pres_root.find(f"{{{NS_P}}}sldSz")
            if sld_sz is not None and sld_sz.attrib.get("type") == "screen4x3":
                cx = int(sld_sz.attrib.get("cx", str(WIDE_CX)))
                cy = int(sld_sz.attrib.get("cy", str(WIDE_CY)))
                if cx / max(cy, 1) >= 1.5:
                    del sld_sz.attrib["type"]
            parts["ppt/presentation.xml"] = ET.tostring(pres_root, encoding="utf-8", xml_declaration=True)

        with zipfile.ZipFile(out_pptx, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, raw in parts.items():
                zout.writestr(name, raw)

        return {"backend": "stdlib_ooxml", "mode": "iterative_edit", "slide_count": len(bp.slides)}

    def _patch_slide_xml_placeholders(self, raw_xml: bytes, spec: SlideSpec) -> bytes:
        root = ET.fromstring(raw_xml)
        updated_title = False
        updated_body = False
        for sp in root.findall(f".//{{{NS_P}}}sp"):
            ph = sp.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
            if ph is None:
                continue
            ptype = ph.attrib.get("type", "body")
            tx_body = sp.find(f"{{{NS_P}}}txBody")
            if tx_body is None:
                continue
            if ptype in {"title", "ctrTitle"} and not updated_title:
                self._replace_txbody_paragraphs(tx_body, [spec.title], int(max(MIN_FONT_PT, spec.title_font_pt) * 100), bold=True)
                updated_title = True
            elif ptype not in {"dt", "ftr", "sldNum", "title", "ctrTitle"} and not updated_body:
                self._replace_txbody_paragraphs(tx_body, spec.bullets or [spec.subtitle], int(max(MIN_FONT_PT, spec.target_font_pt) * 100), bold=False)
                updated_body = True
        return ET.tostring(root, encoding="utf-8", xml_declaration=True)

    @staticmethod
    def _replace_txbody_paragraphs(tx_body: ET.Element, lines: list[str], sz_hundredths: int, bold: bool) -> None:
        for p in list(tx_body.findall(f"{{{NS_A}}}p")):
            tx_body.remove(p)
        for line in (lines or [""]):
            p = ET.SubElement(tx_body, qn("a", "p"))
            r = ET.SubElement(p, qn("a", "r"))
            rpr = ET.SubElement(r, qn("a", "rPr"), {"lang": "zh-CN", "sz": str(max(1300, sz_hundredths))})
            if bold:
                rpr.attrib["b"] = "1"
            t = ET.SubElement(r, qn("a", "t"))
            t.text = line

    @staticmethod
    def _esc(text: str) -> str:
        return (
            text.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
        )

    def _content_types_xml(self, n_slides: int) -> bytes:
        overrides = [
            '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
            '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
            '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
            '<Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
            '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/>',
            '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        ]
        for i in range(1, n_slides + 1):
            overrides.append(f'<Override PartName="/ppt/slides/slide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>')
            overrides.append(f'<Override PartName="/ppt/notesSlides/notesSlide{i}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>')
        xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Types xmlns="{NS_CT}">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            + "".join(overrides)
            + "</Types>"
        )
        return xml.encode("utf-8")

    def _root_rels_xml(self) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{NS_REL}">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>'
            "</Relationships>"
        ).encode("utf-8")

    def _presentation_xml(self, n_slides: int) -> bytes:
        sld_ids = "".join(
            f'<p:sldId id="{255 + i}" r:id="rId{i + 3}"/>'
            for i in range(1, n_slides + 1)
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:presentation xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
            '<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>'
            '<p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>'
            f'<p:sldIdLst>{sld_ids}</p:sldIdLst>'
            f'<p:sldSz cx="{WIDE_CX}" cy="{WIDE_CY}"/>'
            '<p:notesSz cx="6858000" cy="9144000"/>'
            "</p:presentation>"
        ).encode("utf-8")

    def _presentation_rels_xml(self, n_slides: int) -> bytes:
        rels = [
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/>',
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
        ]
        for i in range(1, n_slides + 1):
            rels.append(f'<Relationship Id="rId{i + 3}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide{i}.xml"/>')
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{NS_REL}">' + "".join(rels) + "</Relationships>"
        ).encode("utf-8")

    def _theme_xml(self) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<a:theme xmlns:a="{NS_A}" name="SlideAtelierTheme">'
            '<a:themeElements>'
            '<a:clrScheme name="AcademicNavy">'
            '<a:dk1><a:srgbClr val="1A202C"/></a:dk1>'
            '<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>'
            '<a:dk2><a:srgbClr val="1B365D"/></a:dk2>'
            '<a:lt2><a:srgbClr val="F2F5F9"/></a:lt2>'
            '<a:accent1><a:srgbClr val="1B365D"/></a:accent1>'
            '<a:accent2><a:srgbClr val="2B6CB0"/></a:accent2>'
            '<a:accent3><a:srgbClr val="2F855A"/></a:accent3>'
            '<a:accent4><a:srgbClr val="B7791F"/></a:accent4>'
            '<a:accent5><a:srgbClr val="9B2C2C"/></a:accent5>'
            '<a:accent6><a:srgbClr val="4A5568"/></a:accent6>'
            '<a:hlink><a:srgbClr val="2B6CB0"/></a:hlink>'
            '<a:folHlink><a:srgbClr val="553C9A"/></a:folHlink>'
            '</a:clrScheme>'
            '<a:fontScheme name="AcademicSans">'
            '<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Noto Sans CJK SC"/><a:cs typeface=""/></a:majorFont>'
            '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Noto Sans CJK SC"/><a:cs typeface=""/></a:minorFont>'
            '</a:fontScheme>'
            '<a:fmtScheme name="Clean"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>'
            '<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>'
            '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
            '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme>'
            '</a:themeElements></a:theme>'
        ).encode("utf-8")

    def _slide_master_xml(self) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldMaster xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
            '<p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>'
            '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="365760"/><a:ext cx="11094720" cy="960120"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
            '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="548640" y="1508760"/><a:ext cx="11094720" cy="4663440"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
            '</p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst>'
            '</p:sldMaster>'
        ).encode("utf-8")

    def _slide_master_rels_xml(self) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{NS_REL}">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>'
            '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>'
            '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
            "</Relationships>"
        ).encode("utf-8")

    def _slide_layout_xml(self, name: str, is_cover: bool) -> bytes:
        t_type = "ctrTitle" if is_cover else "title"
        b_type = "subTitle" if is_cover else "body"
        t_y = 1828800 if is_cover else 365760
        b_y = 3200400 if is_cover else 1508760
        b_cy = 2286000 if is_cover else 4663440
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sldLayout xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}" type="{"title" if is_cover else "obj"}">'
            f'<p:cSld name="{self._esc(name)}"><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="{t_type}"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="548640" y="{t_y}"/><a:ext cx="11094720" cy="1005840"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="{b_type}" idx="1"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="548640" y="{b_y}"/><a:ext cx="11094720" cy="{b_cy}"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
            '</p:spTree></p:cSld></p:sldLayout>'
        ).encode("utf-8")

    def _layout_rels_xml(self) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{NS_REL}">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>'
            "</Relationships>"
        ).encode("utf-8")

    def _notes_master_xml(self) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:notesMaster xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}">'
            '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="685800" y="4343400"/><a:ext cx="5486400" cy="4114800"/></a:xfrm></p:spPr>'
            '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="zh-CN"/></a:p></p:txBody></p:sp>'
            '</p:spTree></p:cSld>'
            '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>'
            '</p:notesMaster>'
        ).encode("utf-8")

    def _notes_master_rels_xml(self) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{NS_REL}">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>'
            "</Relationships>"
        ).encode("utf-8")

    def _slide_xml(self, spec: SlideSpec, is_cover: bool) -> bytes:
        t_type = "ctrTitle" if is_cover else "title"
        b_type = "subTitle" if is_cover else "body"
        has_tbl = spec.table_payload is not None
        t_y = 1828800 if is_cover else 365760
        b_y = 3200400 if is_cover else 1508760
        b_cx = 4800000 if has_tbl else 11094720
        b_cy = 2286000 if is_cover else 4663440
        title_sz = int(max(MIN_FONT_PT, spec.title_font_pt) * 100)
        body_sz = int(max(MIN_FONT_PT, spec.target_font_pt) * 100)

        lines = ([spec.subtitle] if spec.subtitle else []) + list(spec.bullets)
        body_paras = "".join(
            f'<a:p><a:r><a:rPr lang="zh-CN" sz="{body_sz}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:rPr>'
            f'<a:t>{self._esc(ln)}</a:t></a:r></a:p>'
            for ln in (lines or [spec.role])
        )
        tbl_xml = self._stdlib_table_xml(spec.table_payload, 5600000, 1508760, 6043360, 4400000) if has_tbl and spec.table_payload else ""
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:sld xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}"><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="{t_type}"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="548640" y="{t_y}"/><a:ext cx="11094720" cy="1005840"/></a:xfrm></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:r><a:rPr lang="zh-CN" sz="{title_sz}" b="1"><a:solidFill><a:schemeClr val="dk2"/></a:solidFill></a:rPr>'
            f'<a:t>{self._esc(spec.title)}</a:t></a:r></a:p></p:txBody></p:sp>'
            f'<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="{b_type}" idx="1"/></p:nvPr></p:nvSpPr>'
            f'<p:spPr><a:xfrm><a:off x="548640" y="{b_y}"/><a:ext cx="{b_cx}" cy="{b_cy}"/></a:xfrm></p:spPr>'
            f'<p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>{body_paras}</p:txBody></p:sp>'
            f'{tbl_xml}'
            '</p:spTree></p:cSld></p:sld>'
        ).encode("utf-8")

    def _stdlib_table_xml(self, pl: TablePayload, x: int, y: int, cx: int, cy: int) -> str:
        ncols = max(1, len(pl.headers))
        col_w = cx // ncols
        rows = [pl.headers, *pl.rows[:10]]
        row_h = min(cy // max(len(rows), 1), 457200)
        grid = "".join(f'<a:gridCol w="{col_w}"/>' for _ in range(ncols))
        tr_parts: list[str] = []
        for r_i, row in enumerate(rows):
            is_hdr = r_i == 0
            bg = "1B365D" if is_hdr else ("FFFFFF" if r_i % 2 == 1 else "F0F4F8")
            fg = "FFFFFF" if is_hdr else "1A202C"
            bold_attr = ' b="1"' if is_hdr else ""
            tcs = []
            for c_i in range(ncols):
                val = self._esc(str(row[c_i]) if c_i < len(row) else "")
                tcs.append(
                    f'<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r>'
                    f'<a:rPr lang="zh-CN" sz="1300"{bold_attr}><a:solidFill><a:srgbClr val="{fg}"/></a:solidFill></a:rPr>'
                    f'<a:t>{val}</a:t></a:r></a:p></a:txBody>'
                    f'<a:tcPr><a:solidFill><a:srgbClr val="{bg}"/></a:solidFill></a:tcPr></a:tc>'
                )
            tr_parts.append(f'<a:tr h="{row_h}">' + "".join(tcs) + "</a:tr>")
        return (
            '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="DataTable"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{row_h * len(rows)}"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">'
            f'<a:tbl><a:tblPr firstRow="1" bandRow="1"/><a:tblGrid>{grid}</a:tblGrid>{"".join(tr_parts)}</a:tbl>'
            "</a:graphicData></a:graphic></p:graphicFrame>"
        )

    def _slide_rels_xml(self, layout_num: int, slide_num: int) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{NS_REL}">'
            f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout{layout_num}.xml"/>'
            f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide{slide_num}.xml"/>'
            "</Relationships>"
        ).encode("utf-8")

    def _notes_slide_xml(self, notes_text: str, slide_num: int) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<p:notes xmlns:a="{NS_A}" xmlns:r="{NS_R}" xmlns:p="{NS_P}"><p:cSld><p:spTree>'
            '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>'
            '<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>'
            '<p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>'
            f'<a:p><a:r><a:rPr lang="zh-CN" sz="1200"/><a:t>{self._esc(notes_text or f"Slide {slide_num} notes.")}</a:t></a:r></a:p>'
            '</p:txBody></p:sp></p:spTree></p:cSld></p:notes>'
        ).encode("utf-8")

    def _notes_slide_rels_xml(self, slide_num: int) -> bytes:
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<Relationships xmlns="{NS_REL}">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="../notesMasters/notesMaster1.xml"/>'
            f'<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="../slides/slide{slide_num}.xml"/>'
            "</Relationships>"
        ).encode("utf-8")


class CompositionOrchestrator:
    """Coordinates blueprint normalization, dual-backend OOXML generation, notes, evidence map, and diff."""

    def run(
        self,
        input_dir: Path,
        work_dir: Path,
        out_dir: Path,
        plan_path: Path | None = None,
        use_stdlib_only: bool = False,
        raw_plan_override: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        out_dir.mkdir(parents=True, exist_ok=True)
        work_dir.mkdir(parents=True, exist_ok=True)

        snapshot, err = read_json_safe(work_dir / WORK_MASTER_SPEC)
        if not isinstance(snapshot, dict) or err:
            return {"ok": False, "command": "compose", "status": "missing_extract", "errors": [err or "missing_p6ad_master_spec"]}
        if snapshot.get("degraded"):
            return {
                "ok": True,
                "command": "compose",
                "status": str(snapshot.get("degraded_status") or "insufficient_input"),
                "degraded": True,
                "stop_recommended": True,
            }

        bp = BlueprintNormalizer().load_or_build(
            input_dir, work_dir, snapshot, plan_path=plan_path, raw_plan_override=raw_plan_override
        )
        write_json_utf8(work_dir / WORK_RUN_STATE, {
            "schema": "p6ad_run_state_v4",
            "stage": "composed",
            "mode": bp.mode,
            "language": bp.language,
            "audience": bp.audience,
            "summary": bp.summary,
            "planned_slide_count": bp.planned_slide_count or len(bp.slides),
            "deleted_slides": bp.deleted_slides,
            "uncertainties": bp.uncertainties,
            "edits": bp.edits,
            "claims": bp.claims,
            "content_map": bp.content_map,
            "keep_starting_master": bp.keep_starting_master,
            "slides": [s.to_dict() for s in bp.slides],
        })

        template_path = self._find_deck_path(input_dir, snapshot, "template")
        starting_path = self._find_deck_path(input_dir, snapshot, "starting_deck")
        out_pptx = out_dir / "deck.pptx"

        compose_meta: dict[str, Any]
        if not use_stdlib_only:
            try:
                compose_meta = PptxNativeComposer().compose(
                    bp, input_dir, out_pptx, template_path, starting_path, work_dir=work_dir
                )
            except ImportError:
                compose_meta = OoxmlZipComposer().compose(bp, out_pptx, starting_deck_path=starting_path)
        else:
            compose_meta = OoxmlZipComposer().compose(bp, out_pptx, starting_deck_path=starting_path)

        fnames = resolve_output_filenames(snapshot)
        self._write_speaker_notes_md(out_dir / fnames["notes"], bp)
        self._write_evidence_map(out_dir / fnames["evidence"], bp)
        diff_obj = self._build_deck_diff(bp, snapshot, out_pptx, starting_path)
        write_json_utf8(out_dir / fnames["diff"], diff_obj)

        return {
            "ok": True,
            "command": "compose",
            "mode": compose_meta["mode"],
            "backend": compose_meta["backend"],
            "slides": len(bp.slides),
            "deck_sha256": sha256_file(out_pptx)[:16],
            "untouched_preserved": diff_obj["untouched_slides_preserved"],
        }

    @staticmethod
    def _find_deck_path(input_dir: Path, snapshot: dict[str, Any], role: str) -> Path | None:
        for dk in snapshot.get("decks") or []:
            if dk.get("role") == role:
                p = input_dir / str(dk.get("rel_path") or "")
                if p.is_file():
                    return p
        return None

    @staticmethod
    def _write_speaker_notes_md(path: Path, bp: NormalizedBlueprint) -> None:
        sec_pat = re.compile(r"(?:【预计\s*(\d+)\s*秒】|\[~(\d+)s\])")
        total_sec = 0
        slide_secs: list[int] = []
        for sp in bp.slides:
            m = sec_pat.search(sp.speaker_notes or "")
            if m:
                s_val = int(m.group(1) or m.group(2))
            else:
                s_val = 45 if sp.role in {"title_hook", "conclusion_takeaways"} else 60
            slide_secs.append(s_val)
            total_sec += s_val
        lines = [
            f"# Speaker Notes — {bp.summary}",
            f"> Total Pacing: ~{total_sec} s ({total_sec / 60.0:.1f} min) across {len(bp.slides)} slides\n",
        ]
        for sp, s_val in zip(bp.slides, slide_secs):
            lines.append(f"## Slide {sp.slide_number}: {sp.title} (`{sp.role}`, ~{s_val}s)\n")
            lines.append(f"{sp.speaker_notes}\n")
        path.write_text("\n".join(lines), encoding="utf-8")

    @staticmethod
    def _write_evidence_map(path: Path, bp: NormalizedBlueprint) -> None:
        pages = []
        all_alignments: list[dict[str, Any]] = []
        seen_align: set[tuple[str, str, str, str]] = set()
        for sp in bp.slides:
            for tc in sp.table_citations:
                key = (
                    str(tc.get("table_id") or "T1"),
                    str(tc.get("row") or ""),
                    str(tc.get("column") or ""),
                    str(tc.get("value") or ""),
                )
                if key not in seen_align:
                    seen_align.add(key)
                    all_alignments.append(
                        {
                            "slide_number": sp.slide_number,
                            "table_id": key[0],
                            "row": key[1],
                            "column": key[2],
                            "value": key[3],
                        }
                    )
            pages.append(
                {
                    "slide_number": sp.slide_number,
                    "role": sp.role,
                    "kind": sp.kind,
                    "title": sp.title,
                    "visual_mode": sp.visual_mode,
                    "requested_visual_mode": sp.requested_visual_mode or sp.visual_mode,
                    "exhibit_kind": sp.exhibit_kind,
                    "exhibit_ref": sp.exhibit_ref,
                    "chart_placed": sp.chart_payload is not None,
                    "table_placed": sp.table_payload is not None,
                    "table_citations": sp.table_citations,
                    "provenance": sp.provenance,
                }
            )
        payload: dict[str, Any] = {
            "schema": "slide_atelier_evidence_v4",
            "slides": pages,
            "table_cell_alignments": all_alignments,
        }
        if bp.claims:
            payload["claims"] = bp.claims
        write_json_utf8(path, payload)

    def _build_deck_diff(
        self,
        bp: NormalizedBlueprint,
        snapshot: dict[str, Any],
        out_pptx: Path,
        starting_path: Path | None,
    ) -> dict[str, Any]:
        delivered_prof = PptxSnapshotReader().inspect(out_pptx, "deck.pptx", "delivered")
        base_deck = next((d for d in (snapshot.get("decks") or []) if d.get("role") == "starting_deck"), None)
        base_slides = {int(s["slide_number"]): s for s in (base_deck.get("slides") or [])} if base_deck else {}
        delivered_slides = {s.slide_number: s for s in (delivered_prof.slides if delivered_prof else [])}

        change_log: list[dict[str, Any]] = []
        untouched_ok = True
        for spec in bp.slides:
            before = base_slides.get(spec.source_slide_number) if spec.source_slide_number else None
            after = delivered_slides.get(spec.slide_number)
            before_sha = str(before.get("xml_sha256") or "") if before else None
            after_sha = str(after.xml_sha256) if after else None
            xml_same = bool(before_sha and after_sha and before_sha == after_sha)
            drift_detected = False
            if spec.action == "keep" and before and after:
                if before.get("title") != after.title or before.get("body_lines") != after.body_lines:
                    drift_detected = True
                    untouched_ok = False
            before_lines = list(before.get("body_lines") or []) if before else []
            after_lines = list(after.body_lines) if after else list(spec.bullets)
            before_summary = (
                spec.before_text
                or (
                    f"{before.get('title', '')}: {' ; '.join(before_lines[:4])}".strip(": ")
                    if before
                    else ""
                )
            )[:320]
            after_summary = (
                spec.after_text
                or f"{after.title if after else spec.title}: {' ; '.join(after_lines[:4])}".strip(": ")
            )[:320]
            change_log.append(
                {
                    "slide_number": spec.slide_number,
                    "source_slide_number": spec.source_slide_number,
                    "action": spec.action,
                    "role": spec.role,
                    "before_title": before.get("title", "") if before else "",
                    "after_title": after.title if after else spec.title,
                    "before_text": before_summary,
                    "after_text": after_summary,
                    "before_bullet_count": len(before_lines),
                    "after_bullet_count": len(after_lines),
                    "before_xml_sha256": before_sha,
                    "after_xml_sha256": after_sha,
                    "xml_unchanged": xml_same,
                    "drift_detected": drift_detected,
                    "rationale": spec.edit_rationale,
                }
            )

        for del_num in bp.deleted_slides:
            before = base_slides.get(del_num)
            del_lines = list(before.get("body_lines") or []) if before else []
            del_summary = (
                f"{before.get('title', '')}: {' ; '.join(del_lines[:3])}".strip(": ")
                if before
                else ""
            )[:240]
            change_log.append(
                {
                    "slide_number": None,
                    "source_slide_number": del_num,
                    "action": "delete",
                    "role": "removed",
                    "before_title": before.get("title", "") if before else "",
                    "after_title": "",
                    "before_text": del_summary,
                    "after_text": "(deleted)",
                    "before_bullet_count": len(del_lines),
                    "after_bullet_count": 0,
                    "before_xml_sha256": str(before.get("xml_sha256") or "") if before else None,
                    "after_xml_sha256": None,
                    "xml_unchanged": False,
                    "drift_detected": False,
                    "rationale": "Deleted per edit plan without modifying slideMaster or untouched slides.",
                }
            )

        master_unchanged = True
        if base_deck and delivered_prof:
            base_mh = base_deck.get("master_hashes") or {}
            for part, sha in base_mh.items():
                if delivered_prof.master_hashes.get(part) != sha:
                    master_unchanged = False

        v0_name = str(base_deck.get("rel_path")) if base_deck else None
        v0_sha = str(base_deck.get("sha256")) if base_deck else None
        v1_sha = sha256_file(out_pptx)
        rollback_steps = (
            [
                f"1. Verify original starting deck '{v0_name}' SHA-256 matches {v0_sha}.",
                f"2. Copy original '{v0_name}' back over 'deck.pptx' (replacing v1 sha256={v1_sha}).",
                f"3. Re-run `intake` + `finalize` with adjusted `/app/work/{WORK_EDIT_PLAN}` to branch a clean v2 revision.",
            ]
            if base_deck
            else [
                f"1. Retain v1 baseline 'deck.pptx' (sha256={v1_sha}) and '/app/work/{WORK_EDIT_PLAN}'.",
                "2. Supply 'deck.pptx' as starting deck in subsequent iterative edit rounds.",
            ]
        )

        diff_out: dict[str, Any] = {
            "schema": "slide_atelier_diff_v2",
            "mode": bp.mode,
            "v0_source": v0_name,
            "v0_sha256": v0_sha,
            "v1_delivered": "deck.pptx",
            "v1_sha256": v1_sha,
            "master_hashes_unchanged": master_unchanged,
            "untouched_slides_preserved": untouched_ok,
            "rollback_hint": rollback_steps[0] + " " + rollback_steps[1],
            "rollback_steps": rollback_steps,
            "change_log": change_log,
        }
        if bp.edits:
            diff_out["edits"] = bp.edits
        return diff_out
