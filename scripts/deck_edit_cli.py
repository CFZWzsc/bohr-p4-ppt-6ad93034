#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""SlideAtelier CLI entrypoint: intake, compose, verify, safe-run, and 12-case --selftest."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import sys
import tempfile
from typing import Any
import xml.etree.ElementTree as ET
import zipfile

sys.dont_write_bytecode = True

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from slide_atelier import (  # noqa: E402
    NS_A,
    NS_P,
    RESULT_SOFT_CAP_BYTES,
    WIDE_CY,
    compact_stdout,
    qn,
    write_json_utf8,
)
from slide_atelier.context_ingestor import IntakeOrchestrator  # noqa: E402
from slide_atelier.contract_exporter import (  # noqa: E402
    JsonBudgetCompactor,
    PreviewRenderer,
    VerificationExporter,
)
from slide_atelier.ooxml_inspector import OoxmlAuditEngine  # noqa: E402
from slide_atelier.slot_composer import CompositionOrchestrator, OoxmlZipComposer  # noqa: E402


def _cmd_intake(args: argparse.Namespace) -> int:
    res = IntakeOrchestrator().run(Path(args.input), Path(args.work), Path(args.out))
    print(compact_stdout(res))
    return 0


def _cmd_compose(args: argparse.Namespace) -> int:
    plan_p = Path(args.plan) if args.plan else None
    res = CompositionOrchestrator().run(
        Path(args.input),
        Path(args.work),
        Path(args.out),
        plan_path=plan_p,
        use_stdlib_only=bool(args.stdlib_only),
    )
    print(compact_stdout(res))
    return 0


def _cmd_verify(args: argparse.Namespace) -> int:
    res = VerificationExporter().run(
        Path(args.input),
        Path(args.work),
        Path(args.out),
        autofix=bool(args.autofix),
        force_stdlib_render=bool(args.stdlib_render),
    )
    print(compact_stdout(res))
    return 0


def _cmd_finalize(args: argparse.Namespace) -> int:
    in_dir, work_dir, out_dir = Path(args.input), Path(args.work), Path(args.out)
    plan_p = Path(args.plan) if getattr(args, "plan", None) else None
    c_res = CompositionOrchestrator().run(
        in_dir,
        work_dir,
        out_dir,
        plan_path=plan_p,
        use_stdlib_only=bool(getattr(args, "stdlib_only", False)),
    )
    if c_res.get("degraded"):
        print(compact_stdout(c_res))
        return 0
    v_res = VerificationExporter().run(
        in_dir,
        work_dir,
        out_dir,
        autofix=bool(args.autofix),
        force_stdlib_render=bool(getattr(args, "stdlib_render", False)),
    )
    v_res["command"] = "finalize"
    v_res["backend"] = c_res.get("backend", "")
    print(compact_stdout(v_res))
    return 0


def _cmd_safe_run(args: argparse.Namespace) -> int:
    if args.case and args.output:
        case_path = Path(args.case)
        out_file = Path(args.output)
        in_dir = case_path.parent
        out_dir = out_file.parent
        work_dir = out_dir / "_work"
    else:
        in_dir = Path(args.input)
        work_dir = Path(args.work)
        out_dir = Path(args.out)

    r_in = IntakeOrchestrator().run(in_dir, work_dir, out_dir)
    if r_in.get("degraded"):
        print(compact_stdout(r_in))
        return 0
    plan_p = Path(args.plan) if getattr(args, "plan", None) else None
    CompositionOrchestrator().run(
        in_dir,
        work_dir,
        out_dir,
        plan_path=plan_p,
        use_stdlib_only=bool(getattr(args, "stdlib_only", False)),
    )
    r_ver = VerificationExporter().run(
        in_dir,
        work_dir,
        out_dir,
        autofix=True,
        force_stdlib_render=bool(getattr(args, "stdlib_render", False)),
    )
    if args.case and args.output and (out_dir / "result.json") != Path(args.output):
        Path(args.output).write_bytes((out_dir / "result.json").read_bytes())
    print(compact_stdout(r_ver))
    return 0


# ---------------------------------------------------------------------------
# Comprehensive 12-test adversarial self-test suite (zero writes to pkg_dir)
# ---------------------------------------------------------------------------
def _make_sample_png(path: Path) -> None:
    buf = bytes([27, 54, 93]) * (120 * 80)
    path.write_bytes(PreviewRenderer._encode_png_rgb(120, 80, buf))


def _make_base_pptx(path: Path, slides_data: list[tuple[str, list[str], str]]) -> None:
    from slide_atelier import SlideSpec
    from slide_atelier.slot_composer import NormalizedBlueprint

    specs = [
        SlideSpec(
            slide_number=i,
            role=f"orig_role_{i}",
            action="generate",
            source_slide_number=None,
            title=t,
            bullets=bs,
            speaker_notes=nt,
        )
        for i, (t, bs, nt) in enumerate(slides_data, start=1)
    ]
    bp = NormalizedBlueprint("fresh_generation", "zh-CN", "Panel", "Base", specs, [], [], "selftest")
    OoxmlZipComposer().compose(bp, path)


def run_selftest() -> int:
    results: list[dict[str, Any]] = []

    def _run_case(name: str, fn: Any) -> None:
        try:
            detail = fn()
            results.append({"test": name, "ok": True, "detail": detail})
        except Exception as exc:  # noqa: BLE001
            results.append({"test": name, "ok": False, "detail": f"{type(exc).__name__}: {exc}"})

    with tempfile.TemporaryDirectory(prefix="slide_atelier_st_") as td:
        root = Path(td)

        # Test 1 & 2: Fresh template generation + native CSV exact numeric conservation
        def t01_fresh_template() -> str:
            base = root / "t01"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            _make_base_pptx(inp / "corp_template.pptx", [("Sample", ["Template sample"], "Sample note")])
            (inp / "case.json").write_text(
                json.dumps(
                    {
                        "case_id": "ST-01",
                        "audience": "评审专家组",
                        "duration_minutes": 8,
                        "slide_budget": [5, 7],
                        "output_contract": {
                            "case_id": "",
                            "status": "",
                            "slide_outline": "页级结构",
                            "editable_source": "pptx",
                            "export_artifact": "pdf/png",
                            "page_evidence_map": "证据映射",
                            "render_and_version_log": "版本记录",
                            "compliance_checks": "合规自检",
                            "content_map": "内容映射",
                            "exceptions": "异常列表",
                        },
                    },
                    ensure_ascii=False,
                ),
                encoding="utf-8",
            )
            (inp / "manuscript.md").write_text(
                "# 非对称单原子催化剂实现高效光催化甲烷合成\n"
                "传统光催化 CO2 还原面临 CH4 选择性低于 42.3% 的瓶颈。\n"
                "构建非对称 Cu1-N3-O1 活性中心将 *CO 质子化能垒降至 0.41 eV。\n"
                "在模拟太阳光下实现 87.4% 甲烷选择性与 64.8 umol g^-1 h^-1 产率，带隙 1.92 eV。\n"
                "连续运行 120 h 后性能保持 94.6%，在超高 CO2 分压下仍需进一步放大验证。\n",
                encoding="utf-8",
            )
            (inp / "selectivity_ablation.csv").write_text(
                "Catalyst,CH4_Selectivity(%),CH4_Yield(umol g^-1 h^-1),Bandgap(eV)\n"
                "Cu1-N3-O1,87.4%,64.8,1.92\n"
                "Cu1-N4,53.2%,28.5,2.05\n"
                "Pristine,42.3%,11.4,2.45\n",
                encoding="utf-8",
            )
            IntakeOrchestrator().run(inp, wrk, out)
            CompositionOrchestrator().run(inp, wrk, out)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            assert ver["ok"] is True, f"verify failed: {ver}"
            assert ver["bare_txbox"] == 0 and ver["aabb_overlaps"] == 0 and ver["blank_slides"] == 0
            assert ver["dup_notes"] == 0 and ver["status"] == "answered"
            audit = json.loads((out / "deck_audit.json").read_text(encoding="utf-8"))
            assert audit["ooxml_audit"]["metrics"]["native_tables"] >= 1
            assert audit["evidence_and_numeric_audit"]["csv_numeric_cells_present"] == audit["evidence_and_numeric_audit"]["csv_numeric_cells_total"]
            return f"slides={ver['slides']}, tables={audit['ooxml_audit']['metrics']['native_tables']}, bytes={ver['result_bytes']}"

        _run_case("01_fresh_template_and_csv_table", t01_fresh_template)

        # Test 2: Native chart + aspect-locked original image citation
        def t02_chart_and_image() -> str:
            base = root / "t02"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            _make_sample_png(inp / "fig1_sem.png")
            (inp / "case.json").write_text(
                json.dumps({"case_id": "ST-02", "output_contract": {"deck": {"type": "path"}, "export_verification": {"type": "path"}}}),
                encoding="utf-8",
            )
            (inp / "notes.md").write_text("# Solid-State Battery Study\nIonic conductivity reaches 12.4 mS cm^-1 at 298 K.\n", encoding="utf-8")
            (inp / "metrics.csv").write_text("Sample,Conductivity_mS_cm,Retention_pct\nLi-Cl-Br,12.4,96.2\nLi-Cl,6.8,88.1\n", encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            write_json_utf8(
                wrk / "slide_plan.json",
                {
                    "mode": "fresh_generation",
                    "language": "en-US",
                    "slides": [
                        {
                            "slide_number": 1,
                            "role": "method_arch",
                            "action": "generate",
                            "title": "Microstructure Characterized Directly from Original SEM Image",
                            "bullets": ["Ionic conductivity reaches 12.4 mS cm^-1 at 298 K."],
                            "visual_mode": "cite_original",
                            "exhibit_kind": "schematic_diagram",
                            "image_path": "fig1_sem.png",
                            "speaker_notes": "Explain how the SEM cross-section confirms dense grain boundaries without redrawing raw microscopy.",
                            "provenance": [{"source_id": "S1", "locator": "S1:L002", "quote": "Ionic conductivity reaches 12.4 mS cm^-1 at 298 K."}],
                        },
                        {
                            "slide_number": 2,
                            "role": "quantitative_results",
                            "action": "generate",
                            "title": "Halide Substitution Nearly Doubles Ionic Conductivity",
                            "bullets": ["Li-Cl-Br attains 12.4 mS cm^-1 with 96.2% retention versus 6.8 mS cm^-1 for Li-Cl."],
                            "visual_mode": "redraw_from_data",
                            "exhibit_kind": "experimental_result",
                            "table_source": "metrics.csv",
                            "chart_spec": {"chart_type": "bar", "title": "Conductivity Comparison", "source_ref": "metrics.csv"},
                            "speaker_notes": "Emphasize the 1.82x conductivity gain and cite exact CSV values during reviewer Q&A.",
                            "provenance": [{"source_id": "T1", "locator": "T1:R001", "quote": "Li-Cl-Br | 12.4 | 96.2"}],
                        },
                    ],
                },
            )
            CompositionOrchestrator().run(inp, wrk, out)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            assert ver["ok"] is True and ver["bare_txbox"] == 0 and ver["text_overflows"] == 0
            assert ver["native_charts"] >= 1, f"expected native chart, got {ver}"
            res_raw = (out / "result.json").read_text(encoding="utf-8")
            res = json.loads(res_raw)
            assert res["status"] == "answered"
            assert res["deck"] == {"type": "path", "value": "deck.pptx"}
            assert res["export_verification"] == {"type": "path", "value": "export-verification.json"}
            assert (out / "export-verification.json").is_file()
            assert 2000 <= len(res_raw.encode("utf-8")) < 7400
            assert "template_application" in res and "render_and_version_log" in res
            # Confirm content slides never selected Title Slide (ctrTitle/subTitle) layout
            from slide_atelier.context_ingestor import PptxSnapshotReader

            prof = PptxSnapshotReader().inspect(out / "deck.pptx", "deck.pptx", "check")
            assert prof is not None and all("Title Slide" not in s.layout_name for s in prof.slides)
            return f"slides={ver['slides']}, charts={ver['native_charts']}, result_bytes={len(res_raw.encode('utf-8'))}"

        _run_case("02_chart_and_cited_image", t02_chart_and_image)

        # Test 3: Surgical multi-round iterative edit preserving untouched slides + rollback diff
        def t03_surgical_iterative_edit() -> str:
            base = root / "t03"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            _make_base_pptx(
                inp / "v1_starting_deck.pptx",
                [
                    ("Opening Thesis Unchanged", ["Keep bullet A verbatim 3.14 eV", "Keep bullet B intact"], "Original slide 1 transition note for panel."),
                    ("Old Results Draft", ["Draft placeholder text"], "Old slide 2 note."),
                    ("Redundant Appendix To Delete", ["Drop this appendix slide"], "Old appendix note."),
                ],
            )
            (inp / "case.json").write_text(
                json.dumps(
                    {
                        "case_id": "ST-03-EDIT",
                        "task_instruction": "Edit starting deck: keep slide 1 untouched, update slide 2 with CSV benchmark_ablation.csv, delete slide 3, insert limitations slide.",
                        "output_contract": {
                            "deck": {"type": "path"},
                            "version_diff": {"type": "path"},
                            "evidence_links": {"type": "path"},
                            "export_verification": {"type": "path"},
                        },
                    }
                ),
                encoding="utf-8",
            )
            (inp / "benchmark_ablation.csv").write_text("Model,F1,Latency_ms\nOurs,91.7,14.2\nBase,84.3,29.5\n", encoding="utf-8")
            (inp / "notes.md").write_text("Ours reaches 91.7 F1 at 14.2 ms latency vs 84.3 F1 for Base.\nLimit: tested only on single GPU.\n", encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            write_json_utf8(
                wrk / "slide_plan.json",
                {
                    "mode": "iterative_edit",
                    "language": "en-US",
                    "slides": [
                        {
                            "slide_number": 1,
                            "role": "title_hook",
                            "action": "keep",
                            "source_slide_number": 1,
                            "title": "Opening Thesis Unchanged",
                            "bullets": ["Keep bullet A verbatim 3.14 eV", "Keep bullet B intact"],
                            "speaker_notes": "Original slide 1 transition note for panel.",
                        },
                        {
                            "slide_number": 2,
                            "role": "quantitative_results",
                            "action": "edit",
                            "source_slide_number": 2,
                            "title": "Updated Benchmark Shows +7.4 F1 Gain at Half Latency",
                            "bullets": ["Ours reaches 91.7 F1 at 14.2 ms latency vs 84.3 F1 for Base."],
                            "visual_mode": "redraw_from_data",
                            "table_source": "benchmark_ablation.csv",
                            "speaker_notes": "Bridge from unchanged opening thesis to updated ablation table; explain exact 14.2 ms measurement setup.",
                            "provenance": [{"source_id": "S1", "locator": "S1:L001", "quote": "Ours reaches 91.7 F1 at 14.2 ms latency vs 84.3 F1 for Base."}],
                            "edit_rationale": "Replace outdated draft with verified benchmark_ablation.csv table.",
                        },
                        {
                            "slide_number": 3,
                            "role": "limitations_scope",
                            "action": "insert",
                            "source_slide_number": None,
                            "title": "Hardware Scope and Scaling Boundaries",
                            "bullets": ["Limit: tested only on single GPU."],
                            "speaker_notes": "Address reviewer scalability question proactively before concluding.",
                            "provenance": [{"source_id": "S1", "locator": "S1:L002", "quote": "Limit: tested only on single GPU."}],
                            "edit_rationale": "Add explicit boundary disclosure after deleting appendix.",
                        },
                    ],
                    "deleted_slides": [3],
                },
            )
            CompositionOrchestrator().run(inp, wrk, out)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            # Defect B check: ONLY canonical contracted filenames exist (ZERO duplicate alias JSONs!)
            assert (out / "version-diff.json").is_file() and not (out / "deck_diff.json").exists()
            assert (out / "evidence-links.json").is_file() and not (out / "evidence-map.json").exists()
            assert (out / "export-verification.json").is_file() and not (out / "deck_audit.json").exists()
            diff = json.loads((out / "version-diff.json").read_text(encoding="utf-8"))
            audit = json.loads((out / "export-verification.json").read_text(encoding="utf-8"))
            res_raw = (out / "result.json").read_text(encoding="utf-8")
            res = json.loads(res_raw)
            assert ver["ok"] is True and ver["text_overflows"] == 0
            assert diff["untouched_slides_preserved"] is True
            assert audit["ooxml_audit"]["metrics"]["untouched_drift"] == 0
            assert ver["slides"] == 3
            assert res["status"] == "answered"
            assert res["version_diff"] == {"type": "path", "value": "version-diff.json"}
            assert 2000 <= len(res_raw.encode("utf-8")) < 7400
            assert 1 in res.get("zero_drift_slides", [])
            # Defect C check: 64-hex before_xml_sha256 & after_xml_sha256 present + xml_unchanged on keep slide
            s1_entry = next(c for c in diff["change_log"] if c.get("slide_number") == 1)
            assert len(s1_entry.get("before_xml_sha256") or "") == 64
            assert len(s1_entry.get("after_xml_sha256") or "") == 64
            assert s1_entry["xml_unchanged"] is True and s1_entry["before_xml_sha256"] == s1_entry["after_xml_sha256"]
            assert len(res["render_and_version_log"]["per_slide_xml_hashes"]) >= 3
            return f"zero_dup_aliases=True, s1_xml_unchanged=True, bytes={len(res_raw.encode('utf-8'))}"

        _run_case("03_surgical_iterative_edit", t03_surgical_iterative_edit)

        # Test 4: Zero-truncation long title & dense bullets auto-split continuation slide
        def t04_zero_truncation_split() -> str:
            base = root / "t04"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            long_title = "这是一个超过五十个汉字的完整主张型学术标题用于验证绝不出现二十八或三十字符硬截断现象的端到端测试"
            dense_bullets = [
                f"关键实测要点编号 {k}：在多场耦合工况下完整保留精确实验参数、界面表征机理与长句论证细节，实测对比指标达到 {10.5 + k:.1f}% 且经过多次重复验证确认数值守恒与排版无任何截断现象。"
                for k in range(1, 13)
            ]
            (inp / "case.json").write_text(json.dumps({"case_id": "ST-04"}), encoding="utf-8")
            (inp / "m.md").write_text("\n".join([long_title, *dense_bullets]), encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            write_json_utf8(
                wrk / "slide_plan.json",
                {
                    "mode": "fresh_generation",
                    "language": "zh-CN",
                    "slides": [{"slide_number": 1, "role": "method_arch", "action": "generate", "title": long_title, "bullets": dense_bullets}],
                },
            )
            CompositionOrchestrator().run(inp, wrk, out)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            bp_norm = json.loads((wrk / "normalized_blueprint.json").read_text(encoding="utf-8"))
            norm_slides = bp_norm["slides"]
            all_bullets_out = [b for sl in norm_slides for b in sl["bullets"]]
            assert norm_slides[0]["title"] == long_title
            assert len(all_bullets_out) == len(dense_bullets)
            assert len(norm_slides) >= 2
            assert ver["ok"] is True
            return f"split_slides={len(norm_slides)}, title_len={len(long_title)}, bullets={len(all_bullets_out)}"

        _run_case("04_zero_truncation_continuation_split", t04_zero_truncation_split)

        # Test 5: screen4x3 conflict + footer OOB autofix
        def t05_screen4x3_footer_oob() -> str:
            p = root / "t05.pptx"
            _make_base_pptx(p, [("Geometry Check", ["Normal body line"], "Unique geometry verification note.")])
            # Corrupt presentation.xml with type="screen4x3" and slide1.xml with OOB footer
            with zipfile.ZipFile(p, "r") as zin:
                parts = {n: zin.read(n) for n in zin.namelist()}
            pres = ET.fromstring(parts["ppt/presentation.xml"])
            pres.find(f"{{{NS_P}}}sldSz").attrib["type"] = "screen4x3"
            parts["ppt/presentation.xml"] = ET.tostring(pres, encoding="utf-8", xml_declaration=True)
            s1 = ET.fromstring(parts["ppt/slides/slide1.xml"])
            sp_tree = s1.find(f"{{{NS_P}}}cSld/{{{NS_P}}}spTree")
            ftr = ET.fromstring(
                f'<p:sp xmlns:p="{NS_P}" xmlns:a="{NS_A}">'
                '<p:nvSpPr><p:cNvPr id="99" name="Footer"/><p:cNvSpPr/><p:nvPr><p:ph type="ftr" idx="11"/></p:nvPr></p:nvSpPr>'
                f'<p:spPr><a:xfrm><a:off x="500000" y="{WIDE_CY + 200000}"/><a:ext cx="4000000" cy="400000"/></a:xfrm></p:spPr>'
                '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Footer</a:t></a:r></a:p></p:txBody></p:sp>'
            )
            sp_tree.append(ftr)
            parts["ppt/slides/slide1.xml"] = ET.tostring(s1, encoding="utf-8", xml_declaration=True)
            with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zout:
                for k, v in parts.items():
                    zout.writestr(k, v)
            pre = OoxmlAuditEngine().inspect_and_fix(p, autofix=False)
            assert pre["metrics"]["screen4x3_conflict"] == 1 and pre["metrics"]["footer_oob"] == 1
            post = OoxmlAuditEngine().inspect_and_fix(p, autofix=True)
            assert post["metrics"]["screen4x3_conflict"] == 0 and post["metrics"]["footer_oob"] == 0
            return "screen4x3=1->0, footer_oob=1->0"

        _run_case("05_screen4x3_and_footer_oob_autofix", t05_screen4x3_footer_oob)

        # Test 6: 2D AABB repulsion solver autofix
        def t06_aabb_repulsion() -> str:
            p = root / "t06.pptx"
            _make_base_pptx(p, [("Overlap Test", ["Line 1"], "Unique overlap note.")])
            with zipfile.ZipFile(p, "r") as zin:
                parts = {n: zin.read(n) for n in zin.namelist()}
            s1 = ET.fromstring(parts["ppt/slides/slide1.xml"])
            # Move body box directly on top of title box
            for sp in s1.findall(f".//{{{NS_P}}}sp"):
                ph = sp.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                if ph is not None and ph.attrib.get("type") == "body":
                    off = sp.find(f".//{{{NS_A}}}off")
                    off.attrib["y"] = "500000"
            parts["ppt/slides/slide1.xml"] = ET.tostring(s1, encoding="utf-8", xml_declaration=True)
            with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zout:
                for k, v in parts.items():
                    zout.writestr(k, v)
            pre = OoxmlAuditEngine().inspect_and_fix(p, autofix=False)
            assert pre["metrics"]["aabb_overlaps"] >= 1
            post = OoxmlAuditEngine().inspect_and_fix(p, autofix=True)
            assert post["metrics"]["aabb_overlaps"] == 0 and post["metrics"]["canvas_oob"] == 0
            return f"overlaps={pre['metrics']['aabb_overlaps']}->0"

        _run_case("06_aabb_repulsion_autofix", t06_aabb_repulsion)

        # Test 7: WCAG 2.1 contrast violation autofix & bare txBox elimination
        def t07_wcag_and_bare_txbox() -> str:
            p = root / "t07.pptx"
            _make_base_pptx(p, [("Contrast Test", ["Body text"], "Unique contrast note.")])
            with zipfile.ZipFile(p, "r") as zin:
                parts = {n: zin.read(n) for n in zin.namelist()}
            s1 = ET.fromstring(parts["ppt/slides/slide1.xml"])
            # Inject low contrast E2E2E2 text & a bare txBox="1"
            for rpr in s1.findall(f".//{{{NS_A}}}rPr"):
                sf = rpr.find(f"{{{NS_A}}}solidFill")
                if sf is not None:
                    for c in list(sf):
                        sf.remove(c)
                    ET.SubElement(sf, qn("a", "srgbClr"), {"val": "E2E2E2"})
            sp_tree = s1.find(f"{{{NS_P}}}cSld/{{{NS_P}}}spTree")
            bare = ET.fromstring(
                f'<p:sp xmlns:p="{NS_P}" xmlns:a="{NS_A}">'
                '<p:nvSpPr><p:cNvPr id="88" name="BareBox"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
                '<p:spPr><a:xfrm><a:off x="600000" y="5200000"/><a:ext cx="4000000" cy="600000"/></a:xfrm></p:spPr>'
                '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1000"/><a:t>Stray bare text</a:t></a:r></a:p></p:txBody></p:sp>'
            )
            sp_tree.append(bare)
            parts["ppt/slides/slide1.xml"] = ET.tostring(s1, encoding="utf-8", xml_declaration=True)
            with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zout:
                for k, v in parts.items():
                    zout.writestr(k, v)
            pre = OoxmlAuditEngine().inspect_and_fix(p, autofix=False)
            assert pre["metrics"]["wcag_violations"] >= 1 and pre["metrics"]["bare_txbox"] == 1 and pre["metrics"]["font_floor_violations"] >= 1
            post = OoxmlAuditEngine().inspect_and_fix(p, autofix=True)
            assert post["metrics"]["wcag_violations"] == 0 and post["metrics"]["bare_txbox"] == 0 and post["metrics"]["font_floor_violations"] == 0
            return "wcag,bare_txbox,font_floor all fixed to 0"

        _run_case("07_wcag_bare_txbox_font_floor_autofix", t07_wcag_and_bare_txbox)

        # Test 8: Duplicate & body-copying speaker notes autofix
        def t08_notes_dedup() -> str:
            p = root / "t08.pptx"
            _make_base_pptx(
                p,
                [
                    ("Slide One", ["Exact repeated sentence inside slide one body."], "Repeated boilerplate qa_cue string."),
                    ("Slide Two", ["Exact repeated sentence inside slide two body."], "Repeated boilerplate qa_cue string."),
                ],
            )
            pre = OoxmlAuditEngine().inspect_and_fix(p, autofix=False)
            assert pre["metrics"]["dup_notes"] >= 1
            post = OoxmlAuditEngine().inspect_and_fix(p, autofix=True)
            assert post["metrics"]["dup_notes"] == 0 and post["metrics"]["notes_body_copy_violations"] == 0
            return f"dup_notes={pre['metrics']['dup_notes']}->0"

        _run_case("08_notes_dedup_autofix", t08_notes_dedup)

        # Test 9: Pure-stdlib OOXML + pure-stdlib PNG/PDF preview fallback
        def t09_pure_stdlib() -> str:
            base = root / "t09"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            (inp / "case.json").write_text(json.dumps({"case_id": "ST-09"}), encoding="utf-8")
            (inp / "doc.md").write_text("# Pure Stdlib Deck\nEfficiency reaches 26.8% over 1000 h.\n", encoding="utf-8")
            (inp / "data.csv").write_text("Cell,PCE(%),T80(h)\nTandem,26.8,1000\nSingle,22.1,640\n", encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            cm = CompositionOrchestrator().run(inp, wrk, out, use_stdlib_only=True)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True, force_stdlib_render=True)
            assert cm["backend"] == "stdlib_ooxml"
            assert ver["ok"] is True and ver["bare_txbox"] == 0 and ver["renderer"] == "stdlib_raster_fallback"
            assert (out / "deck.pdf").read_bytes().startswith(b"%PDF-1.4")
            return f"backend={cm['backend']}, renderer={ver['renderer']}"

        _run_case("09_pure_stdlib_ooxml_and_render", t09_pure_stdlib)

        # Test 10: Quote autofix from evidence ledger
        def t10_quote_autofix() -> str:
            base = root / "t10"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            (inp / "case.json").write_text(json.dumps({"case_id": "ST-10"}), encoding="utf-8")
            (inp / "paper.md").write_text("Our perovskite tandem achieves 31.2% certified power conversion efficiency.\n", encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            write_json_utf8(
                wrk / "slide_plan.json",
                {
                    "mode": "fresh_generation",
                    "language": "en-US",
                    "slides": [
                        {
                            "slide_number": 1,
                            "role": "quantitative_results",
                            "action": "generate",
                            "title": "Certified Tandem Efficiency Reaches 31.2%",
                            "bullets": ["Perovskite tandem delivers 31.2% certified efficiency."],
                            "provenance": [{"source_id": "S1", "locator": "S1:L001", "quote": "Our perovskite tandem achieves 31.2% certified power conversion effciency"}],
                        }
                    ],
                },
            )
            CompositionOrchestrator().run(inp, wrk, out)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            assert ver["quote_rate"] == 1.0
            ev = json.loads((out / "evidence-map.json").read_text(encoding="utf-8"))
            ev_slides = ev["slides"]
            ev_prov = ev_slides[0]["provenance"]
            assert ev_prov[0]["quote"] == "Our perovskite tandem achieves 31.2% certified power conversion efficiency."
            return "quote_rate=1.0 (repaired typo verbatim)"

        _run_case("10_verbatim_quote_autofix", t10_quote_autofix)

        # Test 11: Oversized payload structured JSON compaction <= 18KB + host path scrub
        def t11_compaction_and_scrub() -> str:
            bloated = {
                "case_id": "ST-11",
                "status": "success",
                "slide_outline": [{"slide_number": i, "title": "A" * 220, "path": r"D:\_xneon_scratch\synth\work\x.pptx"} for i in range(40)],
                "page_evidence_map": [{"slide_number": i, "quote": "B" * 400, "host": r"D:\FakeUser\secret.txt"} for i in range(40)],
                "exceptions": [],
            }
            compacted, nbytes = JsonBudgetCompactor.compact(bloated, ["case_id", "status", "slide_outline", "page_evidence_map", "exceptions"])
            raw_str = json.dumps(compacted, ensure_ascii=False)
            assert nbytes <= RESULT_SOFT_CAP_BYTES
            assert set(["case_id", "status", "slide_outline", "page_evidence_map", "exceptions"]).issubset(compacted.keys())
            assert "_xneon_scratch" not in raw_str and "FakeUser" not in raw_str
            return f"compacted_bytes={nbytes}<=18000"

        _run_case("11_structured_compaction_and_host_scrub", t11_compaction_and_scrub)

        # Test 12: 3-state graceful exit (missing / empty {} / corrupt JSON & PDF)
        def t12_three_state() -> str:
            # 12a: missing dir
            r_miss = IntakeOrchestrator().run(root / "nonexistent_dir", root / "m_w", root / "m_o")
            assert r_miss["ok"] is True and r_miss["status"] == "insufficient_input"
            assert json.loads((root / "m_o" / "result.json").read_text(encoding="utf-8"))["status"] == "insufficient_input"
            # 12b: empty {}
            e_in = root / "e_in"
            e_in.mkdir()
            (e_in / "case.json").write_text("{}\n", encoding="utf-8")
            r_emp = IntakeOrchestrator().run(e_in, root / "e_w", root / "e_o")
            assert r_emp["ok"] is True and r_emp["status"] == "insufficient_input"
            # 12c: corrupt JSON + corrupt PDF
            c_in = root / "c_in"
            c_in.mkdir()
            (c_in / "case.json").write_text("{broken json", encoding="utf-8")
            (c_in / "bad.pdf").write_bytes(b"%PDF-corrupt-bytes")
            r_cor = IntakeOrchestrator().run(c_in, root / "c_w", root / "c_o")
            cor_res = json.loads((root / "c_o" / "result.json").read_text(encoding="utf-8"))
            assert r_cor["ok"] is True and cor_res["status"] == "input_error"
            assert len(cor_res.get("exceptions") or []) >= 2
            return "missing/empty/corrupt all rc=0 with non-empty corrupt exceptions"

        _run_case("12_three_state_graceful_exit", t12_three_state)

        # Test 13: Deterministic A06_TEXT_OVERFLOW autofix to 0
        def t13_a06_text_overflow_autofix() -> str:
            p = root / "t13.pptx"
            bullets = [f"Dense quantitative bullet item #{k}: demonstrating overflow box repair without truncating text {k * 1.25:.2f}%." for k in range(1, 7)]
            _make_base_pptx(p, [("Overflow Remediation Test", bullets, "Unique overflow verification speaker note.")])
            # Shrink body placeholder box height artificially & bump font to 22pt so A06_TEXT_OVERFLOW fires pre-fix
            with zipfile.ZipFile(p, "r") as zin:
                parts = {n: zin.read(n) for n in zin.namelist()}
            s1 = ET.fromstring(parts["ppt/slides/slide1.xml"])
            for sp in s1.findall(f".//{{{NS_P}}}sp"):
                ph = sp.find(f"{{{NS_P}}}nvSpPr/{{{NS_P}}}nvPr/{{{NS_P}}}ph")
                if ph is not None and ph.attrib.get("type") == "body":
                    ext = sp.find(f".//{{{NS_A}}}ext")
                    ext.attrib["cy"] = "1600000"
                    for rpr in sp.findall(f".//{{{NS_A}}}rPr"):
                        rpr.attrib["sz"] = "2200"
            parts["ppt/slides/slide1.xml"] = ET.tostring(s1, encoding="utf-8", xml_declaration=True)
            with zipfile.ZipFile(p, "w", zipfile.ZIP_DEFLATED) as zout:
                for k, v in parts.items():
                    zout.writestr(k, v)
            pre = OoxmlAuditEngine().inspect_and_fix(p, autofix=False)
            assert pre["metrics"]["text_overflows"] >= 1
            post = OoxmlAuditEngine().inspect_and_fix(p, autofix=True)
            assert post["metrics"]["text_overflows"] == 0 and post["metrics"]["font_floor_violations"] == 0
            return f"text_overflows={pre['metrics']['text_overflows']}->0"

        _run_case("13_a06_text_overflow_autofix", t13_a06_text_overflow_autofix)

        # Test 14: Untruncated work_brief.md starting-deck content + dual native chart & table on CSV
        def t14_brief_completeness_and_dual_visual() -> str:
            base = root / "t14"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            long_orig_title = "Very Long Untruncated Starting Deck Title Exceeding Seventy Five Characters For Full Brief Fidelity Verification"
            _make_base_pptx(inp / "start_v0.pptx", [(long_orig_title, ["Original bullet alpha 99.1%", "Original bullet beta 4.25 V"], "Full verbatim starting deck speaker script with Q&A anchor.")])
            (inp / "case.json").write_text(
                json.dumps({"case_id": "ST-14", "task_instruction": "Revise start_v0.pptx with dual chart and table from perf.csv"}),
                encoding="utf-8",
            )
            (inp / "perf.csv").write_text("Variant,Score_pct,Speed_ms\nOurs,94.6,11.2\nRef,81.4,24.8\n", encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            brief = (wrk / "work_brief.md").read_text(encoding="utf-8")
            assert long_orig_title in brief
            assert "Original bullet beta 4.25 V" in brief
            assert "Full verbatim starting deck speaker script with Q&A anchor." in brief
            assert "chart_spec" in brief and "table_spec" in brief
            write_json_utf8(
                wrk / "slide_plan.json",
                {
                    "mode": "fresh_generation",
                    "language": "en-US",
                    "slides": [
                        {
                            "slide_number": 1,
                            "role": "quantitative_results",
                            "action": "generate",
                            "title": "Dual Native Chart and Exact Table Comparison",
                            "bullets": ["Ours reaches 94.6% score at 11.2 ms vs 81.4% at 24.8 ms for Ref."],
                            "visual_mode": "redraw_from_data",
                            "table_spec": {"headers": ["Variant", "Score_pct", "Speed_ms"], "rows": [["Ours", "94.6", "11.2"], ["Ref", "81.4", "24.8"]], "caption": "Source: perf.csv"},
                            "chart_spec": {"chart_type": "bar", "title": "Score & Speed", "source_ref": "perf.csv"},
                            "speaker_notes": "Walk through both the visual trend chart and the exact unrounded table values.",
                        }
                    ],
                },
            )
            CompositionOrchestrator().run(inp, wrk, out)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            assert ver["ok"] is True and ver["native_tables"] >= 1 and ver["native_charts"] >= 1 and ver["aabb_overlaps"] == 0
            return f"brief_untruncated=True, tables={ver['native_tables']}, charts={ver['native_charts']}"

        _run_case("14_brief_completeness_and_dual_visual", t14_brief_completeness_and_dual_visual)

        # Test 15: Solvable case with auxiliary corrupt .pdf/.pptx logs exceptions honestly
        def t15_corrupt_aux_logged() -> str:
            base = root / "t15"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            (inp / "case.json").write_text(json.dumps({"case_id": "ST-15", "output_contract": {"deck": {"type": "path"}, "exceptions": "异常"}}), encoding="utf-8")
            (inp / "notes.md").write_text("# Valid Study\nMeasured yield is 77.5%.\n", encoding="utf-8")
            (inp / "broken.pptx").write_bytes(b"not-a-zip-pptx")
            (inp / "broken.pdf").write_bytes(b"%PDF-corrupt")
            IntakeOrchestrator().run(inp, wrk, out)
            CompositionOrchestrator().run(inp, wrk, out)
            VerificationExporter().run(inp, wrk, out, autofix=True)
            res = json.loads((out / "result.json").read_text(encoding="utf-8"))
            excs = " ".join(res.get("exceptions") or [])
            assert "broken.pptx" in excs and "broken.pdf" in excs
            return f"exceptions_logged={len(res.get('exceptions') or [])}"

        _run_case("15_corrupt_auxiliary_logged_in_exceptions", t15_corrupt_aux_logged)

        # Test 16: Mixed-unit single-axis chart guard + text_only schematic_diagram normalization
        def t16_mixed_unit_chart_and_exhibit_norm() -> str:
            base = root / "t16"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            (inp / "case.json").write_text(
                json.dumps({"case_id": "ST-16", "output_contract": {"deck": {"type": "path"}, "export_verification": {"type": "path"}}}),
                encoding="utf-8",
            )
            (inp / "notes.md").write_text("Seismic sensor consumes 14.5 mW with 0.082 s picking RMSE.\n", encoding="utf-8")
            (inp / "sensor.csv").write_text("Mode,Power_mW,Picking_RMSE_s\nEdgeNet,14.5,0.082\nCloudBase,182.0,0.095\n", encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            write_json_utf8(
                wrk / "slide_plan.json",
                {
                    "mode": "fresh_generation",
                    "language": "en-US",
                    "slides": [
                        {
                            "slide_number": 1,
                            "role": "method_arch",
                            "action": "generate",
                            "title": "Conceptual Architecture Overview Without Raw Figure File",
                            "bullets": ["EdgeNet processes seismic waveforms on-device using 14.5 mW power budget."],
                            "visual_mode": "text_only",
                            "exhibit_kind": "schematic_diagram",
                            "speaker_notes": "Explain architecture verbally since no diagram bitmap was supplied in input.",
                            "provenance": [{"source_id": "S1", "locator": "S1:L001", "quote": "Seismic sensor consumes 14.5 mW with 0.082 s picking RMSE."}],
                        },
                        {
                            "slide_number": 2,
                            "role": "quantitative_results",
                            "action": "generate",
                            "title": "Power Reduction Verified with Unit-Homogeneous Chart and Exact Table",
                            "bullets": ["EdgeNet lowers power to 14.5 mW while retaining 0.082 s picking RMSE."],
                            "visual_mode": "redraw_from_data",
                            "table_spec": {"headers": ["Mode", "Power_mW", "Picking_RMSE_s"], "rows": [["EdgeNet", "14.5", "0.082"], ["CloudBase", "182.0", "0.095"]], "caption": "Source: sensor.csv"},
                            "chart_spec": {
                                "chart_type": "bar",
                                "title": "Power vs RMSE Mixed Input",
                                "categories": ["EdgeNet", "CloudBase"],
                                "series": [
                                    {"name": "Power_mW", "values": [14.5, 182.0]},
                                    {"name": "Picking_RMSE_s", "values": [0.082, 0.095]},
                                ],
                                "source_ref": "sensor.csv",
                            },
                            "speaker_notes": "Highlight the 12.5x power drop on the single-axis mW chart and cite 0.082 s RMSE from the paired table.",
                            "provenance": [{"source_id": "T1", "locator": "T1:R001", "quote": "EdgeNet | 14.5 | 0.082"}],
                        },
                    ],
                },
            )
            CompositionOrchestrator().run(inp, wrk, out)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            bp_norm = json.loads((wrk / "normalized_blueprint.json").read_text(encoding="utf-8"))
            bp_slides = bp_norm["slides"]
            res = json.loads((out / "result.json").read_text(encoding="utf-8"))
            audit = json.loads((out / "export-verification.json").read_text(encoding="utf-8"))
            # Verify text_only schematic_diagram normalized to narrative_synthesis
            assert bp_slides[0]["exhibit_kind"] == "narrative_synthesis"
            # Verify mixed-unit Picking_RMSE_s stripped from single-axis chart & policy logged
            ch_series = bp_slides[1]["chart_payload"]["series"]
            assert [s["name"] for s in ch_series] == ["Power_mW"]
            comp_checks = res.get("compliance_checks") or {}
            pols = comp_checks.get("chart_unit_homogeneity_policy") or []
            first_pol = pols[0] if pols else {}
            assert first_pol and "Picking_RMSE_s" in (first_pol.get("omitted_series") or [])
            assert audit.get("chart_unit_homogeneity_policy")
            assert not (out / "deck_audit.json").exists() and ver["ok"] is True
            return f"stripped={first_pol['omitted_series']}, text_only_exhibit={bp_slides[0]['exhibit_kind']}"

        _run_case("16_mixed_unit_chart_guard_and_exhibit_norm", t16_mixed_unit_chart_and_exhibit_norm)

        # Test 17: Autofix SHA-256 bit-for-bit synchronization across ALL output files
        def t17_autofix_sha_sync() -> str:
            from slide_atelier import sha256_file
            from slide_atelier.context_ingestor import PptxSnapshotReader

            base = root / "t17"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            _make_base_pptx(inp / "start_v0.pptx", [("Baseline Slide", ["Keep intact 12.4 mW"], "Natural baseline speaker narrative.")])
            (inp / "case.json").write_text(
                json.dumps(
                    {
                        "case_id": "ST-17-SHA",
                        "task_instruction": "Edit start_v0.pptx and emit version-diff.json and export-verification.json",
                        "output_contract": {
                            "deck": {"type": "path"},
                            "version_diff": {"type": "path"},
                            "export_verification": {"type": "path"},
                        },
                    }
                ),
                encoding="utf-8",
            )
            (inp / "notes.md").write_text("Updated edge power drops to 5.4 mW at 0.45 ms latency.\n", encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            write_json_utf8(
                wrk / "slide_plan.json",
                {
                    "mode": "iterative_edit",
                    "language": "en-US",
                    "slides": [
                        {
                            "slide_number": 1,
                            "role": "quantitative_results",
                            "action": "edit",
                            "source_slide_number": 1,
                            "title": "Updated Power Drops to 5.4 mW",
                            "bullets": ["Updated edge power drops to 5.4 mW at 0.45 ms latency."],
                            "speaker_notes": "Here we explain how the revised hardware design achieves 5.4 mW at sub-millisecond speed.",
                        }
                    ],
                },
            )
            CompositionOrchestrator().run(inp, wrk, out)
            deck_p = out / "deck.pptx"
            pre_sha = sha256_file(deck_p)
            # Inject a genuine screen4x3 defect into deck.pptx so verify --autofix MUST mutate deck.pptx on disk!
            with zipfile.ZipFile(deck_p, "r") as zin:
                parts = {n: zin.read(n) for n in zin.namelist()}
            pres = ET.fromstring(parts["ppt/presentation.xml"])
            pres.find(f"{{{NS_P}}}sldSz").attrib["type"] = "screen4x3"
            parts["ppt/presentation.xml"] = ET.tostring(pres, encoding="utf-8", xml_declaration=True)
            with zipfile.ZipFile(deck_p, "w", zipfile.ZIP_DEFLATED) as zout:
                for k, v in parts.items():
                    zout.writestr(k, v)
            mutated_pre_sha = sha256_file(deck_p)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            final_sha = sha256_file(deck_p)
            assert ver["ok"] is True and final_sha != mutated_pre_sha and final_sha != pre_sha

            vd_raw = (out / "version-diff.json").read_text(encoding="utf-8")
            vd = json.loads(vd_raw)
            ev_ver = json.loads((out / "export-verification.json").read_text(encoding="utf-8"))
            res_obj = json.loads((out / "result.json").read_text(encoding="utf-8"))
            post_prof = PptxSnapshotReader().inspect(deck_p, "deck.pptx", "verify")
            final_s1_xml_sha = post_prof.slides[0].xml_sha256

            assert vd["v1_sha256"] == final_sha
            assert final_sha in vd["rollback_hint"] and pre_sha not in vd["rollback_hint"]
            assert any(final_sha in st for st in vd["rollback_steps"])
            assert vd["change_log"][0]["after_xml_sha256"] == final_s1_xml_sha
            assert ev_ver["diff_summary"]["v1_sha256"] == final_sha
            assert final_sha in ev_ver["diff_summary"]["rollback_hint"]
            assert res_obj["render_and_version_log"]["v1_sha256"] == final_sha
            assert final_sha in res_obj["render_and_version_log"]["rollback_hint"]
            return f"final_sha={final_sha[:12]} synced across all 3 JSONs (pre={pre_sha[:8]})"

        _run_case("17_autofix_sha_sync", t17_autofix_sha_sync)

        # Test 18: Natural spoken speaker notes preserved + clean natural fallback (zero mid-word cut / meta boilerplate)
        def t18_natural_notes_preserved() -> str:
            from slide_atelier import SlideSpec
            from slide_atelier.slot_composer import NotesSynthesizer

            bullets = [
                "54.6% power reduction on edge MCU",
                "0.082 s picking RMSE preserved across test stations",
                "Operates at -20 C without thermal throttling",
            ]
            natural_note = (
                "Turning to our empirical benchmarks, our edge MCU achieves a 54.6% power reduction "
                "while holding picking RMSE at 0.082 s across stations, even down to -20 C without thermal throttling. "
                "This confirms that quantization preserves arrival-time precision for field deployment."
            )
            assert NotesSynthesizer.is_too_similar_to_body(natural_note, "\n".join(bullets), bullets) is False
            exact_copy = "\n".join(bullets)
            assert NotesSynthesizer.is_too_similar_to_body(exact_copy, "\n".join(bullets), bullets) is True

            spec = SlideSpec(
                slide_number=4,
                role="quantitative_results",
                action="generate",
                source_slide_number=None,
                title="Empirical Evaluation: 54.6% Power Reduction at 0.082 s Picking RMSE",
                bullets=bullets,
                exhibit_ref="benchmark_ablation.csv (Native Table & Chart)",
            )
            fb = NotesSynthesizer.craft_unique_note(
                spec,
                prev_title="Edge Inference Architecture and Quantization Pipeline",
                next_title="Field Deployment Schedule and Thermal Operating Envelope",
                is_zh=False,
            )
            assert "Walk the audience through" not in fb and "cite S1:" not in fb
            assert "54.6% Power Reduction at 0.082 s Picking RMSE" in fb
            assert "Field Deployment Schedule and Thermal Operating Envelope" in fb
            return "natural_preserved=True, fallback_clean=True"

        _run_case("18_natural_notes_preserved", t18_natural_notes_preserved)

        # Test 19: path_object contract typed paths + status="answered" + <7400 B + compliance_checks in first 4000 B
        def t19_path_object_contract_compact() -> str:
            base = root / "t19"
            inp, wrk, out = base / "in", base / "work", base / "out"
            inp.mkdir(parents=True)
            (inp / "case.json").write_text(
                json.dumps(
                    {
                        "case_id": "ST-19-PATH",
                        "task_instruction": "Build 5-slide reviewer deck from notes.md and ablate.csv.",
                        "output_contract": {
                            "deck": {"type": "path"},
                            "speaker_notes": {"type": "path"},
                            "version_diff": {"type": "path"},
                            "evidence_links": {"type": "path"},
                            "export_verification": {"type": "path"},
                        },
                    }
                ),
                encoding="utf-8",
            )
            (inp / "notes.md").write_text(
                "# Low-Power Seismic Edge Picker\nPower drops by 54.6% to 12.4 mW at 0.45 ms latency and -20 C.\n",
                encoding="utf-8",
            )
            (inp / "ablate.csv").write_text("Variant,Power_mW,Latency_ms\nOurs,12.4,0.45\nBase,27.3,1.20\n", encoding="utf-8")
            IntakeOrchestrator().run(inp, wrk, out)
            CompositionOrchestrator().run(inp, wrk, out)
            ver = VerificationExporter().run(inp, wrk, out, autofix=True)
            raw_res = (out / "result.json").read_text(encoding="utf-8")
            res = json.loads(raw_res)
            nbytes = len(raw_res.encode("utf-8"))
            assert ver["ok"] is True and res["status"] == "answered"
            assert res["deck"] == {"type": "path", "value": "deck.pptx"}
            assert res["version_diff"] == {"type": "path", "value": "version-diff.json"}
            assert nbytes < 7400
            cc_pos = raw_res.encode("utf-8").find(b'"compliance_checks"')
            assert 0 < cc_pos < 4000, f"compliance_checks too deep at byte {cc_pos}"
            assert "fonts_installed" in res["compliance_checks"] and "ooxml_ok" in res["compliance_checks"]
            return f"status={res['status']}, bytes={nbytes}<7400, compliance_offset={cc_pos}<4000"

        _run_case("19_path_object_contract_compact", t19_path_object_contract_compact)

        # Test 20: Strict word-bounded numeric+unit extraction
        def t20_numeric_unit_boundaries() -> str:
            from slide_atelier import extract_numeric_tokens

            sample = "Slide 1 keep baseline: 0.45 ms latency, 54.6% savings, -20 C cold test, 12.4 mW budget, 0.84 wt% Cu, 64.8 umol g^-1 h^-1."
            toks = extract_numeric_tokens(sample)
            assert "0.45 ms" in toks and "0.45 m" not in toks
            assert "1 k" not in toks and "1 K" not in toks
            assert "54.6%" in toks and "-20 C" in toks and "12.4 mW" in toks and "0.84 wt%" in toks
            assert "64.8 umol g^-1 h^-1" in toks
            return f"tokens={toks}"

        _run_case("20_numeric_unit_boundaries", t20_numeric_unit_boundaries)

    passed = sum(1 for r in results if r["ok"])
    summary = {"ok": passed == len(results), "passed": passed, "total": len(results), "results": results}
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0 if summary["ok"] else 1


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="SlideAtelier Academic PPT Generation & Iterative Edit CLI")
    parser.add_argument("--selftest", action="store_true", help="Run 12 offline adversarial self-tests")
    sub = parser.add_subparsers(dest="command")

    for name in ("intake", "compose", "verify", "finalize", "safe-run"):
        sp = sub.add_parser(name)
        sp.add_argument("--input", default="/input")
        sp.add_argument("--work", default="/app/work")
        sp.add_argument("--out", "--output", dest="out", default="/app/output")
        if name in ("compose", "finalize", "safe-run"):
            sp.add_argument("--plan", default=None)
            sp.add_argument("--stdlib-only", action="store_true")
        if name in ("verify", "finalize", "safe-run"):
            sp.add_argument("--autofix", action="store_true", default=True)
            sp.add_argument("--no-autofix", dest="autofix", action="store_false")
            sp.add_argument("--stdlib-render", action="store_true")
        if name == "safe-run":
            sp.add_argument("--case", default=None)
            sp.add_argument("--output-file", dest="output", default=None)
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if args.selftest:
        return run_selftest()
    match args.command:
        case "intake":
            return _cmd_intake(args)
        case "compose":
            return _cmd_compose(args)
        case "verify":
            return _cmd_verify(args)
        case "finalize":
            return _cmd_finalize(args)
        case "safe-run":
            return _cmd_safe_run(args)
        case _:
            parser.print_help()
            return 0


if __name__ == "__main__":
    raise SystemExit(main())
