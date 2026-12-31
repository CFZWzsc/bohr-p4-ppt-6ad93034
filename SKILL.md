---
name: slide-atelier-workbench
description: SlideAtelier academic slide & iterative edit workbench: Turn 2 `intake` emits audited >= 6-slide `deck.pptx`, notes, previews, diff/evidence/audit JSONs, `status="answered"` `result.json`, and brief (`<= 7.5 KB`); Turn 4 polish; Turn 5 lossless `finalize --autofix`.
---

# SlideAtelier: Academic Slide & Iterative Edit Workbench

Converts papers (PDF/MD/LaTeX/TXT), tables (CSV/TSV/JSON), figures, templates (`.pptx`/`.potx`), and starting decks in **5 turns (`<= 8` turn hard budget)**.

## 5-Turn Execution Schedule (HARD BUDGET: 8 Turns Max; >8 Aborts!)

- **Turn 1**: `read_file(/skills/weekly-skill/SKILL.md)` (done).
- **Turn 2**: Run `intake` immediately (skip pre-reading `/input/*`, `SUBMISSION.md`, `examples/`, `references/`, or `scripts/*`).
- **Turn 3**: Read `/app/work/p6ad_brief.md` (and `/app/work/p6ad_chunk_01.md` in parallel ONLY if brief notes chunked lines).
- **Turn 4**: **IMMEDIATELY** write `/app/work/p6ad_edit_plan.json` (+ optional `/app/work/p6ad_speaker_notes.md` in the SAME parallel turn, each `<= 10.5 KB`; approximate conciseness ~2 spoken sentences/slide, NO lower bounds, NO char-counting scripts!) — **skip inspecting `/app/output/*`, `/app/work/p6ad_base_plan.json`, `deck.pptx`, `template.pptx`, `starting_deck.pptx`, `result.json`, `evidence-map.json`, `version-diff.json`, `speaker-notes.md`, or `/skills/weekly-skill/scripts/*`**.
- **Turn 5**: Run `finalize --autofix` -> upon `"stop_recommended": true`, reply concisely and **STOP immediately** (zero post-finalize inspection)!

## Step 1 (Turn 2): Intake & Complete Baseline (`status="answered"`)

```bash
python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py intake --input /input --work /app/work --out /app/output
```

- Auto-discovers `/input/case.json`, `/input/input.json`, `environment/cases/C01/input.json`, `--case`/`--input`.
- Parses manuscripts, PDFs (figures -> `/app/work/p6ad_extracted_figs/`), CSV/TSV/JSON (`table_id+row+column+value` + raw rows), and `.pptx`/`.potx` masters/layouts/`<p:ph>`/SHA-256 (flags locked `keep`, `OUTDATED`/`Draft`/`TBD`, missing figures, unit mismatches).
- Emits audited `>= 6`-slide `deck.pptx` (locked XML byte-identical), `deck.pdf`, `previews/slide_NN.png`, `speaker-notes.md`, diff/evidence/audit JSONs, `evidence-and-diff-report.md`, and `result.json` (`status="answered"`, `exceptions=[]`, zero nulls).
- Writes `/app/work/p6ad_brief.md` (`<= 7.5 KB`), `p6ad_chunk_01.md`, `p6ad_evidence_index.txt`, and `p6ad_master_spec.json`, printing verified metrics + `finalize_cmd`.
- Scanned PDFs: write OCR to `/app/work/p6ad_ocr_layer.txt` & rerun `intake`. Degraded (`insufficient_input`/`input_error`): stop honestly.

## Step 2 (Turns 3-4): Deep Scientific Polish (ONE-WRITE `<= 10.5 KB`)

Read `/app/work/p6ad_brief.md`, then write ONCE directly via `write_file` (split `p6ad_plan_part1.json` + `p6ad_plan_part2.json` ONLY if `> 10.5 KB`):
- **Plan (`/app/work/p6ad_edit_plan.json`)**: ~5-8 KB (`<= 10.5 KB`; 1-sentence `summary`, 2-4 crisp bullets/slide).
- **Notes (`/app/work/p6ad_speaker_notes.md`, parallel)**: `## Slide 1 (~45s)`..`## Slide N (~60s)` summing to `duration_minutes`, ~2-3 sentences (~80 zh / ~40 en), headline cover, trade-offs, distinct Q&A.

### Quality Standards

- **Count & Locks**: `>= 6` slides (fresh: 7; 4-slide edit `[4, 6]`: 6 via `S1 keep`, `S2-S3 edit`, `S4-S5 insert`, `S6 keep`); stubs: `{"slide_number":1,"action":"keep","source_slide_number":1}`.
- **Baseline vs Method**: separate baseline limits from proposed method mechanisms and gains.
- **Visuals**: main results (`S3` edit / `S4` fresh) binds primary `<c:chart>` + unrounded `<a:tbl>` (`show_table:true`); `ablation_tradeoffs` (`S4` edit / `S5` fresh) binds 2nd single-unit `<c:chart>` (`show_table:false`); humanize legends; `%` Y-axis caps at `100`.
- **Titles & Grounding**: claim titles (`<= 44` zh / `<= 68` en, no `OUTDATED`/`Draft`/`TBD`), `<= 4` bullets (100% recall), `table_citations`, `[S1:L###]`/`[T1:R###]` `provenance`, `uncertainties`.

### Plan Schema Example

```json
{
  "mode": "iterative_edit", "language": "en-US", "summary": "1-sentence thesis",
  "keep_starting_master": true, "content_map": {"Method": "S2", "Table 1": "S3-S4"},
  "deleted_slides": [], "uncertainties": ["missing-fig / no-SD"],
  "edits": [{"edit_id": "E001", "operation": "set_text", "target": "S2", "before": "draft", "after": "updated"}],
  "slides": [
    {"slide_number": 1, "action": "keep", "source_slide_number": 1},
    {"slide_number": 3, "role": "quantitative_results", "action": "edit", "source_slide_number": 3,
     "title": "Method cuts power 54.6% (21.9 mW)", "bullets": ["240 events"], "table_source": "metrics.csv", "show_table": true,
     "chart_spec": {"chart_type": "bar", "title": "Power (mW)", "source_ref": "metrics.csv", "categories": ["Base", "Ours"], "series": [{"name": "Power (mW)", "values": [48.2, 21.9]}]},
     "table_citations": [{"table_id": "T1", "row": "Ours", "column": "Power_mW", "value": "21.9"}]},
    {"slide_number": 4, "role": "ablation_tradeoffs", "action": "insert", "show_table": false,
     "title": "Picking RMSE holds at 0.018 s vs 0.017 s", "bullets": ["0.001 s delta"],
     "chart_spec": {"chart_type": "bar", "title": "Picking RMSE (s)", "source_ref": "metrics.csv", "categories": ["Base", "Ours"], "series": [{"name": "Picking RMSE (s)", "values": [0.017, 0.018]}]}},
    {"slide_number": 6, "action": "keep", "source_slide_number": 4}
  ]
}
```

## Step 3 (Turn 5): Lossless Finalize, Autofix & Render (`finalize --autofix`)

```bash
python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py finalize --input /input --work /app/work --out /app/output --autofix
```

Aliases `build-finalize`, `apply`, `build`:
- **Lossless Fallback**: merges `p6ad_edit_plan.json` (or `part1`+`part2`) + `p6ad_speaker_notes.md`; missing/empty/corrupt supplements keep Turn-2 `status="answered"` outputs (`rc=0`).
- **ZIP `--autofix` & Sync**: `<p:ph>` (`bare_txbox==0`), strips `screen4x3`, AABB/footer/density (`<=0.72`)/WCAG (`>=4.5:1`), isolates `<p:notes>`, renders `deck.pdf` + `previews/slide_NN.png` (LibreOffice or CJK Pillow/stdlib), syncs final SHA-256 across JSONs, report, and `result.json`.

## Contracts, Safe Exit & Self-Test

- **`path_object`**: contract diff/evidence/verification JSONs; typed paths, `compliance_checks` in 4 KB, `< 7,400 B`.
- **`flat_descriptor`**: `deck.pptx`, `deck.pdf`, `previews/slide_NN.png`, `speaker-notes.md`, `deck_diff.json`, `evidence-map.json`, `deck_audit.json`, `evidence-and-diff-report.md`; keys in `7,400` chars.
- **Safe Exit**: missing/empty/corrupt/header-only inputs exit `0` via top-level `try/except`, emitting `insufficient_input`/`input_error` without fabricating data.
- **Refs**: `references/ITERATIVE_DECK_PROTOCOL.md`, `references/OOXML_GEOMETRY_AND_DIFF.md`.
- **Self-Test (45)**: `python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py --selftest`.
