# SlideAtelier 分回合规划、单元格对齐与多轮原位修订规程

## 1. 叙事角色唯一性、主张式标题与视觉密度闸门

每套学术演示文稿必须构成自洽的论证主线，页级 `role` 在全稿内不可重复，且每页标题须为完整人类可读主张句（中文 `<= 44` 字 / 英文 `<= 68` 字符，严禁“方法”“Results”等空泛标签、裸 CSV 列名及半词/省略号截断）：
- `title_hook`（兼容 `title`/`cover`/`overview`）：封面锚点，直击研究主题与主指标核心突破（严禁以副产物指标充当封面主结论）。
- `problem_gap`（兼容 `question`）：严格源自背景章节，点明既有方法的定量瓶颈与本文切入点。
- `method_arch`（兼容 `method`）：严格源自方法章节，提炼机理架构与关键设计参数，禁止粘贴整段摘要。
- `quantitative_results`（兼容 `result`）：绑定 CSV/TSV/JSON 原生单轴 `<c:chart>` 或 `<a:tbl>`，呈现精确未舍入主指标与对照基线。
- `ablation_tradeoffs`：展示第二量纲独立单轴图表、未舍入原表核验或多指标权衡分析。
- `limitations_scope`（兼容 `limit`/`discussion`）：坦诚披露实验工况边界、缺图文件与缺失标准差/误差棒列。
- `conclusion_takeaways`（兼容 `conclusion`/`recap`/`guide`）：将可核验定量结论与适用边界并列收束。

当任一非锁定页超过 5 条要点、超出加权词数上限或在 `13 pt` 下超出占位符高度时，`slot_composer.py` 自动执行**对称均衡分页**（每续页均保留 `2–5` 条要点并承接自然讲稿，绝不生成 1 要点孤儿续页），保障视觉面积占比 `<= 0.72` 与零硬截断。

## 2. 三步高速收敛执行与原位迭代修订规则

1. **Step 1（`/skills/weekly-skill/scripts/deck_edit_cli.py intake`）**：自动识别四类输入拓扑，生成 `/app/work/p6ad_master_spec.json`、`/app/work/p6ad_brief.md`（`<= 4,500 B`）、按 `<= 6,000 B`/块切分的 `/app/work/p6ad_chunk_01.md`、完整锚点索引 `/app/work/p6ad_evidence_index.txt` 与 `/app/work/p6ad_run_state.json`，并同步直接运行确定性规划、原生 OOXML 装配、`--autofix` 修复与预览导出，一步落盘完整的 `>= 6` 页可编辑 `deck.pptx`、讲稿与终态 `status="answered"` 的 `/app/output/result.json`。
2. **Step 2（可选精修 `/app/work/p6ad_edit_plan.json` 或 `p6ad_plan_part1/part2.json` + `/app/work/p6ad_speaker_notes.md`，各推荐 `<= 8,500 B`）**：撰写结构化页面蓝图（含页级动作、主张标题、要点、单轴图表配置、`table_source`/`show_table`、`table_citations`、`provenance`、`content_map`、`edits` 与 `uncertainties`）与会议级口播讲稿（`## Slide 1 (~45s)` … `## Slide N (~60s)`，与 `duration_minutes` 对齐并附差异化答辩预案）。
3. **Step 3（`/skills/weekly-skill/scripts/deck_edit_cli.py finalize --autofix`）**：无损整合精修蓝图与讲稿（若 Step 2 文件缺失、为空或 JSON 损坏，自动无损保留 Step 1 已落盘的完整 `>= 6` 页 `status="answered"` 套件并以退出码 `0` 返回），并守卫以下原位修订与页数纪律：
   - **`keep` 锁定页**：直接保留原始 `<p:sldId>` 与 XML 字节，不做任何文本或版式改动（`before_xml_sha256 == after_xml_sha256`、`untouched_drift == 0`）。
   - **`edit` 页**：仅在原页 `<p:ph>` 槽位内更新标题、要点或附加无重叠数据图表，绝不破坏 `slideMaster` 与页脚规范。
   - **`insert` / `delete` / `reorder` 与 `>= 6` 页下限**：预算允许 `>= 6` 页时（包括 `[4, 6]` 迭代修订案例），在锁定尾页前有序插入未舍入原表核验页（`ablation_tradeoffs`）与局限披露页（`limitations_scope`），确保终版精准满足 `>= 6` 页且锁定页零漂移。
   - **可回退版本差分**：按契约输出单一规范文件（`version-diff.json` / `edit-log.json` / `deck_diff.json`），记录 `v0_sha256 -> v1_sha256`、`before_text -> after_text`、`master_hashes_unchanged`、逐页 64 位 XML 哈希与 `--autofix` 后同步更新的回退步骤。

## 3. 图表单轴同量纲、逐单元格对齐与讲稿隔离

- **单轴同量纲与逐单元格溯源**：`ChartUnitGuard` 自动剥离异单位或 `>10x` 跨量级列，辅量纲保留在未舍入原生 `<a:tbl>` 中；`EvidenceNumericAuditor` 依据 `p6ad_master_spec.json` 中的 `table_cell_ledger` 对全部 `table_citations` 执行 `table_id + row + column + value` 逐字对齐核验，并写入 `evidence-map.json`/`evidence-links.json` 与 `evidence-and-diff-report.md`。
- **原图引用（`cite_original`）与缺图披露**：显微图、装置图、机理图或 `/app/work/p6ad_extracted_figs/` 提取原图强制锁纵横比嵌入；输入包缺失原文提及图件时如实写入 `uncertainties`/`exceptions` 与局限页，绝不凭空重绘。
- **讲稿物理隔离**：口播讲稿写入 `notesSlide` 与 `speaker-notes.md`，双阈值检测拦截照搬正文与重复 Q&A，同时完整保留阶段 3B 撰写的自然口播 prose。
