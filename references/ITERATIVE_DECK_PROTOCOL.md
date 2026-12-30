# SlideAtelier 成稿、兼容规划与多轮迭代修订规程

## 1. 叙事角色唯一性、视觉密度与主张式标题

每套学术幻灯片必须形成自洽的论证主线，页级 `role` 在全稿内不可重复，且每页标题须为完整主张句（禁止使用“方法”“实验结果”“Results”等空泛标签，禁止任何半词或省略号截断）：
- `title_hook`（兼容 `title`/`cover`/`overview`）：封面锚点，交代研究主题、汇报受众与核心结论线索。
- `problem_gap`（兼容 `question`）：点明现有方法的定量瓶颈与本文切入点。
- `method_arch`（兼容 `method`）：提炼创新设计、实验方案或机理架构，禁止粘贴论文整段摘要。
- `quantitative_results`（兼容 `result`）：绑定 CSV/TSV/JSON 原生表格或图表，呈现精确主指标与对照基线。
- `ablation_tradeoffs`：展示消融实验、参数权衡或关键驱动因子。
- `limitations_scope`（兼容 `limit`/`discussion`）：坦诚披露实验边界、工况限制与后续验证方向。
- `conclusion_takeaways`（兼容 `conclusion`/`recap`/`guide`）：总结可复核结论或阅读指引，呼应开篇科学问题。

当任一页面（含结论页与总结页）超过 5 条要点、超出加权词数上限或在 `13 pt` 下超出占位符高度时，`slot_composer.py` 自动执行**对称均衡分页**（每续页均保留 `2–5` 条要点并承接父页自然讲稿，绝不生成 1 要点孤儿续页；角色后缀 `_cont2`，标题附加“（续 2/2）”或“(Cont. 2/2)”），保障视觉面积占比 `<= 0.72` 与零硬截断。

## 2. 既有初稿多轮局部修订规则

执行 `scripts/deck_edit_cli.py intake` 后，系统会将起始 `.pptx` 的母版哈希、全部版式槽位及逐页内容写入 `/app/work/baseline_snapshot.json`（并将逐页文本编入 `/app/work/evidence_ledger.txt` 的 `[D01:L001]` 条目）。在 `iterative_edit`（兼容别名 `localized_edit`）模式下：
1. **`keep` 页**：直接保留原始 `<p:sldId>` 与 XML 字节，不做任何文本、样式或布局改动，保证未涉及页面零漂移（`before_xml_sha256 == after_xml_sha256`）。
2. **`edit` 页**：仅在原页 `<p:ph>` 槽位内更新标题、要点或附加无重叠数据表/图表，绝不破坏 `slideMaster` 与页脚规范；若显式指定 `keep_starting_master: false` 且存在新模板，则安全迁移至目标模板。
3. **`delete` / `insert` / `reorder`**：安全移除被删页关系或基于原母版插入新页，并按蓝图重排 `<p:sldIdLst>`。
4. **受众与语言适配**：支持面向导师、评审专家、同行学者或中英双语的精准改写，全程保持专业术语、符号和原文数值零失真。
5. **可追溯回退与规范编辑日志**：每次构建自动按契约输出单一规范文件（`version-diff.json` / `edit-log.json` / `deck_diff.json`），记录 `v0_sha256 -> v1_sha256`、`master_hashes_unchanged`、`untouched_slides_preserved`、结构化 `edits[]` 与 `--autofix` 后同步更新的回退步骤。

## 3. 图表数据绑定、单轴同量纲与讲稿隔离

- **原生表/图（`redraw_from_data`）与双指标双图策略**：仅在存在 CSV/TSV/结构化表底数时启用，直接读取原始字符串渲染 `<a:tbl>` 或 `<c:chart>`；当 CSV 含 2 个异量纲主指标且页数预算 `>= 6` 页时，优先安排 2 页独立定量页各绘 1 幅单轴同量纲原生 `<c:chart>`；`ChartUnitGuard` 自动剥离异单位或 `>10x` 跨量级列，保留在配对原生表格中并写入 `chart_unit_homogeneity_policy`；缺误差棒列须诚实披露。
- **原图引用（`cite_original`）**：显微图像、装置图、机理示意图或 PDF 提取原图强制锁纵横比嵌入，绝不凭空重绘曲线。
- **讲稿物理隔离与表达保护**：口播讲稿写入 `notesSlide` 及 `speaker-notes.md`，承担页间过渡语、口头强调与答辩 Q&A 证据定位；双阈值去重精准拦截正文照搬，同时完整保护自然原创口播表达。
