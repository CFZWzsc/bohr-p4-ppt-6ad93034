# SlideAtelier 成稿与多轮迭代修订操作规程

## 1. 叙事角色唯一性与内容取舍

每套学术幻灯片必须形成自洽的论证骨架，页级 `role` 在全稿内不可重复：
- `title_hook`：封面锚点，交代研究主题、汇报受众与核心结论线索。
- `problem_gap`：点明现有方法的定量瓶颈与本文切入点。
- `method_arch`：提炼创新设计、实验方案或机理架构，禁止粘贴论文整段摘要。
- `quantitative_results`：绑定 CSV/TSV/JSON 原生表格或图表，呈现精确主指标与对照基线。
- `ablation_tradeoffs`：展示消融实验、参数权衡或关键驱动因子。
- `limitations_scope`：坦诚披露实验边界、工况限制与后续验证方向。
- `conclusion_takeaways`：总结可复核结论，呼应开篇科学问题。

当某页要点在 `13 pt` 字号下仍超出占位符可用高度时，`slot_composer.py` 自动切分出续页（角色后缀 `_cont2`，标题附加“（续 2/2）”或“(Cont. 2/2)”），彻底杜绝 28/30 字符硬截断。

## 2. 既有初稿多轮局部修订规则

执行 `scripts/deck_edit_cli.py intake` 后，系统会将起始 `.pptx` 的母版哈希、全部版式槽位及逐页内容写入 `/app/work/baseline_snapshot.json` 作为 `v0` 基线。在 `iterative_edit` 模式下：
1. **`keep` 页**：直接保留原始 `<p:sldId>` 与 XML 字节，不做任何文本、样式或布局改动，保证未涉及页面零漂移。
2. **`edit` 页**：仅在原页 `<p:ph>` 槽位内更新标题、要点或附加无重叠数据表/图表，绝不破坏 `slideMaster` 与页脚规范。
3. **`delete` / `insert` / `reorder`**：安全移除被删页关系或基于原母版插入新页，并按蓝图重排 `<p:sldIdLst>`。
4. **受众与语言适配**：支持面向导师、评审专家、同行学者或中英双语的精准改写，全程保持专业术语、符号和原文数值零失真。
5. **可追溯回退**：每次构建自动产出 `deck_diff.json`，记录 `v0_sha256 -> v1_sha256`、`master_hashes_unchanged`、`untouched_slides_preserved`、逐页变更前后对比与明确回退指令。

## 3. 图表数据绑定与讲稿隔离

- **原生表/图（`redraw_from_data`）**：仅在存在 CSV/TSV/结构化表底数时启用，直接读取原始字符串渲染 `<a:tbl>` 或 `<c:chart>`，禁止凭记忆取整。
- **原图引用（`cite_original`）**：显微图像、装置图、机理示意图或无底数位图强制锁纵横比嵌入，绝不凭空重绘曲线。
- **讲稿物理隔离**：口播讲稿写入 `notesSlide` 及 `speaker-notes.md`，包含页间过渡语、口头强调点与答辩 Q&A 证据定位；禁止将幻灯片要点整句搬运到备注，也禁止各页共用固定模板话术。
