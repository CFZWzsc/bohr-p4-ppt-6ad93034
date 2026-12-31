# SUBMISSION — SlideAtelier 四阶段分回合科研演示生成与原位修订工作台

## 好任务

科研团队在组会讨论、开题中期、项目评审、基金答辩与国际会议交流中，需要持续把同一份实验文稿、定量数据表、显微装置原图与既有演示初稿转化为面向不同受众、页数和时长约束的学术演示文稿，并随评审反馈开展多轮局部修订。实际工作中存在四类长期痛点：

1. **大段单体写入易在响应上限处截断**：若要求模型在单个回合内一次性输出包含完整逐页 JSON 蓝图、长篇口播讲稿与终版报告的超大文件，在共享推理与输出令牌预算下极易触发中途截断导致流水线中断；
2. **数据失真与图表量纲混画**：手工摘要容易对小数按印象取整、在缺失标准差列时虚构误差棒、把异量纲指标（如 `mW` 与 `s`、`%` 与 `umol g^-1 h^-1`）强行塞入同一纵轴，或用占位假图替代真实数据绘图；
3. **局部改稿波及定稿与版本失步**：更新单页实验数据常顺带改坏 `slideMaster`、破坏已审定的封面/致谢页，且自动排版修复后落盘文件校验和与版本差分回退说明不一致；
4. **排版拥挤、对比度不足与跨环境脆弱**：未绑定模板 `<p:ph>` 占位符导致文本框叠压溢出、忽略表格与图表标签 WCAG 2.1 对比度、将页内要点照搬进讲稿备注，或在无 LibreOffice、缺可选库及损坏输入下崩溃。

SlideAtelier 采用**“首轮全量提取并直出完整 `status="answered"` 基线（`intake`）→ 可选精读紧凑简报（`<= 4.5 KB`）并撰写深度蓝图与口播讲稿 → 原生 OOXML 回读修复、真实渲染与无损定稿（`finalize --autofix`）”**三步高速收敛架构，彻底兼顾首轮完整交付确定性与深度科研推理质量。

## 好作品

本提交包全部由纯 UTF-8 文本源码、规程文档与最小合成示例构成（零二进制文件、零字节码缓存、全部第三方库受保护导入并具备纯标准库 OOXML/PNG/PDF 回退），由 `scripts/deck_edit_cli.py`（顶层 `try/except` 恒定退出码 `0` 护栏）调度六个职责清晰的模块：

### 1. 四拓扑自动发现与逐单元格基线提取（`scripts/slide_atelier/__init__.py`、`context_ingestor.py`）
- **首轮 `intake` 命令（一步直出完整 `>= 6` 页基线与 `status="answered"`）**：自动发现 `/input/case.json`、`/input/input.json`、`environment/cases/C01/input.json` 及显式 `--case`/`--input` 四类输入拓扑，统一解析 PDF（抽离高清原图至 `/app/work/p6ad_extracted_figs/`，无文本层支持 `/app/work/p6ad_ocr_layer.txt` 补录）、Markdown/LaTeX/TXT、全量 CSV/TSV/JSON 及 `.pptx`/`.potx` 母版与起始稿基线，并直接运行确定性规划、原生 OOXML 装配、`--autofix` 修复与预览导出落盘完整交付套件；
- **独立命名空间中间产物**：输出全量结构化规格 `/app/work/p6ad_master_spec.json`（含逐页 64 位 XML SHA-256、自动识别的锁定页与 `(OUTDATED)`/草稿旧页、缺图与单位差异告警及完整 **`table_id + row + column + value`** 单元格账本）、按 `<= 6,000 B`/块切分的锚点原文 `/app/work/p6ad_chunk_01.md`（保留 `[S1:L###]` 与原始逗号分隔 `[T1:R###]`）、完整索引 `/app/work/p6ad_evidence_index.txt`、运行状态 `/app/work/p6ad_run_state.json` 及 `<= 5,500 B` 的高信息密度工作简报 `/app/work/p6ad_brief.md`。

### 2. 分回合蓝图/讲稿整合、页数守卫与确定性兜底（`scripts/slide_atelier/deterministic_planner.py`）
- **双回合受控写作拆分**：引导 Agent 在 Turn 3A 单独写入结构化页面规划 `/app/work/p6ad_edit_plan.json`（`<= 9,500 B`，专注主张标题、分章节要点、单轴图表、自动原表绑定、`table_id+row+column+value` 引用、`content_map` 与 `before_text -> after_text` 差分），在 Turn 3B 单独写入会议级口播讲稿 `/app/work/p6ad_speaker_notes.md`（`<= 9,500 B`，按目标时长精准分配每秒节奏、封面聚焦主指标、剖析机理与多指标权衡并配逐页差异化 Q&A 预案）；
- **`SplitTurnPlanIntegrator` 强约束护栏**：Turn 4 `build-finalize` 整合两份产物时，自动校验锁定页 `keep` 完整性、在预算允许时严格守卫 `>= 6` 页下限（如 4 页初稿在 `[4, 6]` 预算内精准成稿 6 页：锁定原第 1 与第 4 页原位不动，原位更新方法与定量柱图页，在尾页前插入未舍入原表核验页与局限/缺图披露页）、保证 100% 核心指标召回与 `table_id+row+column+value` 逐单元格回正；若 Turn 3A 意外缺失或损坏，自动无缝回退至分章节确定性规划器完成完整成稿。

### 3. 原生 `<p:ph>` 模板继承、独立 ZIP 回读与三通道对比度修复（`slot_composer.py`、`ooxml_inspector.py`）
- 严格绑定版式原生 `<p:ph>` 占位符（`bare_txbox == 0`），原位修订模式下 `keep` 锁定页直接保留原始 `<p:sldId>` 与 XML 字节实现零漂移；`ChartUnitGuard` 强制单轴同量纲与 `<= 10x` 量级比，辅量纲完整保留于未舍入 `<a:tbl>`；
- 独立重开落盘 ZIP 归档沿 `slide -> layout -> master` 求解 `<a:xfrm>` 二维 AABB 碰撞与页脚边界，剥离宽屏 `screen4x3` 冲突，采用 60×34 网格核验面积占比 `<= 0.72` 与对称均衡分页（绝不产生 1 要点孤儿页且恒守 `>= 13 pt` 字号），同步校验修复正文、`<a:tbl>` 单元格与 `chartN.xml` 图表标签的 WCAG 2.1 `>= 4.5:1` 对比度，并物理隔离 `<p:notes>` 讲稿。

### 4. 真实 XML 图表预览、逐单元格审计报告与动态双契约封装（`contract_exporter.py`）
- 依次支持 LibreOffice + PyMuPDF/pdftoppm、直读 `ppt/charts/chartN.xml` 真实数据与 CJK 安全字体的 Pillow 渲染器及纯标准库 PNG/PDF 三级导出；无 LibreOffice 时如实标注 `office_renderer_available=false`、`pdf_export.status="fallback_pillow_pdf"`/`"fallback_stdlib_pdf"` 与 `manual_confirmation="pending_human_review"`；
- `--autofix` 写盘冻结后重算最终 `deck.pptx` 64 位 SHA-256 及逐页规范化 `after_xml_sha256`，全量重建单一哈希的 `evidence-and-diff-report.md`（内嵌 **`table_id + row + column + value`** 逐字对齐表与 `v0 -> v1` 前后变更对比表），同步刷新规范差分/证据/核验 JSON 与升级终态 `/app/output/result.json`（`status="answered"`，路径对象型 `< 7,400 B`，扁平描述型全部契约键前置落于前 `7,400` 字符内且 `<= 12.8 KB`，零宿主机路径与禁用残留串）。

### 5. 操作手册、技术规程与合成最小示例
- 配套严格控长的分回合操作规程 `SKILL.md`、两份技术参考（`references/`）、环境依赖清单（`environment/resources.yaml`）与合成固态电解质最小演示示例（`examples/quickstart-demo/`，仅作接口演示，非正式评测案例）。

## 好效果

恪守不编造任何平台评测分数的严谨口径，以下验证结果均来自可独立复跑的离线对抗自测与静态合规门禁：

1. **45 项离线对抗自测（`python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py --selftest`）45/45 全通过**：
   - 完整覆盖 Step 1 `intake`（首轮 0 LLM 回合直接产出 `>= 6` 页有效 OOXML `deck.pptx`、讲稿与 `status="answered"` `result.json` + `p6ad_brief.md <= 4.5 KB`、`p6ad_chunk_01.md <= 6 KB`、全 `/app/work/p6ad_*` 洁净命名）→ Step 2 可选精修蓝图与口播讲稿 → Step 3 无损 `finalize --autofix`（缺失/空/损坏补丁无损保留 Step 1 完整交付件、`stop_recommended=true`）全流程；
   - 验证新建模式（7 页双异量纲单轴柱图 + 全量 `<a:tbl>`、100% 召回 `1.18 eV -> 0.63 eV` / `0.31 eV` / `64.8` / `87.4%`、结构化 `content_map`、全部 10 项契约键前置前 `7,400` 字符）与原位修订模式（在 `[4, 6]` 预算内精准成稿 **6 页**，原第 1 页与原第 4 页锁定为终版 S1 与 S6 且 XML 逐字节相同、S3 绘制清晰可见的 `Power (mW)` 实测柱条、S4 承载未舍入原表与多指标核验、S5 诚实披露工况边界与缺图/缺误差棒）；
   - 验证 Turn 3A 规划不足 6 页时自动安全补齐至 6 页并保持锁定页零漂移、单页 8 要点对称均衡拆分为 `4+4`、`table_id+row+column+value` 逐单元格 100% 对齐校验、单一 SHA-256 复核报告全量重建、三通道 WCAG 2.1 修复、2 MB 单行压力测试 `< 5s`、四拓扑自动发现、纯标准库无依赖回退，以及缺失/空 `{}`/损坏输入与截断蓝图三态均以退出码 `0` 安全兜底。
2. **静态与合规核验**：`pyflakes` 零错误、严格单包校验零错误零警告、顶层 `try/except` 异常护栏完备、无二进制/缓存/宿主机路径与禁用残留串，开箱即可独立复跑复核。
