---
name: slide-atelier-workbench
description: 面向科研论文、实验数据表与既有演示初稿的学术幻灯片成稿及多轮原位修订工具集（SlideAtelier）：提供原生 <p:ph> 模板继承、双通道原生可编辑图表与精确数值表、单轴同量纲守卫、视觉密度与全链路 WCAG 对比度硬闸门、口播讲稿物理分离、自动修复后 64 位 SHA-256 版本差分同步，以及严格契约对齐的紧凑 result.json。
---

# SlideAtelier：学术幻灯片成稿与多轮精准修订操作手册

本工具集将科研论文（PDF/Markdown/LaTeX/TXT）、定量实验表（CSV/TSV/JSON）、显微与装置原图、模板母版（`.pptx`/`.potx`）以及既有演示初稿，转化为**叙事逻辑贯通、视觉密度克制、母版槽位真继承、数值零失真、版本可回退且全链路自校验**的可编辑学术汇报交付件。

> **运行时铁律（防空转红线）**：全部规划字段、兼容别名与执行约束均已完整内嵌于本文及回合 1 生成的 `/app/work/work_brief.md` 中。运行阶段**严禁**执行 `ls`/`cat`/`find`/`grep`/`env`/`python3 -c`，**严禁**查阅 `references/`、`examples/`、`scripts/*.py` 或 `baseline_snapshot.json`，**严禁**滞留在阶段一 `intake_ready` 中间态！

---

## 一、双模式边界与学术叙事准则

| 模式 | 触发场景 | 核心约束 |
|---|---|---|
| **新建成稿 (`fresh_generation`)** | 仅含论文/数据表/模板，或需迁移至全新母版（`keep_starting_master: false`） | 提炼“研究缺口 → 机理架构 → 定量实测 → 消融权衡 → 工况局限 → 核心结论”完整叙事弧；逐页赋予唯一 `role`，通读所有主张式完整标题即可贯通全稿论证（Assertion-Evidence 骨架自检）。 |
| **既有初稿精准修订 (`iterative_edit` / 别名 `localized_edit`)** | 输入包含起始 `.pptx` 且需增删、重排、压缩、扩写、换受众或换语言 | `keep` 页严格零改动（保留原 `<p:sldId>`、XML 与母版，确保 64 位 `before_xml_sha256 == after_xml_sha256`）；`edit` 页仅原位刷新 `<p:ph>` 槽位；`delete` 原始页号记入 `deleted_slides`；`insert` 沿原母版插页并写出可回退差分日志。 |

- **事实不可自由改写**：换受众（导师/评审/同行）、压页或中英切换只改表述层，**原文术语、化学式、数值精度、物理单位、图号与引文编号严禁按印象四舍五入或篡改**。

---

## 二、四回合低空转收敛工作流

命令行**全程仅需执行**回合 1 `intake` 与回合 4 `finalize --autofix` 两条命令，目标在 **4–5 轮内**一次收敛且杜绝“先写报告页数、后分页导致页数自相矛盾”的回归。

### 回合 1 · 全量材料体检与初稿快照（`intake`）
```bash
python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py intake --input /input --work /app/work --out /app/output
```
自动解析 `case.json`（兼容 `case_id`/`id`）、`task.md`（兼容 `prompt.md`/`edit_instructions.md`）、PDF 四级提取（含嵌入式高清图提取至 `/app/work/extracted_figs` 与加密/扫描件识别）、LaTeX 宏剥离、CSV/TSV 未舍入数据表（含误差棒列探测）、模板母版及起始稿未截断逐页全文/讲稿，并探测容器已安装字体与模板字体缺口。同步产出：
- `/app/work/work_brief.md`（自包含简报：内嵌 `output_contract` 原文、CSV 全表、起始稿全量逐页快照、版式槽位及字体提示）；
- `/app/work/evidence_ledger.txt`（带 `[S1:L001]` / `[T1:R001]` / `[D01:L001]` 编号的逐字溯源账本）；
- 保底 `/app/output/result.json`。若 PDF 为无文本层扫描件，先用平台 OCR 工具落盘 `/app/work/material_text.txt` 后重跑本步。

### 回合 2 · 单回合精读简报与原文账本
在**同一回合**内并行 `read_file` 查阅 `/app/work/work_brief.md`、`/app/work/evidence_ledger.txt` 与 `/input/case.json`（若简报未展示全部任务指令则同步读取 `/input/task.md`）。读完后**立即**进入回合 3，绝不再开探查命令。

### 回合 3 · 单文件写出 `/app/work/slide_plan.json`（兼容 `edit_plan.json`）
调用 `write_file` 写出结构清晰、逐字溯源的规划蓝图（**全部页面——包括 `conclusion` 结论页与 `recap` 总结页——均严格控制 `<= 4` 条精炼要点且单页加权词数 `<= 95`**，避免触发非预期分页与 `A10_BULLET_DENSITY` 违例；总页数严守任务预算）：
```json
{
  "mode": "fresh_generation|iterative_edit",
  "language": "zh-CN|en-US",
  "audience": "目标听众（如：评审专家组 / 导师组会 / 国际同行）",
  "summary": "一句话凝练整份汇报的核心论证主线",
  "keep_starting_master": true,
  "slides": [
    {
      "slide_number": 1,
      "role": "title_hook|problem_gap|method_arch|quantitative_results|ablation_tradeoffs|limitations_scope|conclusion_takeaways",
      "kind": "overview|content|recap|reading_guide",
      "action": "generate|keep|edit|insert",
      "source_slide_number": null,
      "title": "完整主张句标题（严禁使用“结果”“方法”等空泛标签或半词截断）",
      "subtitle": "封面副标题或报告人/受众元信息（非封面可留空）",
      "bullets": ["<=4 条凝练要点；精确保留原始小数位、单位与符号"],
      "visual_mode": "text_only|redraw_from_data|cite_original",
      "exhibit_kind": "narrative_synthesis|data_table|experimental_result|schematic_diagram",
      "exhibit_ref": "真实表/图来源（如 benchmark.csv (Native Table & Chart)；严禁杜撰原文未出现的 Fig. 1）",
      "table_source": "输入 CSV/TSV 相对路径",
      "table_spec": {"headers": ["样品", "主指标(单位)"], "rows": [["Ours", "95.4%"]], "caption": "Source: metrics.csv"},
      "chart_spec": {"chart_type": "bar|line", "title": "单轴同量纲对比图", "source_ref": "metrics.csv", "categories": ["Ours", "Base"], "series": [{"name": "主指标(%)", "values": [95.4, 81.7]}]},
      "image_path": "无底表原图或 extracted_figs 中图件路径",
      "speaker_notes": "页间承接、口头解读与答辩追问佐证（自然口语表达，严禁照抄正文要点）",
      "provenance": [{"source_id": "S1", "locator": "S1:L001", "quote": "直接原样复制自 evidence_ledger.txt 的逐字片段"}],
      "edit_rationale": "增删、重排、受众适配或保留理由"
    }
  ],
  "deleted_slides": [],
  "edits": [
    {"edit_id": "E001", "operation": "compress|expand|retarget_audience|translate|reorder_pages|insert_page|delete_page|set_text|swap_figure|set_notes|apply_template|set_geometry|set_style|rollback", "instruction": "对应任务指令", "target": "deck / slide 2", "before": "修改前摘要", "after": "修改后摘要", "reason": "修改依据", "status": "applied"}
  ],
  "uncertainties": []
}
```

#### 兼容规划字段别名表（引擎自动归一化）
| 规范键 | 等价兼容别名 | 说明 |
|---|---|---|
| `slide_plan.json` | `edit_plan.json` | 均自动在 `/app/work/` 下识别 |
| `mode: "iterative_edit"` | `"localized_edit"` / `"inplace_edit"` | 触发起始稿原位槽位编辑 |
| `source_slide_number` | `source_slide_no` | 指向起始 `.pptx` 1-based 原始页码 |
| `title` | `action_title` / `headline` | 完整主张式标题 |
| `bullets` | `points` | 每页正文要点数组 |
| `visual_mode` | `figure_mode` | `redraw_from_data` / `cite_original` / `text_only` |
| `chart_spec.chart_type` | `chart_spec.type` | `bar`（簇状柱形）或 `line`（带标记折线） |
| `provenance[].locator` | `paragraph_id` / `chunk_id` | 关联 `evidence_ledger.txt` 行号（含起始稿 `D01:L001`） |
| `speaker_notes` / `edit_rationale` | `notes` / `rationale` | 独立口播讲稿与修改缘由 |

### 回合 4 · 先行一步成稿、视觉密度修复并自动生成对齐报告（`finalize --autofix`）
```bash
python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py finalize --input /input --work /app/work --out /app/output --autofix
```
**务必先执行 `finalize --autofix` 再决定是否补充说明**，严禁在执行 `finalize` 之前手写硬编码页数（如“生成 6 页”）的报告！本命令单步完成：`BlueprintNormalizer` 归一化与对称均衡分页（绝不产生 1 要点孤儿续页）→ 原生 `<p:ph>` 成稿/原位编辑 → 独立 ZIP 回读（`slide → layout → master`）与确定性修复 → PDF/PNG 渲染预览 → 引文回正与数值守恒审计 → `--autofix` 后重算 64 位 SHA-256 跨文件同步 → 自动基于**终版实测页数与真实哈希**生成或对齐 `/app/output/evidence-and-diff-report.md`（若此前已有手写报告且页数/哈希偏差，自动前置 `Final Verified Slide Count & Slide Map` 对齐横幅）→ 紧凑 `result.json` 落盘。
- **硬停止准则**：当 STDOUT 返回 `"ok":true` 且 `"stop_recommended":true` 时，**立即停止一切后续工具调用**，直接用简洁中文汇报交付结果（若任务确需补充专题解读至 `evidence-and-diff-report.md`，仅可基于本步 STDOUT 返回的真实 `slides` 与审计 JSON 补充，严禁引入页数矛盾）。

---

## 三、视觉密度、对比度、图表与讲稿硬闸门

1. **真占位符与零硬截断**：标题与正文严格绑定版式 `<p:ph>` 占位符（`bare_txbox == 0`），内容页严禁误套封面 `Title Slide` 版式；16:9 画布自动剥离冲突 `screen4x3` 属性；绝不按固定字数截断句子，而是沿 `26→22→18→16→14→13 pt` 阶梯适配，超载时执行**对称均衡分页**（每续页均保持 `2–5` 条要点且自然承接父页讲稿，杜绝 1 要点孤儿续页）并守住 `>= 13 pt` 下限。
2. **视觉密度与可读性闸门**：独立 ZIP 回读逐页核验**全稿每页（含结论/总结页）要点数 `<= 5`（推荐规划 `<= 4` 条、`<= 95` 加权词）**、**有效元素网格面积占比 `<= 0.72`**（杜绝文字墙拥挤）、主张式完整标题质量与**零半词/省略号截断**（`truncation_violations == 0`）。
3. **正文 + 表格 + 图表全链路 WCAG 2.1 对比度闸门**：自动解析 `theme1.xml` 与 `clrMap`，对正文形状、`<a:tbl>` 表头与单元格、以及 `ppt/charts/chartN.xml` 图表标题/坐标轴/数据标签统一校验并修复至 `>= 4.5:1`（大号粗体 `>= 3.0:1`），`compliance_checks` 直接输出 `visual_density_ok`、`max_slide_area_occupancy` 与 `min_wcag_contrast_ratio`。
4. **双通道原生图表与 `ChartUnitGuard` 单轴同量纲铁律**：
   - 输入含 CSV/TSV 时，推荐同时配置原生 `<c:chart>`（主指标趋势对比）与原生 `<a:tbl>`（全量未舍入数值）；
   - **双异量纲主指标分双图规则**：当输入 CSV 同时包含 2 个不同物理单位的核心指标（如产率 `umol g^-1 h^-1` 与选择性 `%`，或功耗 `mW` 与延迟 `ms`）且页数预算允许（`>= 6` 页）时，应规划 **2 页独立定量结果页**，每页各自绘制 1 幅单轴同量纲原生 `<c:chart>`（并配对全量未舍入原生 `<a:tbl>`）；
   - 单轴 `<c:chart>` 自动解析单位与量级比，**严禁混画异单位或量级差 `> 10x` 的列**（辅量纲列安全保留于配对原生表格并记录 `chart_unit_homogeneity_policy`）；
   - 无底表位图/显微图强制 `cite_original` 锁纵横比原样嵌入；无图 `text_only` 页 `exhibit_kind` 统一规范为 `narrative_synthesis`；缺误差棒列须诚实披露，严禁凭空造数据。
5. **讲稿物理隔离与作者表达保护**：讲稿仅写入 `notesSlide` 与 `speaker-notes.md`，承担过渡引导与 Q&A 佐证；采用对称词元 Jaccard 与逐条复制率双阈值精准拦截照搬正文，同时保护自然流畅的原创口播讲稿不被机械改写。

---

## 四、动态契约适配、哈希同步与异常降级

| 输出契约类型 | 规范产物命名（单一路径，零重复别名） | `result.json` 体积与状态规则 |
|---|---|---|
| **路径对象型 (`path_object`)** | 依契约键自动定名：`version-diff.json` / `edit-log.json`、`evidence-links.json` / `slide-evidence-map.json`、`export-verification.json` / `slide-export-checks.json` | 路径键输出 `{"type":"path","value":"..."}`、`status="answered"`、`compliance_checks` 置于前 4,000 B，总字节严格 `< 7,400 B` |
| **扁平描述型 / 信封型 (`flat_descriptor`)** | 默认产出 `deck.pptx`、`deck.pdf`、`previews/slide_NN.png`、`speaker-notes.md`、`deck_diff.json`、`evidence-map.json`、`deck_audit.json`、`evidence-and-diff-report.md` | 顶层铺平契约全部键与去重精炼的模板/版本/数值守恒审计，紧凑控制在 `10–14 KB`（绝不超限），零宿主机路径泄漏 |

- **比特级哈希同步与人工复核标记**：`--autofix` 写盘冻结后自动重算最终 `deck.pptx` 64 位 SHA-256 及逐页规范化 `after_xml_sha256`、重生成 `rollback_hint`/`rollback_steps`，保证所有 JSON 与报告比特级一致；审计件固定记录 `manual_confirmation.status = "pending_human_review"`。
- **诚实降级与故障恢复**：
  - 缺失输入目录、空 `{}` 或损坏 JSON/PDF/PPTX 均以退出码 `0` 落盘诚实 `insufficient_input` / `input_error` 并列出具体 `exceptions`；
  - 容器缺 LibreOffice 时自动回退 Pillow XML 渲染器或纯标准库 PNG/PDF 渲染器，并在 `pdf_export.status` 诚实记为 `unavailable_in_runtime`（同时提供本地渲染预览件）；缺第三方 Python 库时无缝回退纯标准库 PresentationML 引擎。
- **单跳参考与离线自检**：进阶规程见 `references/ITERATIVE_DECK_PROTOCOL.md` 与 `references/OOXML_GEOMETRY_AND_DIFF.md`；24 项离线对抗自检：`python3 -B scripts/deck_edit_cli.py --selftest`。
