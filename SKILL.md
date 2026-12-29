---
name: slide-atelier-workbench
description: 科研幻灯片从零成稿与多轮精准修订工具集（SlideAtelier）：支持解析论文正文、CSV 消融数据表、模板母版与既有初稿全量快照，基于原生 <p:ph> 占位符绑定、双通道原生可编辑图表与精确数值表、零截断字号阶梯/续页拆分、独立 OOXML 碰撞与溢出修复，交付可编辑演示稿、渲染预览、逐页版本差分及严格对齐 output_contract 的紧凑 result.json（<= 18 KB）。
---

# SlideAtelier：科研幻灯片成稿与多轮精准修订手册

## 核心边界与质量铁律

- **双模式分工**：
  - **新建成稿（`fresh_generation`）**：从论文与数据表提炼“问题缺口 → 机理方法 → 定量实测 → 消融权衡 → 边界局限 → 结论”叙事弧，逐页赋予唯一 `role`，每页正文字数克制（严格 `<= 4` 条凝练要点，0 溢出），按页序通读标题即可串联全文。
  - **既有初稿精准修订（`iterative_edit`）**：输入包含起始 `.pptx` 且需增删、重排、压缩、扩写、换受众或换语言时，`keep` 页严格零改动（保留原 XML 与母版），仅在 `edit` 页原位更新 `<p:ph>` 槽位，被删原始页号写入 `deleted_slides`，自动输出含 64 位 SHA-256 链与回退指令的 `deck_diff.json`（及契约要求的 `version-diff.json`）。
- **真占位符与零截断**：正文与标题必须绑定版式 `<p:ph>` 占位符（`bare_txbox == 0`，内容页严禁选用封面 `Title Slide` 版式），继承主题 `<a:lstStyle>` 与 `<a:schemeClr>`；禁止固定字数硬截断，内容超限时沿 `26→22→18→16→14→13 pt` 阶梯适配或自动拆出续页（字号恒 `>= 13 pt`）。
- **双通道原生图表+单轴同量纲铁律**：凡输入含定量 CSV/TSV 数据表，成稿须**同时包含**原生可编辑 `<c:chart>`（通过 `chart_spec` 比较主指标）与全量未舍入原生 `<a:tbl>`（通过 `table_source`/`table_spec` 原样保留小数位与单位）；**单轴 `<c:chart>` 严禁混画异单位（如 `mW` 与 `s`、`%` 与 `umol`）或量级差 `> 10x` 的序列**（辅量纲列仅保留在配对原生表格中，系统自动记录 `chart_unit_homogeneity_policy`）；原文未定义 `Fig. 1` 时严禁在 `exhibit_ref` 凭空杜撰 `Fig. 1`（应填真实文件名 + `(Native Table & Chart)`）；无图 `text_only` 页 `exhibit_kind` 必须为 `narrative_synthesis`；缺误差棒列须诚实披露；无底表位图强制 `cite_original` 锁比例嵌入。
- **独立口播讲稿与紧凑契约**：讲稿仅写入 `notesSlide` 与 `speaker-notes.md`，承担页间承接、重点提示与答辩追问佐证，杜绝复读正文或跨页套话；`result.json` 必须顶层铺平 `case_id`、`output_contract` 全部键及丰富审计溯源（`template_application`、`render_and_version_log`、`exact_numbers_preserved`），总字节 `<= 18,000 B` 且零宿主机路径。

## 五回合防空转收敛流程

> **强纪律红线**：命令行**仅允许执行**回合 1 `intake` 与回合 5 `finalize --autofix` 两条命令；**严禁**执行 `ls`/`cat`/`find`/`env`/`python3 -c`，**严禁**通过命令行翻阅 `baseline_snapshot.json` 或 `scripts/*.py`（起始稿全部未截断内容、CSV 全表、契约原文与规划字段已完整内嵌在 `work_brief.md` 中！）。

### 回合 1 · 全量材料体检与初稿快照（`intake`）
```bash
python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py intake --input /input --work /app/work --out /app/output
```
提取论文（PDF/Markdown/LaTeX/TXT）、CSV/TSV 表格、图像像素、模板母版及起始稿未截断逐页全文/讲稿，生成自包含 `/app/work/work_brief.md`、编号原文账本 `/app/work/evidence_ledger.txt` 与保底 `/app/output/result.json`。若扫描 PDF 缺文本层，先用平台 OCR 工具落盘 `/app/work/material_text.txt` 再重跑本步。

### 回合 2 · 单回合精读简报与原文账本
单回合同时 `read_file` 读 `/app/work/work_brief.md`、`/app/work/evidence_ledger.txt` 与 `/input/case.json`（若未完整呈现 `/input/task.md` 则同步读取）。读毕**立即**进入回合 3，切勿再开探查命令。

### 回合 3 · 单文件写出 `/app/work/slide_plan.json`
`write_file` 写出紧凑蓝图 `/app/work/slide_plan.json`（每页 `<= 4` 条精炼要点；含 CSV 时同时安排 `chart_spec` 原生图与 `table_source`/`table_spec` 精确表；修订模式明确标定 `action` 与 `source_slide_number`）：
```json
{
  "mode": "fresh_generation|iterative_edit", "language": "zh-CN|en-US", "audience": "目标受众", "summary": "整稿核心主线",
  "slides": [
    {
      "slide_number": 1, "role": "唯一角色标识", "action": "keep|edit|insert|generate", "source_slide_number": null,
      "title": "完整主张型标题", "subtitle": "", "bullets": ["<=4条精炼要点（精确数值与单位原样守恒）"],
      "visual_mode": "text_only|redraw_from_data|cite_original", "exhibit_kind": "narrative_synthesis|data_table|experimental_result|schematic_diagram",
      "exhibit_ref": "表/图编号", "table_source": "CSV路径",
      "table_spec": {"headers": ["列1"], "rows": [["原值"]], "caption": "Source: file.csv"},
      "chart_spec": {"chart_type": "bar|line", "title": "对比图标题", "source_ref": "CSV路径"},
      "image_path": "原图路径", "speaker_notes": "本页专属过渡与答辩佐证（禁止复读正文）",
      "provenance": [{"source_id": "S1", "locator": "S1:L001", "quote": "账本逐字原句"}], "edit_rationale": "增改或保留理由"
    }
  ],
  "deleted_slides": [], "uncertainties": []
}
```

### 回合 4 · 单文件写出 `/app/output/evidence-and-diff-report.md`
`write_file` 写出 `/app/output/evidence-and-diff-report.md`（若契约指定其他报告名同步命名），涵盖主线逻辑、逐页引文与四类图表对照、CSV 数值守恒与误差棒缺失诚实披露、迭代变更/64 位 SHA-256 回退说明及模板继承核查。

### 回合 5 · 一步成稿、碰撞溢出修复与契约终审（`finalize --autofix`）
```bash
python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py finalize --input /input --work /app/work --out /app/output --autofix
```
单条命令完成 `<p:ph>` 成稿/原位修订、原生 `<c:chart>`+`<a:tbl>` 绑定、ZIP 回读级二维 AABB 排斥与文本溢出修复、`screen4x3`/页脚越界/WCAG 对比度/讲稿去重修复、PDF+PNG 渲染预览、引文回正、`version-diff.json` 镜像与 `<= 18 KB` 的全契约 `result.json` 落盘。
- **硬停止准则**：当 stdout 返回 `"ok":true` 且 `"stop_recommended":true` 时，**立刻停止任何后续工具调用**，直接输出简洁中文交付总结。

## 异常降级与单跳参考

- 缺失/空/损坏输入（含损坏 PDF/PPTX/JSON）均诚实记录至 `exceptions`/`uncertainties` 并以退出码 `0` 结束；缺 LibreOffice 时诚实记录本地渲染后端并生成有效 PDF/PNG 预览。
- 详细规范：`references/ITERATIVE_DECK_PROTOCOL.md`、`references/OOXML_GEOMETRY_AND_DIFF.md`；20 项离线自检：`python3 -B scripts/deck_edit_cli.py --selftest`。
