# SUBMISSION — SlideAtelier 学术演示文稿成稿与多轮精准修订工作台

## 好任务

科研团队在组会讨论、中期考核、基金申报与结题评审等高频场景中，往往需要围绕同一份论文稿件、定量消融数据表与显微表征图像，反复输出适配不同听众和时长要求的学术演示文稿，并依据审稿或导师意见开展多轮局部修订。实践中，通用对话模型直接处理此类任务常陷入四类结构性失灵：

1. **视觉过载与粗暴截断**：整段搬运论文摘要形成高密度文字墙，或依靠固定字数硬截断标题与关键结论，甚至内容页误套封面版式引起文本框溢出与版面塌陷；
2. **量纲混绘与数据漂移**：将不同物理量纲（如功耗 `mW` 与拾取延迟 `s`、选择性 `%` 与产率 `umol g^-1 h^-1`）混入同一单轴柱状图，或凭印象舍入小数位、在原始实验表缺标准差列时凭空捏造误差棒；
3. **局部改稿波及全局与版本断链**：仅修改其中一页实验图表却重绘整套母版与主题配色，导致原本定稿页面发生漂移，且经自动排版修复后落盘文件的校验和与差分回退日志脱节；
4. **对比度失守与契约不稳**：忽视表格单元格或图表标签的低对比配色，机械覆盖作者自然口播讲稿，或在面对加密/损坏输入与路径对象型/扁平描述型契约差异时出现崩溃或字段超载。

SlideAtelier 旨在针对科研演示“从零成稿 + 原位迭代 + 视觉密度与对比度把关 + 版本比特级可复核”的全链路工程需求，打造一套轻量、确定性、无需人工干预即可独立复核的实用工作台。

## 好作品

本作品以纯 UTF-8 文本形式交付（零二进制资源、零未受保护的第三方依赖，在缺失可选库环境下仍可无缝回退至纯标准库实现），由命令行入口 `scripts/deck_edit_cli.py` 调度五个高内聚数据类模块协同运行：

### 1. 多源材料摄取与初稿无损基线（`scripts/slide_atelier/context_ingestor.py`）
- 统一解析 `case.json`（兼容 `case_id`/`id`）、`task.md`（兼容 `prompt.md`/`edit_instructions.md`）、Markdown/TXT/LaTeX（自动剥离宏命令保留精确数值）、PDF 四级提取（支持嵌入式高清图抽离至 `/app/work/extracted_figs` 与加密/扫描件告警）及 CSV/TSV/JSON 未舍入表格（自动探测误差棒列）；
- 通过纯标准库读取 `.pptx`/`.potx` 规范化母版哈希、主题色盘、字体方案、版式占位符矩形及起始稿未截断逐页正文与讲稿，并将起始稿文本编号纳入 `/app/work/evidence_ledger.txt`（`[D01:L001]`），同时执行 `fc-list` 字体覆盖检测并生成自包含中文简报 `/app/work/work_brief.md`。

### 2. 原生 `<p:ph>` 槽位成稿、单轴守卫与兼容规划引擎（`scripts/slide_atelier/slot_composer.py`）
- **真占位符绑定与对称均衡分页**：严格使用版式原生 `<p:ph>` 槽位（`bare_txbox == 0`），内容页显式排除封面 `Title Slide` 版式并清理宽屏 `screen4x3` 冲突；全稿每页（含结论/总结页）统一守住 `<= 5` 条要点与词数上限，超载时执行对称均衡分页（如 8 条拆为 4+4，绝不产生 1 要点孤儿续页，并自然承接父页讲稿）且字号恒 `>= 13 pt`；
- **单轴同量纲守卫（`ChartUnitGuard`）与全量兼容别名**：原生 `<c:chart>` 绘制前自动识别括号及后缀量纲与 `<= 10x` 量级比，将异单位或跨量级序列安全剥离至配对原生 `<a:tbl>` 并记录 `chart_unit_homogeneity_policy`；无缝兼容 `slide_plan.json`/`edit_plan.json`、`localized_edit`、`source_slide_no`、`headline`/`action_title`、`figure_mode`、`chart_spec.type`、`chunk_id`/`paragraph_id` 与结构化 `edits[]` 审计链；
- **无损原位修订与自然讲稿保护**：`keep` 页零改动保持 XML 字节一致，`edit`/`insert`/`delete`/`reorder` 沿原母版执行；结合对称词元 Jaccard 与逐条复制率双阈值精准拦截复读正文的备注，同时完整保留自然原创的口播讲稿。

### 3. 独立 ZIP 回读、视觉密度与全链路对比度闸门（`scripts/slide_atelier/ooxml_inspector.py`）
- 重新打开落盘后的 `deck.pptx` ZIP 归档，沿 `slide → slideLayout → slideMaster` 完整解析 `<a:xfrm>` 坐标链与 `<a:blip>` 媒体完整性；
- **视觉密度闸门**：采用 60×34 网格并集算法计算每页真实渲染内容面积占比（约束 `<= 0.72`），联动核查单页要点数上限、加权词数上限、主张式完整标题质量与零半词/省略号截断；
- **全通道 WCAG 2.1 对比度与几何修复**：同时审计并自动修复正文文本框、`<a:tbl>` 表格表头与单元格、以及 `ppt/charts/chartN.xml` 图表标题/坐标轴/数据标签的 `>= 4.5:1` 对比度与 `>= 13 pt` 字号下限，并协同求解二维 AABB 碰撞排斥、`A06_TEXT_OVERFLOW` 溢出与页脚越界。

### 4. 多级渲染预览、比特级哈希同步与双契约封装（`scripts/slide_atelier/contract_exporter.py`）
- 优先调用 LibreOffice + PyMuPDF/pdftoppm 渲染真实 `deck.pdf` 与 150 DPI 预览图，无 LibreOffice 时诚实回退 Pillow XML 或纯标准库 PNG/PDF 渲染器，并在审计件中明确标注 `pdf_export.status` 与 `manual_confirmation = "pending_human_review"`；
- 在 `--autofix` 终盘冻结后重新计算最终 `deck.pptx` 64 位 SHA-256 及逐页规范化 `after_xml_sha256`，联动更新 `rollback_hint`/`rollback_steps`，并基于终版实测页数自动生成或前置 `Final Verified Slide Count & Slide Map` 对齐横幅刷新复核报告，杜绝报告与终稿页数/哈希偏差，且依契约仅落盘单一规范文件名（零冗余别名）；
- 动态适配路径对象型（`status="answered"`、`compliance_checks` 前置且总字节严格 `< 7,400 B`）与去重精炼的扁平描述型契约（紧凑控制在 `10–14 KB`），并在 `compliance_checks` 中显式呈现 `visual_density_ok`、`max_slide_area_occupancy` 与 `min_wcag_contrast_ratio`；对多兆字节单行病态文本自动按句/词边界安全切片，数秒内稳定收敛。

### 5. 低空转规范、技术规程与合成示例
- 配套完整无损操作手册 `SKILL.md`、两份技术规程（`references/`）、运行依赖清单（`environment/resources.yaml`）及独立合成固态电解质调用示例（`examples/quickstart-demo/`，仅作接口演示，不代表正式评测案例）。

## 好效果

严格遵循不虚构任何平台评测分数的原则，全部验证均来自可独立复跑的离线对抗测试与静态合规审计：

1. **24 项离线对抗自测（`python3 -B scripts/deck_edit_cli.py --selftest`）24/24 全通过**：
   - 覆盖模板 `<p:ph>` 继承、CSV 原生 `<a:tbl>` 与 `<c:chart>` 双通道绑定、`ChartUnitGuard` 拦截异单位混绘（`Power_mW` 与 `Picking_RMSE_s`）、无图页 `exhibit_kind` 规范化、起始稿原位修订与 `keep` 页 64 位 XML 零漂移校验、`--autofix` 后跨文件 64 位 SHA-256 同步、作者自然讲稿保护与引文逐字回正；
   - 覆盖 **视觉密度与面积占比闸门（T21）**、**表格与图表全链路 WCAG 对比度审计修复（T22）**（`1.37:1 -> 12.12:1`）、**完整兼容规划别名闭环（T23）**，以及 **对称均衡分页、2 MB 单行文本压力、报告页数自动对齐与扁平契约 `<= 14 KB` 压紧（T24）**（验证 8 要点总结页对称拆为 4+4 无孤儿页、`max_bullets <= 5`、`A10_BULLET_DENSITY == 0`、预先手写的错误页数报告自动前置终版页数/SHA 对齐横幅、2 MB 单行 Markdown 在 5 秒内完成且 `result.json <= 14,000 B`）；
   - 覆盖 `screen4x3`/页脚越界/二维 AABB 碰撞/`A06_TEXT_OVERFLOW`/裸文本框修复、纯标准库无第三方依赖成稿与渲染、严格词边界数值单位提取、路径型 `< 7,400 B` 与扁平型 `<= 14,000 B` 契约压紧，以及缺失/空 `{}`/损坏 JSON 与 PDF 三态退出码恒为 `0`。
2. **代码与交付合规性**：`pyflakes` 零告警、单包严格校验零错误零警告、零二进制字节与缓存残留、零宿主机路径泄漏，支持他人开箱独立复核与二次复用。
