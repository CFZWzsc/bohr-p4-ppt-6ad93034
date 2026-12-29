# SUBMISSION — SlideAtelier：科研幻灯片从零成稿与多轮精准修订工具集

## 好任务

科研团队在组会讨论、中期考核、基金答辩与同行学术报告中，需要反复将同一批论文稿件、实验消融表与原位表征图转化为逻辑紧凑、数据精准且贴合既定母版的演示文稿，并围绕导师或评审意见开展多轮局部修订。实际使用通用模型直接制作幻灯片时，常见失误集中在五个环节：
1. **整段搬运与硬截断**：把论文段落直接灌进文本框，或为防溢出粗暴按字数截断标题与要点，导致科学论证支离破碎；
2. **数据失真与图表越界**：手工抄写 CSV 实验表格时错改小数位与单位，或对无法提取底数的显微位图强行重绘失真曲线；
3. **母版覆盖与局部误伤**：用空白页叠加裸文本框破坏机构配色与页脚体系，修改单页内容时把未改动页面及母版一并改乱，多轮迭代后缺乏逐页比对和可回退凭证；
4. **版面重叠与讲稿空洞**：忽略占位符三层继承坐标导致文字越界、元素重叠、页脚掉出画布或字色对比度不足，同时把页内要点直接复制到备注充数；
5. **契约错位与环境脆弱**：输出 JSON 体积膨胀失控、漏绑顶层契约键，或在缺少可选第三方依赖时直接报错退出。

SlideAtelier 针对上述全链路痛点，打造离线可复跑、双模式统一、严格可审计的科研幻灯片工作台。

## 好作品

本工具集完全由 16 个纯 UTF-8 文本文件组成（零二进制附件、所有可选第三方库均通过 `try/except ImportError` 安全隔离并具备纯标准库回退），采用五模块面向对象与数据类架构：

1. **材料体检与初稿基线快照（`scripts/slide_atelier/context_ingestor.py`）**：
   - 自动解析 `/input` 下的 Markdown/TXT/LaTeX/PDF（`PyMuPDF → pypdf → pdftotext → /app/work/material_text.txt` 四级回退，识别加密与扫描件）、CSV/TSV/JSON 定量表（原样保留全部未舍入字符串）、位图尺寸及 `.pptx`/`.potx` 模板与起始稿；
   - 以纯标准库 `zipfile + xml.etree.ElementTree` 提取母版 SHA-256、主题 `clrScheme`/`fontScheme`、版式 `<p:ph>` 坐标和起始稿逐页快照（`baseline_snapshot.json`），一次性生成中文简报 `work_brief.md` 与编号原文账本 `evidence_ledger.txt`。
2. **真 `<p:ph>` 占位符构建与精准局部修订引擎（`scripts/slide_atelier/slot_composer.py`）**：
   - 严格绑定版式原生 `<p:ph>` 占位符（`bare_txbox == 0`），自动清理 16:9 画布残留的 `screen4x3` 冲突，保留主题字号层级与配色继承；
   - 基于中英文视觉字宽模型实现 `26→22→18→16→14→13 pt` 阶梯适配与超载要点自动续页拆分，杜绝固定字数硬截断；
   - 支持 CSV/TSV 数据直绑原生 OOXML `<a:tbl>` 与 `<c:chart>`（高对比度表头、精确原值、表底来源行）、原图锁比例 `cite_original` 嵌入，以及起始稿原位修订（`keep` 页零触碰、`edit` 页原位替换、`delete`/`insert`/`reorder` 全支持并输出可回退 `deck_diff.json`）；缺少 `python-pptx` 时无缝切换纯标准库 PresentationML 引擎。
3. **独立 ZIP 回读、二维 AABB 排斥求解与对比度修复器（`scripts/slide_atelier/ooxml_inspector.py`）**：
   - 独立重读落盘后的 `deck.pptx`，沿 `slide → layout → master` 完整解析 `<a:xfrm>` 矩形；
   - 自动检验并确定性修复空白页、裸文本框、页脚与画布越界、二维 AABB 元素碰撞、字号低于 `13 pt`、WCAG 2.1 对比度不足、重复或抄正文的演讲备注，以及迭代编辑中未改页漂移。
4. **渲染预览、引文数值审计与紧凑契约终审器（`scripts/slide_atelier/contract_exporter.py` + `scripts/deck_edit_cli.py`）**：
   - 多级导出 `deck.pdf` 与逐页 `previews/slide_NN.png`（优先 LibreOffice+PyMuPDF/pdftoppm，本地缺失时诚实回退 Pillow XML 渲染器或纯标准库 PNG/PDF 渲染器，并执行非空白校验）；
   - 自动核对逐字引文（支持轻微漂移回正）与 CSV/正文数值守恒率，写出 `deck_audit.json` 与 `evidence-and-diff-report.md`，并动态绑定路径对象型或扁平中文描述型 `output_contract`，经四级结构化压缩输出 `<= 18,000 B`、零宿主机路径的合法 `result.json`。
5. **清晰文档与合成调用示例**：配备五回合低空转 `SKILL.md`、两份单跳技术规程（`references/`）、`environment/resources.yaml` 与完全独立的合成快速入门示例（`examples/quickstart-demo/`，仅用于接口演示，非正式评测案例）。

## 好效果

在不编造任何平台评测分数的原则下，SlideAtelier 通过离线对抗自测、三态健壮性测试与合规静态审计完成了端到端实证：

1. **20 项内置对抗自测（`python3 -B scripts/deck_edit_cli.py --selftest`）20/20 全部通过**：完整覆盖模板 `<p:ph>` 继承（内容页绝不误选封面 `Title Slide` 版式）、CSV 原生表格/单轴同量纲 `<c:chart>` 异单位自动拦截（`Power_mW` 与 `Picking_RMSE_s` 自动分离并记录 `chart_unit_homogeneity_policy`）、`text_only` 无图页 `exhibit_kind` 规范化、原图锁比例引用、起始稿多轮局部修订（`keep` 页 64 位逐页 XML SHA-256 零漂移校验 + 单一规范名零冗余 `version-diff.json` + `--autofix` 后全文件 64 位 SHA-256 与回退步骤比特级同步）、自然口播讲稿不误覆盖与零截断回退、超长标题与密集要点零截断自动拆页、`A06_TEXT_OVERFLOW` 文本溢出修复、`screen4x3` 与页脚越界修复、二维 AABB 碰撞排斥、WCAG 对比度与裸文本框/字号下限修复、讲稿去重修复、严格词边界数值+单位提取（`0.45 ms`/`1 keep`/`-20 C` 零误切）、未截断起始稿简报完整性、纯标准库端到端成稿与渲染、引文回正、35 KB 膨胀载荷结构化压紧至 `<= 18 KB` 并剥离宿主机路径、路径型契约前置 `compliance_checks` 与紧凑 `< 7,400 B` 类型化路径输出，以及缺失/空/损坏文件诚实写入 `exceptions` 且退出码恒为 `0`。
2. **三态冒烟与多场景验证稳定收敛**：在新建成稿（含复杂 CSV 消融表与双契约结构）、合成起始稿局部修订以及空输入/缺失目录场景下，均稳定返回退出码 `0`，实测 `bare_txbox == 0`、`aabb_overlaps == 0`、`blank_slides == 0`、`dup_notes == 0`、`result.json <= 18,000 B` 且零宿主机路径泄漏。
3. **代码与文档完全独立合规**：包内 16 个纯 UTF-8 文本文件，零 `__pycache__`、零二进制文件、零未保护可选导入、`pyflakes` 零警告，架构独立性与单包严格校验全项通过。
