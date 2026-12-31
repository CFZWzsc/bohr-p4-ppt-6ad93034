# OOXML 几何回读、视觉密度、三通道对比度与契约同步规范

## 1. `<a:xfrm>` 三层继承链与媒体完整性回读

运行 `python3 -B /skills/weekly-skill/scripts/deck_edit_cli.py finalize --autofix` 时，`ooxml_inspector.py` 独立重新打开落盘后的 `deck.pptx` ZIP 归档，按 `slideN.xml -> slideLayoutM.xml -> slideMasterK.xml` 顺序解析每一个 `<p:sp>`、`<p:graphicFrame>` 与 `<p:pic>` 的真实 EMU 坐标盒 `(x, y, cx, cy)`，核查全部 `<a:blip r:embed>` 媒体引用及关联 `ppt/charts/chartN.xml` 图表部件。

## 2. 确定性检测与自动修复矩阵

| 检验项 | 合格阈值 | `--autofix` 确定性处置 |
|---|---|---|
| 空白页 (`blank_slides`) | `== 0` | 校验每页均含正文、表格、图表或嵌入图像 |
| 裸正文文本框 (`bare_txbox`) | `== 0` | 清除 `txBox="1"` 并补齐 `<p:ph type="body"/>` 占位符绑定 |
| 宽屏属性冲突 (`screen4x3_conflict`) | `== 0` | 16:9 画布若残留 `type="screen4x3"` 则从 `presentation.xml` 剥离 |
| 画布与页脚越界 (`canvas_oob` / `footer_oob`) | `== 0` | 将越界元素与页脚安全钳制到安全边距内 |
| 二维 AABB 重叠 (`aabb_overlaps`) | `== 0` | 迭代沿最小穿透轴施加排斥位移与高度自适应，保障两两零交叠 |
| 折行溢出与字号下限 (`text_overflows` / `font_floor`) | 字号 `>= 13 pt` | 低于 `13 pt` 自动拉升至 `1300`；超出盒高时阶梯降字号并安全扩高 |
| 视觉密度与留白 (`visual_density_ok`) | 每页要点 `<= 5`（推荐 `<= 4`）、占比 `<= 0.72`、零截断 | 60×34 网格并集计算渲染面积占比，超限时对称均衡拆页（绝不产 1 要点孤儿页）或降字号留白 |
| 全链路 WCAG 2.1 对比度 (`wcag_violations` / `min_wcag_contrast_ratio`) | 正文、`<a:tbl>` 表头/单元格、`chartN.xml` 标签均 `>= 4.5:1`（大号粗体 `>= 3.0:1`） | 解析 `theme1.xml`、`clrMap`、`<a:tbl>` 与 `chartN.xml`，修复低对比显式色值并报告最小对比度 |
| 嵌入媒体与未改页零漂移 (`missing_media` / `untouched_drift`) | `== 0` | 核验全部 `<a:blip>` 存在且 `keep` 锁定页与基线逐字节一致 |
| 讲稿去重、完整性与隔离 (`dup_notes` / `notes_body_copy`) | `== 0` | 拦截空/重复/半句截断/照搬正文备注，重建页级专属过渡与 Q&A 口播 |

## 3. 真实图表预览、逐单元格核验、比特级哈希同步与契约封装

- **多级渲染与人工确认标记**：优先调用 `soffice --headless --convert-to pdf` + `PyMuPDF`/`pdftoppm` 导出 `deck.pdf` 与 150 DPI `previews/slide_NN.png`；无 LibreOffice 时自动回退至直读 `ppt/charts/chartN.xml` 真实数据与 CJK 安全字体的 Pillow 渲染器或纯标准库 PNG/PDF 渲染器，在 `pdf_export.status` 如实记录 `exported` / `fallback_pillow_pdf` / `fallback_stdlib_pdf`（同时保持 `office_renderer_available=false`）并固定输出 `manual_confirmation.status = "pending_human_review"`。
- **后置哈希全同步与报告全量重建**：`--autofix` 写盘冻结后重算最终 `deck.pptx` 64 位 SHA-256 及逐页规范化 `after_xml_sha256`，联动刷新差分日志、导出核验、全量重建单一哈希的 `evidence-and-diff-report.md`（附 **`table_id + row + column + value`** 对齐表与 `Before -> After` 变更对比表）及终态 `result.json`。
- **引文回正、逐单元格校验与数值守恒**：核对 `/app/work/p6ad_evidence_index.txt` 逐字引文（含起始稿 `D01` 与原始逗号分隔 CSV 行），依据 `/app/work/p6ad_master_spec.json` 校验 `table_id+row+column+value` 对齐率，并采用严格词边界最长优先正则校验数值与物理单位守恒率及核心指标召回率。
- **动态双契约绑定与三态无崩溃退出**：路径对象型契约将 `compliance_checks` 置于前 4,000 B 且严控 `< 7,400 B`；扁平描述型契约将全部契约核心键前置落于前 `7,400` 字符内并紧凑控制在 `<= 12.8 KB`；顶层 `try/except` 保障缺失/空/损坏输入及超长单行文本均以退出码 `0` 诚实落盘合法 JSON，零宿主机路径与禁止残留串泄漏。
