# OOXML 几何回读、二维碰撞求解、对比度与契约压缩规范

## 1. `<a:xfrm>` 三层继承链回读

运行 `scripts/deck_edit_cli.py verify --autofix` 时，`ooxml_inspector.py` 独立重新打开落盘后的 `deck.pptx` ZIP 包，按 `slideN.xml -> slideLayoutM.xml -> slideMasterK.xml` 顺序解析每一个 `<p:sp>`、`<p:graphicFrame>` 与 `<p:pic>` 的真实 EMU 坐标盒 `(x, y, cx, cy)`，避免因占位符省略局部 `<a:xfrm>` 而漏检越界或重叠。

## 2. 确定性检测与自动修复矩阵

| 检验项 | 合格阈值 | `--autofix` 确定性处置 |
|---|---|---|
| 空白页 (`blank_slides`) | `== 0` | 校验每页均含正文、表格、图表或嵌入图像 |
| 裸正文文本框 (`bare_txbox`) | `== 0` | 清除 `txBox="1"` 并补齐 `<p:ph type="body"/>` 占位符绑定 |
| 宽屏属性冲突 (`screen4x3_conflict`) | `== 0` | 16:9 画布若残留 `type="screen4x3"` 则从 `presentation.xml` 剥离 |
| 画布与页脚越界 (`canvas_oob` / `footer_oob`) | `== 0` | 将越界元素与页脚安全钳制到 `[margin, sld_cx-margin] x [margin, sld_cy-margin]` |
| 二维 AABB 重叠 (`aabb_overlaps`) | `== 0` | 迭代沿最小穿透轴施加排斥位移与高度自适应，保障两两零交叠 |
| 折行溢出与字号下限 | 字号 `>= 13 pt` | 低于 `13 pt` 自动拉升至 `1300`；超出盒高时按阶梯降字号 |
| WCAG 2.1 对比度 (`wcag_violations`) | 正文 `>= 4.5:1`，大号粗体 `>= 3.0:1` | 解析 `theme1.xml` 与 `clrMap` 计算相对亮度，修复低对比显式色值 |
| 讲稿去重与隔离 (`dup_notes`) | `== 0` | 拦截空备注、重复备注及高度复读正文备注，重建页级专属过渡与 Q&A 口播 |
| 未改页零漂移 (`untouched_drift`) | `== 0` | 与 `baseline_snapshot.json` 逐页比对，确认 `keep` 页标题、正文与母版零变化 |

## 3. 渲染预览、引文核查与 `result.json` 压缩契约

- **多级渲染预览**：优先调用 `soffice --headless --convert-to pdf` + `PyMuPDF`/`pdftoppm` 导出 `deck.pdf` 与 `previews/slide_NN.png`；无 LibreOffice 时自动回退 Pillow XML 渲染器或纯标准库 PNG/PDF 渲染器，并如实上报 `office_renderer_available` 与 `renderer_backend`。
- **引文与数值守恒**：核对 `evidence-map.json` 每条 `quote` 是否逐字命中 `/app/work/evidence_ledger.txt`（轻微空白或拼写漂移自动按定位回正），并统计幻灯片数值与 CSV 单元格的原文守恒率。
- **动态双契约绑定与结构化压缩**：同时兼容路径对象型（`{"type": "path"}`）与扁平中文描述型 `output_contract`；通过四级结构化字段瘦身将 `result.json` 稳定控制在 `<= 18,000 B`（严禁裸字节截断破坏 JSON 合法性），并自动清除任何宿主机路径。
- **三态无崩溃退出**：面对缺失输入目录、空 `{}` 契约或损坏 JSON/PDF，统一落盘诚实 `insufficient_input` / `input_error` 状态并以退出码 `0` 结束。
