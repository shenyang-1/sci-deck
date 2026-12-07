# sci-deck

克制、即开即用的轻量科研 `.pptx` 组装与双向维护引擎——同时服务 **16:9 汇报 PPT** 与 **Nature 系论文配图**（原生 `.pptx` 母版只读克隆、无 PowerPoint COM 写入、原生 `.svg` 嵌入、矢量 PDF / 高分 PNG 导出）。

## 文件组成

- `build_deck.py`：核心引擎，支持声明式 `deck.yaml`、自由 Python `SlideCanvas` 与双向维护命令。
- `journal_style.py`：16:9 汇报 PPT 常用 Nature/JACS 克制风默认起点（Arial、细黑轴、去网格线、低饱和 `PALETTE`，可随时局部覆写或跳过；论文配图建议直接配合作者的 `.mplstyle`）。
- `export_preview.ps1`：只读调用本机 PowerPoint 导出按真实纵横比缩放的预览 PNG 或无损矢量 PDF（不关闭已打开的 PowerPoint 窗口）。
- `demo/`：2 页最小模板样例，演示 `raw/ + data/ + figs/ + build/` 分层。

## 核心能力与使用模式

1. **声明式 `deck.yaml`（规整分栏页）**：支持 `single` / `2col` / `top-bottom` / `3col`，可配 `ratios`、`divider`、`unit`。
   ```powershell
   python sci-deck\build_deck.py sci-deck\demo\deck.yaml --figs --fresh --preview
   ```
2. **Python `SlideCanvas`（自由画布与论文配图）**：通过 `run_deck_builder(...)` 注册每页函数（可与声明式 `dict` 混用），调用 `ctx.title / label / pic / placeholder / hairline / arrow / box / note`，或直接操作原生 `ctx.slide`。
   - **默认单位 `mm`**（对齐期刊规范与 PowerPoint 标尺，也支持 `unit="pt"`；字号 `size` 与线宽 `line_width` 始终为 `pt`）。
   - **原生 `.svg` 无损嵌入与占位框**：`ctx.pic(path, l, t, w, h)` 直接支持 `.svg`（自动生成 OOXML 兼容回退 PNG 并嵌入原始 `.svg` 矢量）与位图，支持只传 `w` 或只传 `h` 自动等比；草图阶段可用 `ctx.placeholder(l, t, w, h, text)` 画虚线占位框（默认附带当前物理尺寸如 `88 × 60 mm`），与 `ctx.pic()` 均返回 `.box` / `.box_mm` / `.box_pt`，真图到位可直接原位替换。
   - **原生上下标与主题**：文本自动解析 `^{19}F R_{1\rho}`、`^{1}H`、`D_{2}O`、`p_{B}`、`\Delta{}G`、`\rightleftharpoons` 等为原生 OpenXML 上下标；内置汇报 `DEFAULT_THEME` 与纯英文论文 `FIGURE_THEME`（`Arial`、`font_zh=None` 不写东亚字体）。

## 三种清晰的协作动作

| 目的 | 参数 | 谁说了算 / 行为 |
|---|---|---|
| **按脚本构建 / 重绘指定页** | `--slides id1,id2`（或无参数全量） | **脚本说了算**：重绘指定页的 `scideck:` 托管元素；未指定页 100% 不碰，指定页你在 PPT 里额外手加的标注默认保留（`--reset-slide` 连同手加元素清空）。 |
| **原地热更新图件（保手调版面）** | `--refresh-images`（可配 `--figs` / `--slides`） | **PPT 版面说了算**：不重绘页面，文字、线条、箭头、位置与图层顺序纹丝不动，仅将关联图片原地热替换为磁盘最新 `.svg`/`.png`。 |
| **只读回读排版 / 抽回手换图** | `--export-layout [out.json]` / `--pull-images <dir>` | **只读导出**：导出当前所有元素的真实坐标、文本与 `managed` 状态（方便同步或收编回脚本），或将 PPT 内嵌入的原始 `.svg`/位图抽回本地目录。 |

- **独立命令**：可直接对任意 `.pptx` 执行只读回读或热更新：`python sci-deck\build_deck.py figure.pptx --export-layout layout.json`。
- **导出与文件锁保护**：`--preview`（真实纵横比 PNG）、`--pdf`（无损矢量 PDF）、`--dpi 600`（从矢量 PDF 按精确 DPI 栅格化 PNG）、`--fresh`（从只读母版重新克隆）、`--output <path>`（临时改输出路径）；写入统一走 `.tmp.pptx` 原子替换，遇 PowerPoint 文件占用给出明确提示。
  - 导出 `--pdf` / `--dpi` 时，会自动用 PyMuPDF 将 `.pptx` 中的原始高分位图（含 `srcRect` 裁切图）原位回填进 PDF，绕过 Windows PowerPoint 导出 PDF 的 `200 DPI` 位图降采样（保守跳过 SVG 矢量、旋转/翻转或带特效的图片，并在保存时 `garbage=4` 去重）。
