# sci-deck

用 Python 或 YAML 生成可编辑的 PowerPoint，在 PPT 中手调，再从原图导出。适用于 16:9 科研汇报和按毫米排版的论文图。构建和换图只依赖 Python，导出 PDF 或 PNG 使用 Windows 桌面版 PowerPoint。

## 安装

```powershell
pip install -e .
# 如需使用可选 matplotlib 汇报样式或运行测试：
pip install -e ".[plot,dev]"
```

安装后在任意目录均可直接 `from sci_deck import SlideCanvas, run_deck` 或使用全局命令 `sci-deck`。

## 日常使用

- **汇报 PPT** 可混用自由排版与分栏模板，直接插入 PNG、SVG 和 GIF。动态图在 PPT 中播放。按页重绘会重新生成所选页的脚本元素，保留手工对象及其相对层次。
- **论文图** 优先使用单页 PDF 和高清 PNG。脚本负责初版，手调后用 `refresh` 更新同名图件，或用 `export` 直接导出。仅更换图片时无需重新构建整页。
- **运行示例** 先在 `demo/deck.yaml` 填入自己的母版路径并安装可选绘图依赖。示例生成一张 PNG 柱状图和一张 PDF 散点图。`--fresh` 会从母版重建整个输出文件，日常按页修改时只用 `--slides`。

## 命令行

```powershell
# 1. 从 deck.yaml 构建或按页重绘（脚本说了算；保留其他页与本页手加标注）
python -m sci_deck build demo/deck.yaml --figs --fresh --pdf
python -m sci_deck build demo/deck.yaml --slides S2 --pdf

# 2. 原地热更新关联图片（保留手调标注，宽高比改变时在原框内居中适配）
python -m sci_deck refresh layout/Fig5.pptx --pdf --dpi 600   # 若源图路径相对其他根目录，可补 --project-dir .

# 3. export 默认生成 PDF。只加 --dpi 则只保存 PNG，默认与 PPTX 同目录
# 纯导出（手调完 PPT 后直接导矢量 PDF / 600 DPI PNG；支持 --slides 只导出指定页）
python -m sci_deck export layout/Fig5.pptx --pdf --dpi 600 --out-dir ./export

# 4. 只读查看版面坐标（输出全部元素的 mm 坐标、文本与 managed 状态 JSON）
python -m sci_deck inspect Fig5.pptx --out layout.json

# 5. 从 PPT 提取嵌入的位图或旧版原生 SVG
python -m sci_deck pull Fig5.pptx ./pulled
```

## Python 自由画布模式

在项目内直接导入 `sci_deck` 编写任意个性化页面（可与声明式 `dict` 混用），模板视觉风格由你自己的 `.pptx` 母版与项目 `theme` 决定，`sci-deck` 本身仅提供中性默认（`Arial`、不强写东亚字体）：

```python
from pathlib import Path
from sci_deck import SlideCanvas, run_deck

def build_fig(ctx: SlideCanvas) -> None:
    p = ctx.pic("panel_a.pdf", 15, 20, w=88, role="panel_a")  # 默认单位 mm
    l, t, w, h = p.box                                         # 同时提供 .box_mm / .box_pt
    ctx.label(l, t + h + 2, w, 5, "^{1}H–^{13}C HSQC (D_{2}O)", size=7.0, align="center")
    ctx.placeholder(110, 20, 60, 40, "Panel b", size=7.0)      # 虚线占位框（默认附物理尺寸）

run_deck("template.pptx", "out.pptx", [("fig1", build_fig)], project_dir=Path("."), layout="空白")
```

## 核心机制与边界

- **单位约定**：坐标与框尺寸默认 `mm`（也支持 `unit="pt"`）；字号与线宽始终用 `pt`。
- **原生上下标与符号**：所有文本自动解析 `^{19}F R_{1\rho}`、`^{1}H`、`D_{2}O`、`p_{B}`、`\Delta{}G`、`\rightleftharpoons` 为可编辑 OpenXML 上下标。
- **单页 PDF 素材**：将原图保存在项目内，例如 `raw_panels/plot.pdf`。调用 `ctx.pic("raw_panels/plot.pdf", 15, 20, w=87)` 即可。PPT 内只嵌入按排版尺寸生成的 300 DPI PNG 预览。旧版 PDF 素材首次使用时执行一次 refresh 即可迁移。使用未加密且页面未旋转的单页 PDF。透明背景由原图决定。
  - SVG 也可直接传给 `ctx.pic()`。sci-deck 在内存中转成 PDF，沿用同一套预览与导出流程。SVG 中的字体可能被替换，文字密集的图建议直接提供 PDF。旧 PPT 的原生 SVG 可以用 `pull` 提取，关联原图后用 `refresh` 更新。
  - 同名换图后执行 `python -m sci_deck refresh layout/Fig.pptx --pdf`。只改了排版则用 `python -m sci_deck export layout/Fig.pptx --pdf`。在 PPT 所在目录或上一级解析相对路径，也可指定 `--project-dir`。
  - `--pdf` 和 `--dpi` 核对预览中记录的原图指纹与位置，回填矢量原图。日志显示已恢复数量和全部关联矢量图数量，包含跳过的图件。源图缺失、版本不同、旋转、组合、对象复用或不能唯一定位时保留 Office 结果。独立 PPT 仍能显示，`pull` 只能取回预览。归档时保留原图目录。
- **PDF 高清位图回填**：导出 `--pdf` / `--dpi` 时，自动用 PyMuPDF 将 `.pptx` 中的原始高分位图（含裁切图）原位回填进 PDF，绕过 Windows PowerPoint 导出 PDF 的 `200 DPI` 降采样，并自动清理孤立副本流（旋转/翻转/特效图保守跳过）。
- **PPTX 原子写入**：构建和刷新均经 `.tmp.pptx` 原子替换，遇 PowerPoint 文件占用给出明确提示而不破坏原稿。
- **可选绘图样式**：`from sci_deck import mpl_style` 提供汇报用 Nature/JACS 风格起点，与核心 PPTX 引擎解耦。`save_fig()` 默认只写 PDF，可用 `formats=("pdf", "svg")` 指定其他格式。
