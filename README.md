# sci-deck

克制、即开即用的轻量科研 `.pptx` 组装与绘图工具链（原生 `.pptx` 母版只读克隆、无 PowerPoint COM 写入、单页增量刷新保留手调）。

## 文件组成

- `build_deck.py`：核心引擎，同时支持声明式 `deck.yaml` 与自由编写的 Python `SlideCanvas`。
- `journal_style.py`：16:9 汇报 PPT 常用 Nature/JACS 克制风默认起点（Arial、细黑轴、去网格线、低饱和 `PALETTE`，可随时局部覆写或跳过）。
- `export_preview.ps1`：只读调用本机 PowerPoint 导出变更页预览 PNG（自动带 `01_<id>.png` 序号前缀，不关闭已打开的 PowerPoint 窗口）。
- `demo/`：2 页最小模板样例，演示 `raw/ + data/ + figs/ + build/` 分层。

## 两种使用模式

1. **声明式 `deck.yaml`（适合规整分栏页）**：支持 `single` / `2col` / `top-bottom` / `3col` 4 种基础网格，按需配置 `ratios` 与 `divider`。
   ```powershell
   python sci-deck\build_deck.py sci-deck\demo\deck.yaml --figs --fresh --preview
   ```
2. **Python `SlideCanvas`（适合复杂拼版与自由发挥）**：在项目内通过 `run_deck_builder(...)` 注册每页函数（可与声明式 `dict` 混用），调用 `ctx.title / label / pic / hairline / arrow / box / note`，或直接操作原生 `ctx.slide`。
   - `ctx.pic(...)` 返回图片对象并附带 `.box_pt = (left, top, width, height)`，方便相对锚定标注与高亮框。
   - 所有文本自动解析轻量上下标与常用科研符号（如 `^{19}F R_{1\rho}`、`p_{B}`、`\Delta{}G`、`\tau_{ex}`、`\rightleftharpoons`），生成原生可编辑 OpenXML 上下标。

## 增量更新与手调保护

- 脚本生成的图元统一命名 `scideck:<slide_id>:<role>`；推荐 Slide ID 与素材使用内容语义名（如 `s2u-control`、`context-bench`），仅在列表顺序中决定页序。
- 常用参数：
  - `--slides id1,id2`：仅刷新指定页；**未指定页 100% 不触碰**；指定页默认只替换 `scideck:` 前缀图元，保留你在该页手动添加的标注/箭头。
  - `--reset-slide`：刷新指定页时连同手加非占位符形状一并清空。
  - `--figs [name1,name2]`：组装前运行项目 `figs/` 下的全部或指定绘图脚本。
  - `--fresh`：从只读母版重新克隆构建（永不修改源母版文件）。
  - `--preview`：仅导出本次更新页的 PNG 预览。
  - `--output <path>`：临时指定输出路径；所有写入均走 `.tmp.pptx` 原子替换，遇文件占用给出明确提示而不破坏原稿。
