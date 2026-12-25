---
name: corelkit-geoplot
description: Two-phase geochemistry plotting workflow for CorelDRAW + CorelKit (Way A): Phase 1 generates strictly formatted ANSI/CRLF CorelKit CSVs and plotting checklists for binary scatter plots, ternary diagrams, REE chondrite-normalized spider plots, and trace-element spider plots from Excel/CSV data + optional palette .cdr; Phase 2 refines the user's native CorelKit draft .cdr in an isolated background CorelDRAW session (exact colors/outlines, 45-deg equilateral diamonds, flat-top 6900 hexagons, Arial typography + native CDR subscript/superscript, corner tick de-overlap, discrimination curves, multi-panel layout, unified legend, coordinate audit, and CDR/PDF/PNG export). Use whenever a user wants to plot geochemical figures with CorelKit and produce publication-ready editable .cdr files.
---

# CorelKit GeoPlot（Way-A 混合投图工作流）

本 Skill 封装了一套经过实战验证的**地质/地球化学 CorelKit 两阶段制图标准流程**：
- **Phase 1（AI 准备数据与 CSV）**：读取用户的 Excel/CSV 地球化学数据与配色模板 `.cdr`，自动完成比值计算、稀土/微量标准化、分组映射，生成 CorelKit 严格要求的 **ANSI (GB18030) + CRLF CSV**、机器可读的 `manifest.json` 以及一份人类可读的《投图清单》。
- **人工草图阶段（30 秒~2 分钟）**：用户在自己的 CorelDRAW 中打开 CorelKit 原生宏（散点图 / 三角图 / 稀土配分图 / 微量蛛网图），直接选我们生成的 CSV 投出原生图框和样品点，保存为草图 `.cdr` 交回。
- **Phase 2（AI 隔离后台精修与质检）**：调用 `corelkit_geoplot` MCP 在**隔离无输入桌面**中后台运行 CorelDRAW COM，自动完成颜色与描边统一、正方形 `100` 绕中心旋转 45° 生成等边菱形、`6900` 平顶六边形填色、全点坐标精度校验、Arial 字体与原生属性栏上下标（`TextRange.Position = 1/2`）、角部刻度防叠字、判别线叠加、多子图拼板、统一图例绘制，并导出可编辑 `.cdr`、矢量 `.pdf`、600 DPI `.png` 与逐点校验报告 `.csv`。

---

## 阶段一：准备数据与生成 CorelKit CSV

### Step 1.1 检查环境与数据结构
1. 首次使用先调用 `geoplot_check_env(probe_com=False)` 确认本机 CorelDRAW 版本与 `CorelKitData/Settings.txt` 中的图框尺寸（默认 `7×5 cm`、点系数 `0.15 cm`）。
2. 调用 `geoplot_inspect_table(file_path=...)` 预览用户的 Excel/CSV 表，确认：
   - 工作表名称（`sheet_name`）与表头行号（`header_row`）
   - 样品号列（`sample_col`）、岩性列（`lithology_col`）、分组列（`group_col`）或行号区间
   - 缺失值与单位（例如 `K2O / P2O5 / TiO2` wt% 在微量蛛网图中会自动换算为 `K / P / Ti` ppm）。
3. **如用户提供了配色方案 `.cdr`**：调用 `geoplot_extract_palette(cdr_path=...)` 在后台提取每组的精确 RGB 填充色、描边色、线宽（mm）和符号特征，避免肉眼估算色号。
4. 如需查询内置标准化值或符号码，调用 `geoplot_list_standards()` 或查阅 [symbol_codes.md](./references/symbol_codes.md) 与 [normalization_standards.md](./references/normalization_standards.md)。

### Step 1.2 确认关键符号映射规则
构造 `groups` 参数（或在 Excel 中通过 `symbol_col` 直接指定每行符号数字码）时必须遵循以下约定：
- **等边菱形（支持直接输入数字 `8200` / `8201`）**：CorelKit 原生符号表中无等边菱形（`403` 是狭长菱形）。用户可在 Excel 符号列或 `groups` 中直接填写扩展数字码 **`8200`（空心等边菱形）** / **`8201`（实心等边菱形）**，或设置 `"symbol": "diamond_equilateral"`；Phase 1 会自动在 CSV 中转译为 CorelKit 原生认识的 `100` 正方形，Phase 2 自动绕精确中心旋转 45°。
- **平顶六边形**：设置 `"symbol": "hexagon_flat_hollow"`（`symbol_code: 6900`）+ 目标 `fill_hex`，Phase 2 填充颜色且严格保持 `1 : 0.866` 比例。
- **叠加遮挡控制（Z 序）**：文献背景点设较小 `z_order`（如 `1`），本文新数据或重点矿区设较大 `z_order`（如 `5`），确保关键数据点始终压在最上层。

### Step 1.3 生成对应图种的 CSV（调用 `geoplot_prepare_csv`）

| 图种 | `plot_type` | CorelKit 严格表头 | 说明 |
| :--- | :--- | :--- | :--- |
| **二元图（散点图）** | `"binary"` | `No.,Name,x,y,Symbol` | 支持单图或多子图批量生成；`x`/`y` 支持列名或公式（如 `Sr/Y`, `La/Yb`, `Eu/Eu*`, `Na2O+K2O`, `A/CNK`, `Mg#`, `FeOT/MgO`） |
| **三元图（三角图）** | `"ternary"` | `No.,Name,Left,Right,Top-Bottom,Symbol` | 3 顶点支持列名或公式（如 `Th`, `Nb/16`, `Hf/3`）；默认归一化到 100%，同时在 manifest 中保留重心分数供 Phase 2 精确校验 |
| **稀土配分图（REE）** | `"ree"` | `样品原号,岩性,La,Ce,...,Lu,符号` | 默认按 `chondrite_sm89`（Sun & McDonough, 1989 球粒陨石）标准化；可选 `chondrite_boynton84`、`pm_sm89`、`paas_mc89` 等 |
| **微量元素蛛网图** | `"trace"` | `编号,样号,<元素...>,符号` | 默认按 `pm_sm89`（原始地幔）标准化；自动将 `K2O/P2O5/TiO2`（wt%）换算为 `K/P/Ti`（ppm） |

### Step 1.4 交付给用户投草图
生成后，向用户给出：
1. 生成的 CSV 路径及 `*_投图清单.md` 的点击链接；
2. 清晰的表格：每个子图对应的 CSV、CorelKit 菜单项、建议坐标范围、是否勾选对数轴、点数及跳过/超界提醒；
3. 提醒用户：**投完所有子图后保存为一个或多个 `.cdr` 文件即可，不需要在 CorelDRAW 里手动调颜色、字号、上下标或排版**，把草图路径发回即可进入 Phase 2。

---

## 阶段二：后台隔离 COM 精修、拼板与质检

### Step 2.1 只读巡检草图
收到用户的草图 `.cdr` 后，先调用 `geoplot_inspect_draft(cdr_path=...)` 确认：
- 检测到的图框数量与类型（矩形 / 三角形）
- 每个图框内的原生点数 / 曲线数
- 样品名前缀是否与 Phase 1 `manifest.json` 匹配。

### Step 2.2 执行全自动精修（调用 `geoplot_postprocess`）
向 `geoplot_postprocess` 传入：
- `inputs`：`[{"cdr_path": "...", "manifest_path": "..."}]`（支持多个 `.cdr` 合并拼成一张大图，例如 Panel A 来自文件 1，Panel B–F 来自文件 2）
- `layout`：排版参数（`cols`, `rows`, `gap_x_cm`, `gap_y_cm`, `panel_order`）
- `legend`：统一图例设置（`enabled`, `columns`）
- `panel_overrides`：可覆盖坐标轴标题，支持轻量上下标标记（自动写入 CorelDRAW 原生属性栏 `Position = 1/2`，非手动缩字号偏移）：
  - 下标：`SiO_2 (wt%)`、`Na_2O + K_2O`、`(La/Yb)_N`、`Al_2O_3`（常见氧化物如 `SiO2` 也会自动升级为原生下标）
  - 上标：`Eu/Eu^*`、`FeO^T`、`^{87}Sr/^{86}Sr`、`10^{-1}`
- `overlays`：按子图 ID 叠加判别线或阈值线（`hline`、`vline`、`polyline`、`text`），均自动换算到数据坐标。

### Step 2.3 视觉验收与交付
1. 检查 `geoplot_postprocess` 返回的 `max_pos_err_cm`（正常应 `< 0.005 cm`）与 `styled_dots` 数量。
2. 用 `read_file` 查看导出的 600 DPI `*.png` 预览图，人工核查：
   - 坐标轴刻度无角部重叠、无多余占位文字（如 `X12`/`Y12`）
   - 英文和数字全为 Arial，化学式上下标与对数上标显示自然
   - 符号颜色、描边、旋转 45° 菱形、图例和判别线位置准确
3. 将最终 `.cdr`、`.pdf`、`.png` 与逐点校验报告 `*_audit.csv` 的可点击链接交付给用户。
