# CorelKit GeoPlot Plugin

面向地质与地球化学科研制图的 **CorelDRAW + CorelKit** 全流程 Agent 插件（包含 **MCP Server + Skill + Guardrail Rules**），提供**一键直出**与**两阶段草图精修**双模式：

### 模式 A：一键直出原生模式（`geoplot_direct_plot` — 推荐，零手动草图）
用户只需提供 **Excel/CSV 地球化学数据**（及可选的配色方案 `.cdr`），无需打开 CorelDRAW 手动点 CorelKit 菜单，直接在隔离后台 CorelDRAW COM 中一步生成出版级可编辑 `.cdr`、矢量 `.pdf` 与 600 DPI `.png`：
- 支持 **二元散点图**（线性/对数轴）、**三元三角图**、**稀土元素配分图**、**微量元素蛛网图**，以及**多图种混合拼板**；
- **严格遵循 CorelKit 原生几何规格**：二元图、稀土配分图、微量元素蛛网图统一为 `7:5`（默认 `7.0 × 5.0 cm`，自动读取本机 `Settings.txt`）；三元图与 CorelKit 官方底图一致，采用**高 `5.0 cm`、底边 `5.7735 cm`** 等边三角形与**每 10% 双向内折 V 形刻度**；
- 支持直接只读挂载本机 `CorelKitData` 自带的上百张官方二元/三元判别底图 `.cdr`（自动读取配套 `.txt` 坐标范围与对数轴标记）；
- **底层与 CorelKit 完全同源**：直接调用 CorelDRAW 原生 COM 矢量接口（`CreateRectangle2` / `CreateEllipse2` / `CreateCurve`），**不经过 Matplotlib、也不导入 SVG**；实测与 CorelKit 原生投点最大坐标差 `< 0.00001 cm`，并保留 `样号,x,y` 对象命名与分层结构（`Axes` / `Boundaries` / `Samples` / `Legend`）。

![CorelKit GeoPlot 2×2 混合直出效果示例（合成测试数据）](assets/demo_2x2.png)

### 模式 B：两阶段草图模式（Way-A — `geoplot_prepare_csv` + `geoplot_postprocess`）
适合需要使用 CorelKit 特有交互宏或已有 CorelKit 草图 `.cdr` 的场景：
1. **Phase 1**：生成 CorelKit 严格要求的 **ANSI (GB18030) + CRLF CSV**、《投图清单》和 `manifest.json`。
2. **人工投草图**：用户在 CorelDRAW 中运行原生 CorelKit 宏投出草图并保存 `.cdr`。
3. **Phase 2**：后台隔离 COM 自动精修、拼板、质检并导出。

### 共同核心特性
- 隔离无输入桌面 + Job Object 后台运行，不干扰前台、防卡死、自动清理 `%LOCALAPPDATA%\Temp\<pid>-crl-*` 临时目录；
- **扩展等边菱形符号码 `8200`（空心）/ `8201`（实心）**：支持在 Excel 符号列（`symbol_col`）或配置中直接填数字 `8200`/`8201`，Phase 1 自动转译为 CorelKit 原生 `100` 保证兼容，精修/直出绕精确中心旋转 45°；`6900` 平顶六边形严格保持 `1 : 0.866` 比例；
- 全英文/数字强制 **Arial**，化学式与对数幂次（如 `SiO₂`、`10⁰–10³`、`10⁻¹`、`Eu/Eu*`、`⁸⁷Sr/⁸⁶Sr`）全部通过 CorelDRAW 原生字符样式（`ObjectStyle` / `TextRange.Position = 1/2`）写入**原生属性栏上下标**，非手动缩字号偏移；
- 角部刻度防叠字、判别线/阈值线叠加、多子图拼板、统一矢量图例与逐点坐标误差校验报告（`*_audit.csv`）。

---

## 环境要求

- **操作系统**：Windows 10 / 11
- **制图软件**：CorelDRAW（已安装 CorelKit 插件；自动探测本机 COM 版本与 `CorelKitData/Settings.txt`）
- **Python 包管理器**：[`uv`](https://docs.astral.sh/uv/)（首次安装自动配置独立 `.venv`，无需污染系统 Python）

---

## 快速安装（发给其他用户）

### 方式 1：Antigravity 一键安装（推荐）

从 GitHub 克隆仓库并运行一键安装脚本（Windows PowerShell）：

```powershell
git clone https://github.com/carrylxc/corelkit-geoplot.git
cd corelkit-geoplot
.\install.ps1
```

脚本会自动完成：
1. 复制插件到 `%USERPROFILE%\.gemini\config\plugins\corelkit-geoplot`
2. 在 `mcp_server/` 内执行 `uv sync` 预构建依赖环境
3. 校验本机 CorelDRAW 与 CorelKit 配置

完成后，在 Antigravity 的 **Customizations → Plugins** 中即可看到 **CorelKit GeoPlot (Way-A)**。

### 方式 2：接入 Claude Code / Cursor / Codex 等其他 MCP 客户端

在客户端的 MCP 配置中加入：

```json
{
  "mcpServers": {
    "corelkit_geoplot": {
      "command": "uv",
      "args": [
        "run",
        "--directory",
        "C:/你的路径/corelkit-geoplot/mcp_server",
        "corelkit-geoplot-mcp"
      ]
    }
  }
}
```

并将 `skills/corelkit-geoplot/` 复制到对应客户端的 skills 目录（如 `.agents/skills/corelkit-geoplot/`）。

---

## 包含的 MCP 工具一览

| 工具名 | 模式/阶段 | 功能 |
| :--- | :--- | :--- |
| `geoplot_check_env` | 环境 | 自动探测 CorelDRAW 版本、`Settings.txt`、内置底图及隔离 COM 连接测试 |
| `geoplot_list_standards` | 查询 | 查看内置稀土/微量标准化表、推荐元素顺序与 CorelKit 符号代码表（含 `8200`/`8201`） |
| `geoplot_list_basemaps` | 查询 | 搜索本机 CorelKitData 内置二元/三元底图 `.cdr` 及自动解析其坐标范围与对数轴 |
| `geoplot_inspect_table` | 数据 | 预览 Excel/CSV 工作表、自动识别表头与数值列统计 |
| `geoplot_extract_palette` | 数据 | 从配色方案 `.cdr` 自动提取每组填色、描边、线宽和图例文字 |
| `geoplot_direct_plot` | **一键直出** | **零手动草图**：直接从 Excel/CSV 或多份 `manifest` 原生绘制图框/内置底图、矢量点/折线、拼板与图例，输出 `.cdr/.pdf/.png` |
| `geoplot_prepare_csv` | Way-A Phase 1 | 一键生成二元图/三元图/稀土配分图/微量蛛网图 CorelKit ANSI/CRLF CSV + 清单 |
| `geoplot_inspect_draft` | Way-A Phase 2 | 只读巡检用户 CorelKit 草图 `.cdr` 中的图框、点数与刻度 |
| `geoplot_postprocess` | Way-A Phase 2 | 后台隔离 COM 精修用户草图 `.cdr`、拼板、图例、校验与导出 |
