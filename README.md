# CorelKit GeoPlot (Way-A) Plugin

面向地质与地球化学科研制图的 **CorelDRAW + CorelKit** 全流程 Agent 插件（包含 **MCP Server + Skill + Guardrail Rules**）。

采用经过实战验证的 **Way-A 两阶段混合工作流**：
1. **Phase 1（AI 准备数据与投图包）**：读取 Excel/CSV 地球化学数据表（及可选的配色方案 `.cdr`），自动计算衍生指标、完成球粒陨石/原始地幔标准化，生成 CorelKit 原生严格要求的 **ANSI (GB18030) + CRLF CSV**（支持**二元散点图、三元三角图、稀土元素配分图、微量元素蛛网图**），并输出《投图清单》和 `manifest.json`。
2. **人工原生投草图**：用户在 CorelDRAW 中运行原生 CorelKit 宏导入 CSV，1 分钟内投出原生图框和样品点并保存 `.cdr`。
3. **Phase 2（AI 隔离后台精修与质检）**：在**隔离无输入桌面 + Job Object** 中后台调用 CorelDRAW COM（不干扰前台、防卡死、自动清理 `<pid>-crl-*` 临时目录），一键完成：
   - 精确 RGB 填充、描边色/线宽与图层 Z 序矫正
   - **扩展等边菱形符号码 `8200`（空心）/ `8201`（实心）**：支持在 Excel 符号列（`symbol_col`）或配置中直接填数字 `8200`/`8201`，Phase 1 自动转译为 CorelKit 原生 `100` 保证兼容，Phase 2 绕精确中心旋转 45°；`6900` 平顶六边形保比例填色
   - 全英文/数字强制 **Arial**，化学式与对数幂次使用 **CorelDRAW 原生属性栏上下标**（`TextRange.Position = 1/2`）
   - 角部刻度防叠字、判别线/阈值线叠加、多子图拼板与统一矢量图例
   - 逐点坐标精度校验报告（`*_audit.csv`），同步导出 `.cdr`、`.pdf`、600 DPI `.png`。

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

| 工具名 | 阶段 | 功能 |
| :--- | :--- | :--- |
| `geoplot_check_env` | 环境 | 自动探测 CorelDRAW 版本、`Settings.txt`、内置底图及隔离 COM 连接测试 |
| `geoplot_list_standards` | 查询 | 查看内置稀土/微量标准化表、推荐元素顺序与 CorelKit 符号代码表 |
| `geoplot_inspect_table` | Phase 1 | 预览 Excel/CSV 工作表、自动识别表头与数值列统计 |
| `geoplot_extract_palette` | Phase 1 | 从配色方案 `.cdr` 自动提取每组填色、描边、线宽和图例文字 |
| `geoplot_prepare_csv` | Phase 1 | 一键生成二元图/三元图/稀土配分图/微量蛛网图 CorelKit CSV + 清单 |
| `geoplot_inspect_draft` | Phase 2 | 只读巡检用户 CorelKit 草图 `.cdr` 中的图框、点数与刻度 |
| `geoplot_postprocess` | Phase 2 | 后台隔离 COM 精修、旋转 45° 菱形、Arial+原生上下标、拼板、图例、校验与导出 |
