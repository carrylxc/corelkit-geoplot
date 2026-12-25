# CorelKit 符号代码速查表（Symbol Code）

CorelKit 符号代码为 3–4 位整数：
- **前 1–2 位**（`code // 100`）：图形类别
- **后 2 位**（`code % 100`）：CorelKit 内置颜色编号（`00–99`）

在 Way-A 流程中，后处理会统一按配色表覆写最终 RGB 填充色和描边色，因此 Phase 1 只需选对**几何形状代码**。

| 语义别名 (`symbol`) | 推荐 `symbol_code` | Phase 2 `rotate_deg` | 几何形态说明 |
| :--- | ---: | ---: | :--- |
| `square_hollow` | `100` | `0` | 正方形（`0.15 × 0.15 cm`，后处理可填色） |
| `square_filled` | `201` | `0` | 实心正方形 |
| `diamond_equilateral` | `100` | `45` | **等边菱形**：先投 `100` 正方形，后处理绕中心旋转 45°（切勿用狭长菱形 `403`） |
| `circle_hollow` | `504` | `0` | 空心圆 |
| `circle_filled` | `605` | `0` | 实心圆（文献对比点最常用） |
| `triangle_up_hollow` | `908` | `0` | 正三角形（后处理可加填充色） |
| `triangle_up_filled` | `1009` | `0` | 实心正三角形 |
| `triangle_down_hollow` | `1312` | `0` | 倒三角形 |
| `triangle_down_filled` | `1413` | `0` | 实心倒三角形 |
| `pentagon_hollow` | `2508` | `0` | 空心五边形 |
| `pentagon_filled` | `2609` | `0` | 实心五边形 |
| `star_hollow` | `2912` | `0` | 空心五角星 |
| `star_filled` | `3013` | `0` | 实心五角星 |
| `hexagon_flat_filled` | `6805` | `0` | 实心平顶六边形 |
| `hexagon_flat_hollow` | `6900` | `0` | **平顶六边形**（保持 `1 : 0.866` 原生纵横比，后处理直接填色） |
| `hexagon_pointy_filled` | `7007` | `0` | 实心尖顶六边形 |
| `hexagon_pointy_hollow` | `7108` | `0` | 空心尖顶六边形 |
| `cross_x` | `1110` | `0` | 斜叉 × |
| `plus` | `1211` | `0` | 十字 + |
