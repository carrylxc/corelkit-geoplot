# 内置地球化学标准化参考值说明

所有数值与 CorelKit 官方 `CorelKitData/SampleData/Calculate/` 保持一致（单位：ppm）。

## 1. 稀土元素配分图（`plot_type="ree"`）
默认元素顺序（14 元素）：`La, Ce, Pr, Nd, Sm, Eu, Gd, Tb, Dy, Ho, Er, Tm, Yb, Lu`

| `standard` 键名 | 文献来源 |
| :--- | :--- |
| `chondrite_sm89`（默认） | Chondrite — Sun & McDonough (1989) |
| `chondrite_boynton84` | Chondrite — Boynton (1984) |
| `pm_sm89` | Primitive Mantle — Sun & McDonough (1989) |
| `nmorb_sm89` | N-MORB — Sun & McDonough (1989) |
| `emorb_sm89` | E-MORB — Sun & McDonough (1989) |
| `oib_sm89` | OIB — Sun & McDonough (1989) |
| `ucc_rg03` | Upper Continental Crust — Rudnick & Gao (2003) |
| `paas_mc89` | PAAS — McLennan (1989) |

## 2. 微量元素蛛网图（`plot_type="trace"`）
- 默认 25 元素原始地幔顺序（`pm24`）：`Rb, Ba, Th, U, Nb, Ta, K, La, Ce, Pb, Pr, Sr, P, Nd, Zr, Hf, Sm, Eu, Ti, Gd, Tb, Dy, Y, Yb, Lu`
- 可选 CorelKit 22 元素顺序（`corelkit22`）：`Rb, Ba, Th, U, La, Ce, Sr, P, Nd, Hf, Zr, Sm, Eu, Ti, Gd, Tb, Dy, Y, Er, Yb, Lu`
- 若原表中只有主量氧化物 `K2O / P2O5 / TiO2`（wt%）而无 `K / P / Ti`（ppm），程序会自动换算：
  - `K (ppm) = K2O (wt%) × 8301.48`
  - `P (ppm) = P2O5 (wt%) × 4364.21`
  - `Ti (ppm) = TiO2 (wt%) × 5995.07`

| `standard` 键名 | 文献来源 |
| :--- | :--- |
| `pm_sm89`（默认） | Primitive Mantle — Sun & McDonough (1989) |
| `chondrite_sm89` | Chondrite — Sun & McDonough (1989) |
| `nmorb_sm89` | N-MORB — Sun & McDonough (1989) |
| `ucc_rg03` | Upper Continental Crust — Rudnick & Gao (2003) |
| `bcc_rg03` | Bulk Continental Crust — Rudnick & Gao (2003) |

## 3. 内置衍生地球化学公式（可直接用于二元图/三元图 `x`、`y`、`left`、`right`、`top_bottom`）
- `Eu/Eu*`（或 `deltaEu`）：Sun & McDonough (1989) 球粒陨石标准化 $\mathrm{Eu}_N / \sqrt{\mathrm{Sm}_N \times \mathrm{Gd}_N}$
- `Ce/Ce*`、`La/Yb`、`(La/Yb)N`、`(Dy/Yb)N`
- `FeOT`（自动从 `FeOT` / `TFeO` / `Fe2O3T*0.8998` / `Fe2O3*0.8998+FeO` 计算）
- `Mg#`（摩尔 $100 \times \mathrm{Mg}/(\mathrm{Mg}+\mathrm{Fe}^{2+})$）
- `A/CNK`、`A/NK`、`Na2O+K2O`
- 任意四则运算与函数表达式，例如 `Sr/Y`、`10*K2O`、`Nb/16`、`Hf/3`、`log10(Zr/TiO2)`
