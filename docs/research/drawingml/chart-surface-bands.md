# 曲面图色带格式（`c:bandFmts`）

曲面图按数值区间划分色带。最低色带的索引为 0，未单独设格式的色带可以省略。Excel for Mac 只给第二、第四条色带设色时，文件中的两条格式记录分别指向索引 1 和 3。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §21.2.2.13–14、§21.2.2.84、§21.2.2.203–204 和附录 A.5.1 定义了色带格式及索引。Part 1 与 Part 4 的 `dml-chart.xsd` 在这些位置的结构相同。两种命名空间见[图表总览](./chart.md)。

- `surfaceChart` 与 `surface3DChart` 共享 `EG_SurfaceChartShared`。可选的 `bandFmts` 最多出现一次，位于系列之后、坐标轴引用之前。
- `CT_BandFmts` 允许零到多条 `bandFmt`。每个 `CT_BandFmt` 先声明一个 `idx`，随后可有一个 `spPr`（`a:CT_ShapeProperties`）。`idx` 的 `val` 必填，类型为 `xsd:unsignedInt`，范围为 0 到 4294967295。

[MS-OI29500 §2.1.1436](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/7bcd4b61-50c6-4a1a-88cf-5a29bdeb03cc) 说明索引随数值区间从低到高递增，即使省略首条色带格式，最低索引仍为 0。[§2.1.1482](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/6ceb7cd8-40d8-4c66-95fa-130240a4a22a) 另要求 Office 同一集合内的 `idx` 值唯一，且不超过 2147483647。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

将[四张嵌入式图表](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx)改为[四种曲面图](../../../packages/xlsx/tests/fixtures/excel-native/drawing/chart-surface-bands.xlsx)。四张图均按列引用 `H1:K5` 中的三个系列。数值轴主刻度单位设为 2，对象模型读得最小值 0、最大值 10，每张图均有五个图例项。

未单独设色时，四张图均写出 `<c:bandFmts/>`。用 VBA 设置第二张图的 `Legend.LegendEntries(2).LegendKey.Interior.Color` 为 `RGB(24, 122, 94)` 后，集合只有一条记录，`idx` 为 1，`spPr` 中的 `a:solidFill/a:srgbClr` 为 `187A5E`。

再设置第二张图的第四个图例项，并按第五、第一的顺序设置第一张图的图例项。样张中各图按以下顺序写出格式。

| 图表 | 元素 | `wireframe` | `idx` 与 RGB |
| --- | --- | --- | --- |
| 三维曲面图 | `surface3DChart` | 0 | 0 → `75448C`，4 → `305C9B` |
| 俯视曲面图 | `surfaceChart` | 0 | 1 → `187A5E`，3 → `B93F33` |
| 三维线框图 | `surface3DChart` | 1 | 空集合 |
| 俯视线框图 | `surfaceChart` | 1 | 空集合 |

### 边界输入读取与重存

分别重开并保存未设色、只设置第二张图的第二个图例项和上表所示的脱敏样张。三份文件共 12 个 `bandFmts` 元素的 XML 在各自重存前后逐字节一致。

## 未实测范围

Windows、Web 和 Strict 写出未实测。上述原生样张均有 `bandFmts`，未实测 Excel 如何重存缺少该元素、只有 `idx`、索引重复或超出 Office 上限的输入。
