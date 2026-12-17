# 单元格坐标的样式规则

单元格坐标的样式索引按“存在 `c` → 启用 `customFormat` 的行 → 文档顺序中最后一条覆盖该列的 `col` → 默认 0”解析；读取时只选一条单元格 XF，不跨行列逐项补齐组件，默认单元格格式取 `cellXfs[0]` 且独立于内建 Normal 样式。

## 规范

[ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §18.8.10、§18.8.45 定义了 `cellXfs` 和 [XF](./xfs.md)。单元格、行和列的样式索引都从 0 开始。

| Part 1 条款 | 索引 | 适用条件 |
| --- | --- | --- |
| §18.3.1.4 | `c@s` | 单元格自己的格式 |
| §18.3.1.73 | `row@s` | 仅在 `customFormat` 为真时启用 |
| §18.3.1.13 | `col@style` | 覆盖列中尚未分配的单元格 |

Strict 和 Transitional 的架构均将三个索引的默认值设为 0，`customFormat` 默认为 false。已有 `c` 而省略 `s` 时适用该默认值。缺少整个 `c` 时，不能据此推断行列优先级。上述条款没有完整规定行列冲突与交叠列的取舍。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 坐标选择

以下规则适用于本版本实测的 Transitional 工作簿。

1. 只要存在 `c`，就选其样式，包括空记录、文本、布尔值和公式。省略 `s` 与显式 0 都选 `cellXfs[0]`。
2. 缺少 `c` 时，启用 `customFormat` 的行优先。该行省略 `s` 时选 0。
3. 否则取文档顺序中最后一条覆盖该列的 `col`。即使它省略 `style`，也不再查更早的声明。
4. 没有适用的声明时选 0。XF 0 的数字格式可以不同于 General。

合并区域内逐坐标取样式，不能统一复制左上角格式。隐藏行列不改变以上顺序。

### 组件取值

行列交点可以有独立的 XF，同时包含字体、填充、边框、数字格式、对齐和保护。读取时只选一条 XF。省略字体、填充或边框索引时，实测结果与对应集合的第 0 项一致，未从行列逐项补齐。省略数字格式索引时取 0。

这些规则只描述基础格式。单条 XF 的继承、条件格式、表格样式和屏幕渲染不在此范围内。

### 默认单元格格式与 Normal

默认单元格格式取 `cellXfs[0]`。内建命名样式 Normal 由 `cellStyle@builtinId="0"` 标识，按其 `xfId` 引用 `cellStyleXfs`。名称会本地化，声明顺序与格式索引相互独立，见 [命名样式与 XF](./xfs.md)。

两条记录的数字格式可以不同。[默认格式样张](../../../../packages/xlsx/tests/fixtures/synthetic/styles/default-cell-number-format.xlsx)中，Normal 为 General，默认单元格格式为 `0.00`。Excel for Mac 16.115.3 读取的 A1 和 C1 均为 `0.00`。

## 未实测范围

上述实测仅覆盖 Excel for Mac 上的 Transitional 工作簿基础格式。Windows、Web、Strict 原生写出、条件格式、表格样式与屏幕渲染均未实测；单条 XF 的继承规则见 [命名样式、单元格 XF 与 apply 标记](./xf-application.md)。
