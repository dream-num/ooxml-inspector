# 同一坐标上的单元格、行和列样式声明

下列条款规定了索引、行样式的启用条件和列默认样式的适用范围。在所查条款中，**没有找到行列同时指定不同样式时的完整优先级规则**。具体版本的打开读数和重存差异见 [Excel 坐标对照实验](./coordinate-excel.md)。

## ECMA-376 的适用条件

核对 [ECMA-376 第四版原文与架构文件](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) 中的 Part 1 §18.8.10、§18.8.45 和下表各节。工作表单元格以从 0 开始的索引引用样式表 `cellXfs` 中的 `xf` 记录。

| Part 1 条款 | 声明 | 能从条文确定的行为 |
| --- | --- | --- |
| §18.3.1.4 | `c@s` | 指定该单元格的样式索引。 |
| §18.3.1.73 | `row@s` | 只有 `customFormat` 为真时才应用该行样式。仅有 `s` 不能证明该样式生效。 |
| §18.3.1.13 | `col@style` | 指定所覆盖列的默认样式。条文限定它影响列中尚未分配的单元格，未给出“尚未分配”与各种空白 XML 形态的逐项对应关系。 |

Part 1 Strict 与 Part 4 Transitional 随附的 `sml.xsd` 在 `CT_Cell`、`CT_Row`、`CT_Col` 上给上述三个索引相同的定义，均为可选的 `xsd:unsignedInt`，默认 0。`CT_Row@customFormat` 是可选的 `xsd:boolean`，默认 false。两套命名空间见[直接声明的样式索引](./direct.md)。

已有 `<c/>` 但省略 `s` 时，属性的架构默认值与显式 `s="0"` 相同。整个 `<c>` 缺失时，没有可承载该属性的元素，不能直接套用这个默认值。重存后属性是否仍然存在也需要单独观察。

## Microsoft Office 实现说明

[MS-OI29500](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/)（2026-08-18）分别说明了三个属性的 Office 数值限制。以下范围按原文分别记录，不能据此判断目标记录一定存在。

- [§2.1.590 f–g](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/2fd4e47f-0965-4c60-95bd-cff980b6c325) 明确 `c@s` 指向样式表的 `cellXfs`，范围为 0–65490。
- [§2.1.644 c](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/5cf07e31-6868-4d0c-b0e8-6de69c57569f) 限定 `row@s` 的范围为 0–65490。
- [§2.1.598 d](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/727f4736-6cba-40e3-b4d3-ce319885780e) 限定 `col@style` 的范围为 0–65429。

[MS-XLSX §1.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/ec4ca2fa-fe85-41cc-860e-ac59988d0256)（2026-11-18）界定了 SpreadsheetML 扩展的适用范围。[§2.2.4.9 Styles](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/d8afb021-974d-403a-84de-21af334d3d1d) 描述样式表、字体和格式记录的扩展，没有为普通工作表行列交点补充选择顺序。

## 实测与未实测边界

对比时要保留三个变量：坐标是否有 `c` 元素、该元素是否显式声明索引、行是否启用 `customFormat`。还需检查 Excel 保存时是否在交点新写了独立的 `c@s`。如果已写出，重开后的读数不能单独证明缺失 `c` 时的优先级。平台、版本及未实测场景见[实测记录](./coordinate-excel.md)。本次未实测上述 Office 索引上限。
