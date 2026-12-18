# 条件格式图标集的原生写出与自定义图标重存

Excel 在同一张表中把交通灯写入标准规则，把三星和五格方框写入 x14 扩展。重存自定义图标时，Excel 保留了混用的图标集、无图标选项和显式的 `gte="0"`。

## 规范

工作表扩展的位置与命名空间见 [条件格式扩展](x14-data-bars.md)。[MS-XLSX §2.6.28 CT_IconSet](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bbfd40cc-3cc9-4159-91f7-ff1f37d93375) 的 XSD 允许两个以上阈值，正文要求 3 至 5 个。第一项保存在文件中，应用判断时忽略。阈值的 `gte` 默认值为真，见 [§2.6.26](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/15094f93-f587-4f4e-be74-1fbdc93da768)。

- [§2.7.10 ST_IconSetType](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/bfdf00a5-4e49-4b00-8803-32250e1683c2) 在标准图标集之外还列出 `3Stars`、`3Triangles`、`5Boxes` 和 `NoIcons`。省略 `iconSet` 时默认为 `3TrafficLights1`。默认显示数值、正序、非自定义。`percent` 在 XSD 中默认为真，正文要求忽略。
- `custom` 为真时，所有阈值之后按顺序列出同等数量的 `cfIcon`，忽略 `reverse`；否则不写 `cfIcon`。[§2.6.36 CT_CfIcon](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b675bf50-31df-4cfb-9182-20c27126e703) 要求每项指定图标集与从零开始的索引。索引须小于该组图标数，`NoIcons` 只接受 0。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生写出

在 [原生样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-icon-sets.xlsx) 的 Icons 表 A、B、C 列各写入 1 至 5。用 Excel 对象模型依次创建三条图标集规则。A 保持默认，B 选第 18 组并开启反转、仅显示图标，C 选第 20 组。保存后解包检查 sheet1.xml，再从独立副本查询 `icon set format condition 1`。

| 区域 | 写出位置及属性 | 百分比阈值 | 对象读数 |
| --- | --- | --- | --- |
| A1:A5 | 标准规则，省略图标集名称 | 0、33、67 | 优先级 1，三色交通灯，显示数值，正序 |
| B1:B5 | x14 规则，`3Stars`、`showValue="0"`、`reverse="1"` | 0、33、67 | 优先级 2，三星，仅图标，反序 |
| C1:C5 | x14 规则，`5Boxes` | 0、20、40、60、80 | 优先级 3，五格方框，显示数值，正序 |

标准规则通过 `cfvo/@val` 保存阈值，扩展通过 `x14:cfvo/xm:f` 保存。B、C 均在扩展上声明独立的 `priority` 和 `id`。重存前后，标准规则及工作表扩展的元素、属性和文本一致。

### 边界输入读取与重存

[自定义样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/x14-custom-icons.xlsx) 来自上述文件的副本。仅修改 B 的扩展规则，将图标集改为 `3Triangles`，删除 `reverse`，设 `custom="1"`，在第二个阈值上添加 `gte="0"`。在阈值后依次插入三项。

| iconSet | iconId |
| --- | --- |
| NoIcons | 0 |
| 3Triangles | 1 |
| 3Stars | 2 |

Excel 返回自定义图标集、优先级 2、只显示图标、正序。重存保留三项图标顺序和显式 `gte="0"`，仅调整图标集属性顺序。对脱敏后的重存产物再次读写，目标元素、属性及文本保持一致。

自定义图标来自合成输入。通过 AppleScript 设置无图标时连接中断（−609），未能验证原生写出。

## 未实测范围

未实测 Windows 和 Web、Strict 原生写出、自定义图标的界面创建、非法索引与阈值数量的修复、临界值对应的屏幕显示。
