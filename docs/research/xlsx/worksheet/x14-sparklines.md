# 迷你图的源公式、单格目标和重存顺序

在下述 Mac Excel 样张中，保存前后的组序号不能稳定标识同一组。检查单个文件时保留原顺序，比较两个文件时可按每组的目标单元格列表匹配。此方法要求每组的目标列表唯一，且组内顺序保持不变。

## 规范

[MS-XLSX §2.2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627) 将工作表 `extLst/ext` 下的 `x14:sparklineGroups` 对应到 URI `{05C60535-1F16-4fd2-B633-F4F36F0B64E0}`。

| 位置 | 约束 |
| --- | --- |
| [组集合 §2.6.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4901b440-dd3b-4798-b0ca-fbf9ecaace52) | 至少一个 `x14:sparklineGroup` |
| [组 §2.6.7](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/331c1ecb-e49d-4cd0-843d-3ae189dc8a88) | 依次可有系列、负值、轴、标记、首点、末点、最高点和最低点颜色，颜色不得写 `auto`。其后是可选的日期轴 `xm:f` 和必需的 `x14:sparklines`。若有组使用 `xr2:uid`，各组必须都有且互异 |
| [组内集合 §2.6.8](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b52ae477-f11f-45c1-8327-2089fb9da4c4) | 至少一个 `x14:sparkline` |
| [单条 §2.6.9](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6b28a993-e0fd-451d-860e-35097c6baa77) | 先写可选的数据源 `xm:f`，再写必需的 `xm:sqref`。目标只能是一个引用中的一个单元格 |
| [目标 §2.6.147](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/cb63a590-70ec-4573-9e14-4197ffd2f991) | `xm:sqref` 的 `edited`、`split`、`adjusted` 和 `adjust` 均为可选布尔属性。若 `adjusted` 为真，`adjust` 必须为真 |

组与单条的公式使用单表区域时，区域须在同一行或同一列。线宽范围为 0 至 1584 磅，默认 0.75。只有对应的轴界限类型为 `custom` 时才能写 `manualMin` 或 `manualMax`。按组定义，图形类型（[§2.7.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/9453fe6b-b081-4f99-b5bf-ce00a1b8dbf3)）默认为 `line`，空值显示方式（[§2.7.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/178769d7-f69f-4998-9770-2fe5ab0b65c7)）默认为 `zero`，轴界限类型（[§2.7.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4e5a5da1-d7b3-4204-8cd6-ae51f1ec4e8d)）默认为 `individual`。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 原生折线与边界副本

[单组样张](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/sparkline-lines.xlsx) 由 AppleScript 在 Trend 工作表的 A1:D2 写入两行数据 `1, 2, -1, 4` 和 `3, 1, 4, 7`。用 Excel 的“插入 → 迷你图 → 折线图”指定数据区域 A1:D2，目标 E1:E2。保存后检查 `xl/worksheets/sheet1.xml`。

- 一组两条，`Trend!A1:D1` 对应 E1，`Trend!A2:D2` 对应 E2。组有 `xr2:uid` 和八种 RGB 颜色，写出 `displayEmptyCellsAs="gap"`，省略类型和线宽。重存后各组内的元素、属性与文本一致。
- 分别在五个副本中只设置一项属性，依次写入 `type="line"`、`displayEmptyCellsAs="zero"`、`lineWeight="0.75"`、`markers="0"` 和 `displayHidden="0"`。每次重存都省略了对应的显式默认值，其他组内信息保持一致。
- 第六个副本只删除 E2 的数据源公式。重存后 E2 目标仍在，公式仍缺失。
- 在第七个副本中把 E1 的目标改为 `<xm:sqref edited="1" split="0" adjusted="1" adjust="1">E1</xm:sqref>`。重存后只剩 `<xm:sqref>E1</xm:sqref>`。核对这四个属性的原始声明需要保留重存前的文件。

### 第三方输入与 Excel 重存

用 XlsxWriter 3.2.9 生成三组迷你图。[多组样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/sparkline-groups.xlsx) 取自 Excel 首次重存的结果。

| Report 目标 | 数据源 | 重存后的组属性 |
| --- | --- | --- |
| E1、E2 | `'Source Data'!A2:D2`、`'Source Data'!A3:D3` | 日期轴公式 `'Source Data'!A1:D1`，线宽 1.5，跨空值连线，显示标记与隐藏数据 |
| F1 | `Report!A1:D1` | `column`，自定义范围 −5 至 10，显示横轴，方向从右到左 |
| G1 | `Report!A2:D2` | `stacked`，上下界按组，标出高低点和首末点 |

原文件的组顺序为 G、F、E，均无 `xr2:uid`。首次重存后变为 E、F、G，并为各组补写不同的标识。脱敏后再次重存变为 G、F、E，标识随组保留。按目标匹配，除首次新增的标识外，各组内的元素、属性和文本一致。

### 复验方法

在装有 Excel 的 macOS 上，使用 Python 3.9 以上和 XlsxWriter 3.2.9，从仓库根目录运行 [比对脚本](probe-sparklines.py)。脚本先打印制样目录，在其中生成多组迷你图和边界样张。随后用[重存工具](../../../../.agents/skills/verify-ooxml-rule/scripts/excel-roundtrip.sh) 依次打开十份独立副本。每轮打印该次重存的目录和重存前后的组顺序。重存目录中保留 `before.xlsx` 和 `after.xlsx`。脚本按目标列表比较前后文件，忽略属性排列和上述已知差异。

```sh
python3 docs/research/xlsx/worksheet/probe-sparklines.py
```

## 未实测范围

以上结论限于原生创建和文件读写。Mac 版 AppleScript 字典中未找到对应的迷你图接口，未从对象模型读取属性。未逐次观察修复提示。未实测屏幕绘制、异常文件修复、Strict 原生写出、Windows 或 Web。
