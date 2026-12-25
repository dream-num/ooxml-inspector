# 迷你图的源公式、单格目标和重存顺序

在下述 Mac Excel 样张中，保存前后的组序号不能稳定标识同一组。检查单个文件时保留原顺序，比较两个文件时可按每组的目标单元格列表匹配。此方法要求每组的目标列表唯一，且组内顺序保持不变。重存会清除目标跟踪标记，但非自定义轴上的手动界限仍可保留。

多组共用同一标识的副本无修复提示，重存保留重复值。只删除一组的标识时，重存会补写标识。

## 规范

[MS-XLSX §2.2.4.12](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/07d607af-5618-4ca2-b683-6a78dc0d9627) 将工作表 `extLst/ext` 下的 `x14:sparklineGroups` 对应到 URI `{05C60535-1F16-4fd2-B633-F4F36F0B64E0}`。

| 位置 | 约束 |
| --- | --- |
| [组集合 §2.6.6](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4901b440-dd3b-4798-b0ca-fbf9ecaace52) | 至少一个 `x14:sparklineGroup` |
| [组 §2.6.7](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/331c1ecb-e49d-4cd0-843d-3ae189dc8a88) | 依次可有系列、负值、轴、标记、首点、末点、最高点和最低点颜色，颜色不得写 `auto`。其后是可选的日期轴 `xm:f` 和必需的 `x14:sparklines`。正文要求有组使用 `xr2:uid` 时各组必须都有且互异，XSD 为可选属性，未设唯一键 |
| [组内集合 §2.6.8](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/b52ae477-f11f-45c1-8327-2089fb9da4c4) | 至少一个 `x14:sparkline` |
| [单条 §2.6.9](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/6b28a993-e0fd-451d-860e-35097c6baa77) | 先写可选的数据源 `xm:f`，再写必需的 `xm:sqref`。目标只能是一个引用中的一个单元格 |
| [目标 §2.6.147](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/cb63a590-70ec-4573-9e14-4197ffd2f991) | `xm:sqref` 的 `edited`、`split`、`adjusted` 和 `adjust` 均为可选布尔属性。正文要求 `adjusted` 为真时 `adjust` 也为真，XSD 未绑定两者 |

组与单条的公式使用单表区域时，区域须在同一行或同一列。线宽范围为 0 至 1584 磅，默认 0.75。正文仅允许在对应轴类型为 `custom` 时写 `manualMin` 或 `manualMax`，XSD 将界限和线宽分别定义为可选 `double`。按组定义，图形类型（[§2.7.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/9453fe6b-b081-4f99-b5bf-ce00a1b8dbf3)）默认为 `line`，空值显示方式（[§2.7.3](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/178769d7-f69f-4998-9770-2fe5ab0b65c7)）默认为 `zero`，轴界限类型（[§2.7.4](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/4e5a5da1-d7b3-4204-8cd6-ae51f1ec4e8d)）默认为 `individual`。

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

## Excel for Mac 16.118.1（16.118.26121929，简体中文）实测

### 目标区域与迷你图属性

对下列原生工作表分别制作独立副本。先给目标 `xm:sqref` 添加 `adjusted="1"`，再以该副本为对照，另做一份增加 `adjust="0"`。六次打开均无修复提示，重存后均保留原区域文本、删除新增属性。§2.6.147 的 XSD 将两项分别定义为可选布尔属性，正文另有依赖条件。

| 样张与修改位置 | 打开后的读数 |
| --- | --- |
| [折线迷你图](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/sparkline-lines.xlsx) 的 `sheet1.xml`，E1 | 源数据 A1 为 1 |
| [跨表验证](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/cross-sheet-validation.xlsx) 的 `sheet2.xml`，B2:B4 | B2 仍为序列，来源为 `='Source Data'!$A$1:$A$3` |
| [跨表色阶](../../../../packages/xlsx/tests/fixtures/excel-native/worksheet/x14-color-scales.xlsx) 的 `sheet1.xml`，D1:D5 | D1 的条件格式计数为 1 |

在折线样张的独立副本中修改 `x14:sparklineGroup` 的属性，打开成功时 A1 均为 1。AppleScript 未提供迷你图属性读数，以下取自重存 XML。

- 分别添加 `manualMin="1"`、`manualMax="100"`，对应轴类型仍省略。以这两份文件为对照，各复制两份，将对应的 `minAxisType` 或 `maxAxisType` 分别设为 `group` 和 `individual`。六次均无提示，重存保留手动界限和显式的 `group`，省略默认的 `individual`。未实测这些界限是否参与绘制。
- `lineWeight="1584"` 无提示，重存仍为 1584。分别改为 −1、1584.1 或 1585 时均提示恢复，选择“否”，无读数和重存文件。

### 多组使用相同标识

[公开问题 #352](https://github.com/dream-num/ooxml-inspector/issues/352) 将文件来源标为 Microsoft Excel，附件的 `docProps/app.xml` 也声明 `Application` 为 Microsoft Excel。原文件在首张工作表的六个 `x14:sparklineGroup` 上写入同一 `xr2:uid`。解包核对六个值均为 `{A98FF5F8-AE60-43B5-8001-AD89004F45D3}`。报告记录 Excel 无修复提示。外部附件仅做静态检查，未在本机直接重存。

在前述[多组样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/worksheet/sparkline-groups.xlsx)的 `xl/worksheets/sheet1.xml` 中，单独把 F1 组的标识改成与 E1、E2 组相同。另做一份副本，仅删除 F1 组标识。两个副本均无修复提示，Report!A1 均读到 3。重存后组顺序均从 E、F、G 变为 G、F、E。按目标匹配，第一份的 E、F 两组仍共用标识，第二份的 F 组补写了与 E、G 两组均不同的标识。未从对象模型读取组标识。

## 未实测范围

以上结论限于原生创建和文件读写。Mac 版 AppleScript 字典中未找到对应的迷你图接口，未从对象模型读取属性。16.115.3 的批量重存未逐次观察修复提示。未实测通过原生操作创建重复标识、屏幕绘制、接受修复后的写出、Strict 原生写出、Windows 或 Web。
