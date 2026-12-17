# 形状几何与调整值

在这组 Excel for Mac 样张中，自定义形状的调整值计数为零，仍能用索引 1 修改第一个调整值。要检查实际保存的调整值，需查看形状的 `a:avLst`。

## 规范

核对 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §20.1.9、附录 A.4.1 和 Part 4 Transitional 的 DrawingML Main Schema。两套 Schema 的下列结构相同。DrawingML Main 的命名空间分别是 Strict 的 `http://purl.oclc.org/ooxml/drawingml/main` 和 Transitional 的 `http://schemas.openxmlformats.org/drawingml/2006/main`。

- `EG_Geometry` 在 `prstGeom` 与 `custGeom` 中二选一。预设形状要求 `prst`（§20.1.10.55 的 `ST_ShapeType`），可附 `avLst`。自定义形状依次允许 `avLst`、`gdLst`、`ahLst`、`cxnLst`、`rect` 各一次，最后必须有 `pathLst`。各列表都可以为空。
- `avLst` 和 `gdLst` 中的每个 `gd` 要求 `name` 和 `fmla`。前者为 token，后者为字符串。§20.1.10.1–2、§20.1.10.27–28 允许可调整坐标和角度引用导向值名称。按 §20.1.10.16 和 §20.1.10.3，坐标可用 −27273042329600 至 27273042316900 的整数或带单位的度量，角度整数为有符号 32 位值，以 1/60000 度为单位。
- `ahXY` 和 `ahPolar` 均要求一个 `pos`，可分别声明 X/Y 或半径/角度的引用和上下限。连接点 `cxn` 要求 `ang` 和一个 `pos`。`pos` 与路径中的 `pt` 均要求 `x`、`y`。文本矩形 `rect` 要求 `l`、`t`、`r`、`b`。
- `path` 的 `w`、`h` 是 0 至 27273042316900 的整数，默认值为零。填充模式默认为 `norm`，另有 `none`、`lighten`、`lightenLess`、`darken` 和 `darkenLess`。`stroke` 与 `extrusionOk` 默认为 true。见 §20.1.9.15–16、§20.1.10.37、§20.1.10.41。

每条路径的命令按文档顺序排列，Schema 允许零条命令。

| 命令 | 必需内容 |
| --- | --- |
| `moveTo`、`lnTo` | 一个 `pt` |
| `quadBezTo` | 一个控制点和一个终点 |
| `cubicBezTo` | 两个控制点和一个终点 |
| `arcTo` | 半径 `wR`、`hR`，起始角 `stAng` 和扫过角 `swAng` |
| `close` | 无子元素 |

## Excel for Mac 16.115.3（16.115.26112915）实测

使用[原绘图样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的独立副本。形状为 Sheet1 上的 Shape_1，初始大小 140 × 60 磅。对比保存前后 `xl/drawings/drawing1.xml` 中首个 `xdr:sp/xdr:spPr`。两份留存样张都只脱敏了工作簿路径和核心属性，脱敏后再用 Excel 打开副本并重存，两份文件的几何元素和属性分别保持一致。

### 原生写出

在 Excel 中将原矩形改为圆角矩形，得到[预设形状样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/rounded-rectangle.xlsx)。以下 AppleScript 片段中的 `targetBook` 指已按完整路径核对的副本。

```applescript
tell application "Microsoft Excel"
    set fig to shape "Shape_1" of worksheet "Sheet1" of targetBook
    set auto shape type of fig to autoshape rounded rectangle
    log {get shape type of fig, get connection site count of fig, get count of adjustments of fig}
    log (get adjustment_value of adjustment 1 of fig)
    set adjustment_value of adjustment 1 of fig to 0.4
    log (get adjustment_value of adjustment 1 of fig)
    save targetBook
end tell
```

Excel 报告 4 个连接点、1 个调整值。初始读数约 0.16667，设置后和重开后均约 0.4。输出为 `prst="roundRect"`，调整值为 `<a:gd name="adj" fmla="val 40000"/>`。另把输入 XML 预设为 `val 30000`，读数约 0.3，设为 0.4 后写出的调整值相同。

### 边界输入读取与重存

[自定义形状样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/drawing/custom-geometry.xlsx)中的三条路径来自合成输入。要复现输入，在该样张的副本中把 `adjX` 改回 `val 30000`，给第一条路径补上 `fill="norm" stroke="1" extrusionOk="1"`，给两个手柄分别补上 `minX="0"`、`minR="0"`。运行上面的脚本时去掉切换形状类型和首次读取调整值的两行。

Excel 报告自由形状、2 个连接点、0 个调整值。按索引设置成功，读回约 0.4。保存后 `adjX` 变为 `val 40000`，其余两个调整值、七条导向公式、两种手柄、两个连接点、文本矩形和路径命令仍在。再次重存后几何不变。其中 `3cd4` 为连接角引用，第三条路径的弧使用 `stAng="adjAng"` 与 `swAng="-5400000"`。

| 输入或操作 | 重存结果 |
| --- | --- |
| 仅保留第一条路径，省略所有可选列表和矩形 | 写出四个空列表和四边均为 0 的 `rect` |
| 第一条路径显式声明三项绘制默认值 | 三项均省略，保留宽 20000、高 12000 及六种命令 |
| 将第一条直线终点改为 `1mm`、`-0.5pt` | 写出 36000、−6350 |
| 手柄下限为零 | 省略 `minX`、`minR`，保留 `minAng="0"` |
| 只保留后两条路径，将形状改为 175 × 90 磅 | `xfrm/ext` 变为 2222500 × 1143000，路径仍用导向值引用 |

### openpyxl 3.1.3 重存

用 openpyxl 3.1.3 的 `load_workbook` 读取上述自定义形状文件并直接 `save` 到另一文件。库发出 DrawingML 支持不完整的警告。此例的输出包中整个绘图 Part 消失，Excel 重新打开时工作表形状数为零。此结果只适用于这份包含形状、图表和图片的组合样张。

## 未实测范围

自定义路径来自合成输入。未实测从空白工作表原生绘制自由形状、Windows 与网页版 Excel、Excel 原生 Strict 文件、图表内自定义几何、路径渲染及损坏文件修复。
