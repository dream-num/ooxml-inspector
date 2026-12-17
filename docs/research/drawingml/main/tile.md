# 图片填充中的平铺模式

Excel 对象模型可能对空的 `a:tile` 和省略填充模式给出相同的读数。要检查文件是否声明了平铺，需同时查看元素、属性和命名空间。

## 规范

根据 ECMA-376 第四版 Part 1 §20.1.8.14、§20.1.8.58 及附录 A.4.1，`CT_BlipFillProperties` 依次允许 `blip`、`srcRect` 和一个填充模式，各自均可省略。填充模式在 `tile` 与 `stretch` 中二选一。即使父元素是工作表图片的 `xdr:blipFill`，平铺元素仍属于 DrawingML Main。其命名空间为 Transitional 的 `http://schemas.openxmlformats.org/drawingml/2006/main` 或 Strict 的 `http://purl.oclc.org/ooxml/drawingml/main`。

`CT_TileInfoProperties` 没有子元素。以下属性均可省略，两套 Schema 都未给该类型声明属性默认值。

| 属性 | 含义与类型 |
| --- | --- |
| `tx`、`ty` | 对齐后的额外偏移。§20.1.10.16 的 `ST_Coordinate` 可用 EMU 整数，范围为 −27273042329600 至 27273042316900，或带 mm、cm、in、pt、pc、pi 单位的度量 |
| `sx`、`sy` | 水平和垂直缩放。§20.1.10.40 的 `ST_Percentage` 在 Strict 中需要百分号，Part 4 Transitional 还接受千分之一百分点的有符号整数 |
| `algn` | 缩放后、偏移前的首块对齐方向。§20.1.10.52 的 `ST_RectAlignment` 允许 tl、t、tr、l、ctr、r、bl、b、br |
| `flip` | 平铺时的翻转方向。§20.1.10.85 的 `ST_TileFlipMode` 允许 none、x、y、xy |

[MS-OI29500 §2.1.1284](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/c0c046ec-a61d-405d-88fe-74d8487a37d7) 另列出 Office 合并填充属性时使用的基础值，包括左上对齐、无翻转、横纵缩放 100% 和零偏移。

## Excel for Mac 16.115.3（16.115.26112915）实测

### 脚本设置和读数

使用[绘图样张](../../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)的独立副本。对形状 Shape_1 的填充执行 `preset textured fmt preset texture texture canvas`，保存后的平铺属性为 `tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"`。重新打开，执行以下 AppleScript 片段。

```applescript
tell application "Microsoft Excel"
    set sh to worksheet "Sheet1" of targetBook
    set fmt to fill format of shape "Shape_1" of sh
    set texture tile of fmt to true
    set texture horizontal scale of fmt to 0.625
    set texture vertical scale of fmt to 1.25
    set texture alignment of fmt to texture bottom right
    set texture offset X of fmt to 3.5
    set texture offset Y of fmt to -2
    log {get texture tile of fmt, get texture alignment of fmt}
    log {get texture horizontal scale of fmt, get texture vertical scale of fmt}
    log {get texture offset X of fmt, get texture offset Y of fmt}
end tell
```

保存后得到 `tx="44450" ty="-25400" sx="62500" sy="125000" flip="none" algn="br"`，再次打开时读数与设置相符。用相同命令把形状上的拉伸图片改成平铺，Excel 写出的 `flip` 为 `xy`。两次脚本均未设置翻转。把后者的 `texture tile` 改为 false 后，文件变为 `a:stretch`。

### 形状、图片和图表共用同一图片

[组合样张](../../../../packages/xlsx/tests/fixtures/excel-resaved/drawing/picture-tiling.xlsx)只使用原绘图样张中的 1×1 PNG。先给形状的 `xdr:spPr` 加入引用该图片的 `a:blipFill` 与 `a:stretch`。另在图片及图表背景中直接写入以下平铺参数，并从图表 Part 单独建立图片关系。用 Excel 打开，对形状执行上面的脚本，保存并脱敏，再次打开重存。三个位置的平铺属性均保留。

| 位置 | tx、ty | sx、sy | flip、algn |
| --- | --- | --- | --- |
| 形状的 `xdr:spPr/a:blipFill` | 44450、−25400 | 62500、125000 | xy、br |
| 图片的 `xdr:blipFill` | 12700、−25400 | 80000、150000 | x、tr |
| 图表的 `c:chartSpace/c:spPr/a:blipFill` | −12700、0 | 50000、200000 | y、ctr |

直接对图片 Logo 设置平铺时报错 −10006，读取其填充对象的平铺参数返回 missing value。用 `user textured` 加载独立 PNG 时返回 −50。上述两个失败的副本均未保存。图片和图表的验证依据是重存后的 XML，未核实界面显示效果。

### 边界输入读取与重存

各组独立替换形状的平铺节点，用 AppleScript 读取属性并在 Excel 中保存。

| 输入 | 对象读数或重存结果 |
| --- | --- |
| 分别省略填充模式、写入 `<a:tile/>` | 对象都报告平铺开启、左上对齐、缩放 1 和零偏移。重存后各自保持省略或空元素 |
| 只写 `sx="75000" flip="x"` | 读到横纵缩放 0.75 和 1，重存仍只含这两项声明 |
| `tx="3.5pt" ty="-2pt" sx="62.5%" sy="125%" flip="xy" algn="ctr"` | 重存偏移为 44450、−25400，比例为 62500、125000，翻转和对齐不变 |
| `tx="1mm" ty="-0.25in"` | 重存偏移为 36000、−228600 |
| `sx="12.3456%" sy="50.6789%"` | 重存变为 12345、50678，丢失更小数位 |
| 分别写入 `sx="0"` 和 `sx="-20000"` | 读到 0 和约 −0.2，重存保留原整数 |

规则状态：Excel 重存截断 `sx`/`sy` 的千分之一百分点以下小数位，且对象模型对空 `<a:tile/>` 与省略填充模式返回相同读数，属于**规范声明与 Excel 重存/对象模型行为不一致**，涉及精度保留与省略语义取舍时需维护者确认。

### 第三方重存

用 openpyxl 3.1.3 的 `load_workbook` 和 `save` 重存组合样张。输出中形状消失，图表背景的平铺丢失。图片的 `tile` 处于 SpreadsheetDrawing 命名空间，同级另有 DrawingML Main 的 `stretch`。Excel 再打开时对象列表只有图表和 Logo，保存后图片只保留 `a:stretch`。

## 未实测范围

Windows、Web、原生 Strict 输出、视觉翻转方向、缩放为零或负数时的渲染和损坏文件修复均未实测。
