# DrawingML 主题

主题 Part 依次声明配色方案、字体方案和格式方案，主题覆盖部件可只声明其中一部分，也可全部省略。Excel for Mac 重存时保留了普通图表单独关联的配色方案，工作簿主题未变。格式方案中的线宽不一定递增，例如 Crop 主题的第二条线比第三条更宽。

## 规范

依据 [ECMA-376 第四版](https://ecma-international.org/wp-content/uploads/ECMA-376_4th_edition_december_2012.zip) Part 1 §14.2.7（Theme Part）、§20.1.6.9（`CT_OfficeStyleSheet`）、§20.1.6.10（`CT_BaseStyles`）、§20.1.6.2（`CT_ColorScheme`）、§20.1.4.1.18（`CT_FontScheme`）、§20.1.4.1.14（`CT_StyleMatrix`）与 §20.1.2.3（`EG_ColorChoice` / `EG_ColorTransform`）：

- **命名空间与关系**：
  - 工作簿 `xl/_rels/workbook.xml.rels` 中关系类型为 `theme`：Transitional 为 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme`；Strict 为 `http://purl.oclc.org/ooxml/officeDocument/relationships/theme`。
  - 根元素 `<a:theme>` 命名空间：Transitional 为 `http://schemas.openxmlformats.org/drawingml/2006/main`；Strict 为 `http://purl.oclc.org/ooxml/drawingml/main`。
- **`CT_OfficeStyleSheet` 必填与顺序约束**：
  - 子元素严格按序：`themeElements`（必填）→ `objectDefaults?` → `extraClrSchemeLst?` → `custClrLst?` → `extLst?`。
  - `themeElements` 必填，按序包含 `clrScheme` → `fontScheme` → `fmtScheme` → `extLst?`。
  - `clrScheme` 必须按序声明 12 个颜色槽位：`dk1`、`lt1`、`dk2`、`lt2`、`accent1`..`accent6`、`hlink`、`folHlink`。
  - `fontScheme` 必须包含 `majorFont` 与 `minorFont`，各自按序包含必填 `latin`、`ea`、`cs` 及 0..n 个 `<a:font script="..." typeface="..."/>`。
  - `fmtScheme` 的 `name` 可省略，四个列表 `fillStyleLst`、`lnStyleLst`、`effectStyleLst`、`bgFillStyleLst` 依次各出现一次。Part 1 §20.1.4.1.7、.11–14、.21 描述了三档样式；Part 1 和 Part 4 的 `dml-main.xsd` 对每个列表均规定 `minOccurs="3"` 和 `maxOccurs="unbounded"`。
  - 两个填充列表均使用 `EG_FillProperties`，每项为 `noFill`、`solidFill`、`gradFill`、`blipFill`、`pattFill` 或 `grpFill`（§20.1.8、附录 A.4.1）。线条列表包含 `ln`，其可选线宽 `w` 为 0–20116800 EMU（§20.1.2.2.24、§20.1.10.35）。效果列表包含 `effectStyle`。
  - 每个 `effectStyle` 必须先声明一个 `effectLst` 或 `effectDag`，随后依次允许一个 `scene3d` 和一个 `sp3d`，两者均可省略。效果图和效果列表见 Part 1 §20.1.8.25–26。
- **Strict 与 Transitional 百分比差异**：
  - Transitional 中 `ST_*Percentage` 为 `ST_*PercentageDecimal`（1/1000 百分点整数，如 `50000`）与 `s:ST_*Percentage`（带 `%` 字符串，如 `"50%"`）的联合；
  - Strict 中 `ST_*Percentage` 移除整数形式，仅允许带 `%` 字符串。

按 Part 1 §20.1.6.7、附录 A.4.1 和 Part 4 的 `dml-main.xsd`，两种变体的 `objectDefaults` 都依次允许可选的 `spDef`、`lnDef`、`txDef` 与 `extLst`，各至多一次。三种定义均须依次包含 `spPr`、`bodyPr`、`lstStyle`，随后可各有一个 `style` 与 `extLst`。

## Excel for Mac 16.115.3（16.115.26112915，简体中文）实测

### 原生写出

[工作表与图表工作表样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/sheets-and-chart-tabs.xlsx)内置 Excel 默认写出的 `xl/theme/theme1.xml`：

- 根元素为 `<a:theme name="Office 主题​​">`（随系统语言本地化）；`clrScheme name="Office"` 中 `dk1`/`lt1` 采用 `<a:sysClr val="windowText" lastClr="000000"/>` 与 `<a:sysClr val="window" lastClr="FFFFFF"/>`，其余 10 个槽位采用 `<a:srgbClr val="RRGGBB"/>`（Office 2023+ 新默认配色，如 `accent1="156082"` 等）。
- `fontScheme name="Office"` 中 `majorFont.latin` 为 `Aptos Display`（带 20 位十六进制 `panose="02110004020202020204"`），`minorFont.latin` 为 `Aptos Narrow`，`<a:ea typeface=""/>` 与 `<a:cs typeface=""/>` 为空字符串，并附带 49 条按书写系统区分的 `<a:font script="..." typeface="..."/>`（如 `Hans` → `等线 Light` / `等线`）。
- `fmtScheme name="Office"` 包含 3 项 `fillStyleLst`、3 项 `lnStyleLst`、3 项 `effectStyleLst` 与 3 项 `bgFillStyleLst`，内部颜色变换采用 Transitional 整数形式（如 `<a:lumMod val="110000"/>`、`<a:tint val="67000"/>`）。
- 根下还包含 `<a:objectDefaults>`、空 `<a:extraClrSchemeLst/>` 与 `<a:extLst>`（含 `thm15:themeFamily` 扩展）。

工作簿样式表对主题颜色、字体方案与默认主题版本的解析实测见[主题与颜色解析](../xlsx/styles/theme-resolution.md)。

在上述母本的两个独立副本上用 AppleScript 的 `apply theme` 分别应用 Excel 附带的 Crop 和 Organic 主题。三个文件的列表均为三项。下表按文件中的顺序列出线宽和填充。

| 主题 | 线宽（EMU） | 普通填充 | 背景填充 |
| --- | --- | --- | --- |
| Office（母本） | 12700、19050、25400 | 纯色、渐变、渐变 | 纯色、纯色、渐变 |
| [Crop 样张](../../../packages/xlsx/tests/fixtures/excel-native/workbook/theme-crop.xlsx) | 6350、34925、19050 | 纯色、渐变、渐变 | 纯色、纯色、渐变 |
| Organic | 9525、15875、25400 | 纯色、渐变、图片 | 纯色、渐变、图片 |

Crop 三条线均声明 `algn="in"`，填充颜色为 `phClr`。第二项背景填充在 `phClr` 上依次声明 `<a:tint val="95000"/>` 和 `<a:satMod val="170000"/>`。Organic 的两处图片填充分别通过 `r:embed` 引用 `rId1` 和 `rId2`，前者平铺，后者拉伸。

### 边界输入读取与重存

分别用 Excel 重存母本和脱敏后的 Crop、Organic 主题副本，三份 `xl/theme/theme1.xml` 均与各自重存前逐字节一致。

在[绘图母本](../../../packages/xlsx/tests/fixtures/excel-native/drawing/shapes-chart-picture.xlsx)中，前两项效果样式都是空的 `effectLst`，第三项包含黑色外阴影，`dist="19050"`，颜色变换为 `alpha val="63000"`。通过 AppleScript 在独立副本上分别应用 Depth 和 Office 2013 - 2022 Theme，主题名称改变，三项效果样式与母本相同。脱敏重存后，两份 `xl/theme/theme1.xml` 各自逐字节不变。

对母本分别做下表中的单项修改。每组再复制一份，仅移除工作簿的 `workbookPr@defaultThemeVersion`。保留原值 `202300` 时，三组重存结果都恢复为母本的效果列表。省略版本时，重存结果如下。

| 合成输入 | 省略默认主题版本后的重存结果 |
| --- | --- |
| 在末尾追加一项空效果列表 | 保留第四项 |
| 把首项的空列表换成 `<a:effectDag/>` | 保留效果图，写出 `name=""` 与子元素 `<a:effect ref="fillLine"/>` |
| 在首项中加入发光和柔化边缘 | 保留 `glow rad="57150"`、颜色 `srgbClr val="0C2238"` 和 `softEdge rad="31750"` |

[四项效果样张](../../../packages/xlsx/tests/fixtures/excel-resaved/workbook/theme-effects.xlsx)合并了这些输入。移除默认主题版本后，首项设置发光和柔化边缘，第二项改为空效果图，第三项保留外阴影，第四项使用空列表。Excel 补写效果图的名称和引用。脱敏后再次重存，主题 XML 逐字节不变。

[默认主题版本 124226 的重存件](../../../packages/xlsx/tests/fixtures/excel-resaved/styles/theme-version-124226.xlsx)三项都含外阴影，`dist` 依次为 20000、23000、23000。第三项还在效果列表后依次声明 `scene3d` 和 `sp3d`。再次重存，主题 XML 逐字节不变。

## PowerPoint for Mac 16.115.3（16.115.26112915，简体中文）实测

### 主题对象默认值

[基本列表](../../../packages/pptx/tests/fixtures/powerpoint-native/common-slide/basic-list.pptx) 的 `ppt/theme/theme1.xml` 中，`objectDefaults` 只含 `lnDef`。前三个必填子元素均为空，`style` 下的线条、填充、效果和字体引用索引分别为 `2`、`0`、`1` 和 `minor`。

分别复制这份 Transitional 文件，只替换该主题中的 `objectDefaults`。三份均无提示打开。重存后解包检查同一路径。

| 输入 | 重存结果 |
| --- | --- |
| 删除整个容器 | 补出空容器 |
| 空容器 | 仍为空容器 |
| 仅写入 `spDef` 和 `txDef`，均含三个必填子元素。前者的 `spPr` 含 `noFill`，后者的 `bodyPr` 设 `rot="60000"`，其余子元素为空 | 保留两种定义、无填充声明和旋转值，未补写 `lnDef` 或 `style` |

未实测 PowerPoint 对 Strict、缺少必填子元素或定义乱序的处理。

## 主题覆盖部件

ECMA-376 第四版 Part 1 §14.2.8、§20.1.6.12 与 Part 1、Part 4 的 `dml-main.xsd` 定义了 `a:themeOverride`。其类型 `CT_BaseStylesOverride` 依次允许 `a:clrScheme`、`a:fontScheme`、`a:fmtScheme` 各零到一次。根不含 `a:themeElements` 包装或 `a:extLst`。内容类型为 `application/vnd.openxmlformats-officedocument.themeOverride+xml`。§14.2.8 规定演示文稿的幻灯片、备注页和幻灯片版式可分别通过隐式关系指向至多一个包内主题覆盖部件。

图表作为关系来源时，规范与 Excel 重存结果不一致。第四版 Part 1 §14.2.1 列出的普通图表出向关系不包括主题覆盖，`dml-main.xsd` 仅约束目标 XML 的结构。[图表关系对照](../pptx/chart-relationships.md#图表的主题覆盖)记录了普通图表和扩展图表的公开接口及演示文稿中的文件实例。主题覆盖关系类型在 Transitional 中为 `http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride`，在 Strict 中为 `http://purl.oclc.org/ooxml/officeDocument/relationships/themeOverride`。

### 架构验证

从[演示文稿样张](../../../packages/pptx/tests/fixtures/powerpoint-native/presentation/slides-and-size.pptx)的 `ppt/theme/theme1.xml` 复制 `a:clrScheme`，把 `a:accent1` 的 sRGB 值从 `156082` 改成 `1CADE4`。将配色方案直接放在 `a:themeOverride` 下，前缀 `a` 分别绑定到 Strict 和 Transitional 的主命名空间。用 lxml 6.1.1 和 libxml2 2.14.6 按对应版本的 `dml-main.xsd` 验证。两版均接受单个配色方案和空根，均拒绝连续两份配色方案。此次仅验证 XML 架构。仓库中的 18 份 PPTX 样张均未找到主题覆盖关系。PowerPoint 打开其他测试副本时超时，无法访问其窗口确认状态，未实测主题覆盖的原生写出或重存。

## Excel for Mac 16.118.1（16.118.26121929）实测

### 普通图表主题覆盖的边界输入读取与重存

以[四张普通图表的原生工作簿](../../../packages/xlsx/tests/fixtures/excel-native/drawing/charts.xlsx)为母本，构造以下合成输入。

1. 从 `xl/theme/theme1.xml` 复制 `a:clrScheme`，将副本中的 `a:accent1/a:srgbClr/@val` 从 `156082` 改为 `1CADE4`。以该方案为 `a:themeOverride` 的唯一子元素，写入 `xl/theme/themeOverride1.xml`。
2. 在 `[Content_Types].xml` 中为该部件添加 `Override`，内容类型为 `application/vnd.openxmlformats-officedocument.themeOverride+xml`。
3. 在 `xl/charts/_rels/chart1.xml.rels` 添加上述 Transitional 主题覆盖关系，目标为 `../theme/themeOverride1.xml`。

Excel 打开时未提示修复。重存后，第一张图表的关系及其目标部件均保留，覆盖方案中的 `accent1` 仍为 `1CADE4`，工作簿的 `xl/theme/theme1.xml` 未变。

## 未实测范围

图表主题覆盖仅核对了上述合成输入的打开和重存。Windows Excel、Excel for the Web、Strict 关系 URI 重存、ChartEx 主题覆盖重存及颜色的实际渲染效果均未实测。

未在 Windows Excel 或 Excel for the Web 实测，也未实测超过三项的填充/线条/背景填充样式列表重存。效果样式的重存仅覆盖上表所述变体、组合样张与列出的主题。以下分支仅核对 ECMA-376 Part 1 §20.1 XSD，未在 Excel for Mac 中独立触发保存验证。

- Strict 命名空间（`http://purl.oclc.org/ooxml/drawingml/main`）与带 `%` 后缀百分比字面量的原生保存输出；
- `scrgbClr`、`hslClr`、`prstClr` 颜色变体及除 `tint`/`shade`/`alpha`/`lumMod`/`satMod` 外的其余颜色变换；
- 非空 `<a:extraClrSchemeLst>`（含 `<a:clrMap>`）与 `<a:custClrLst>`；
- 主题字体的 `pitchFamily` 与 `charset` 显式属性。形状中的同类属性见[绘图文本的字体声明](main/text-fonts.md)。
