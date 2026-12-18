# `@ooxml-inspector/drawingml` 模块设计

`@ooxml-inspector/drawingml` 是供格式层（`@ooxml-inspector/xlsx`、`@ooxml-inspector/pptx` 及后续 `docx`）复用的内部共享包，按命名空间分别处理 **DrawingML Main（`a:`，§20.1）**、**DrawingML Chart（`c:`，§21.2）**、**图表样式与配色（`cs:`，MS-ODRAWXML §5.15）** 与 **ChartEx（`cx:`，MS-ODRAWXML §5.22）**。终端用户通过格式包或 `ooxml-inspector` 访问，不直接依赖本包。

- 整体架构与分层边界：[architecture.md](./architecture.md)
- 规范术语：[CONTEXT.md](../../CONTEXT.md)
- 规范调研与实测档案：`docs/research/drawingml/`

## 1. 职责与包边界

| 归属 `@ooxml-inspector/drawingml` | 留在对应格式包（如 `@ooxml-inspector/xlsx`） |
| --- | --- |
| 独立 DrawingML Part 解析：`parseThemePart()`（`a:theme`）、`parseChartPart()`（`c:chartSpace`）、`parseChartExPart()`（`cx:chartSpace`）、`parseChartStylePart()`（`cs:chartStyle`）、`parseChartColorStylePart()`（`cs:colorStyle`） | 各格式专属宿主与锚点：`xdr:wsDr`（Excel）、`wp:`（Word）、`p:`（PPT） |
| 宿主无关的 `a:` 子树流式读取器：`readDrawingColor`、`xfrm`、`spPr`、`blipFill`、`txBody` 等 | 格式专属映射与 Facade：Excel `StyleColor.theme` 0–11 映射、主题色计算 |
| 错误类型 `DrawingMlError`（`INVALID_THEME` / `INVALID_DRAWING` / `INVALID_CHART`） | 格式包按需重导出返回值涉及的纯数据类型与 `DrawingMlError` |

依赖方向严格单向：`@ooxml-inspector/drawingml` 仅依赖 `@ooxml-inspector/xml` 与 `@ooxml-inspector/opc`，不含任何 SpreadsheetML / WordprocessingML / PresentationML 业务概念。

## 2. 命名空间与 Strict / Transitional 兼容

- **DrawingML Main（`a:`）**：
  - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/main`
  - Strict：`http://purl.oclc.org/ooxml/drawingml/main`
- **DrawingML Chart（`c:`）**：
  - Transitional：`http://schemas.openxmlformats.org/drawingml/2006/chart`
  - Strict：`http://purl.oclc.org/ooxml/drawingml/chart`
- **百分比词法（`ST_*Percentage`）**：
  - Transitional 接受 1/1000 百分点整数（如 `50000`）与带 `%` 字面量（如 `"50%"`）；
  - Strict 仅接受带 `%` 的 `s:ST_*Percentage` 字面量；
  - 内存中统一按十进制精确左移三位折算为千分之一百分点数值（`100000 === 100%`，如 `"12.3456%"` 无损保留为 `12345.6`）。

## 3. 已落地公开契约（面向格式包）

- 命名空间常量：`DRAWINGML_MAIN_NS`、`DRAWINGML_MAIN_STRICT_NS`、`DRAWINGML_CHART_NS`、`DRAWINGML_CHART_STRICT_NS` 与基础接口 `DrawingMlPartModel`、`DrawingMlError`（`DrawingMlErrorCode` / `DrawingMlErrorOptions`）、`UnknownDrawingExtension`、`DrawingExtension`。

### 3.1 颜色基元（`src/main/color.ts`）

- `DrawingColor`：`srgbClr`、`scrgbClr`、`hslClr`、`sysClr`、`schemeClr`、`prstClr` 6 种 `EG_ColorChoice` 忠实联合类型，各自携带 `transforms: readonly DrawingColorTransform[]`（覆盖全部 28 种 `EG_ColorTransform`）。
- `readDrawingColor(r, dmlNs, parentName, errorCode, partPath)` / `readDrawingColorElement(r, tag, dmlNs, errorCode, partPath)` / `isDrawingColorTag(tag, dmlNs)`。

### 3.2 主题 Part（`src/main/theme.ts`）

- `parseThemePart(part: Part): ThemePart`
- `ThemePart`（实现 `DrawingMlPartModel`，提供 `path`、`rawPart` 与懒解析缓存的 `xmlDocument()`）：
  - `name: string | undefined`
  - `themeElements: ThemeElements`（`clrScheme: ColorScheme`、`fontScheme: ThemeFontScheme`、`fmtScheme: ThemeFormatScheme`）
  - `extraClrSchemeLst: readonly ExtraColorScheme[]`
  - `custClrLst: readonly CustomColor[]`
  - `extLst: readonly ThemeExtension[]` 按文件顺序返回，未声明或列表为空时返回 `[]`。每个 `a:ext` 必须声明 `uri`，显式空串合法。
    - `themeFamily` 返回 `ThemeFamilyExtension`。按[规范和样张](../research/drawingml/theme-family.md)识别两种 URI。命名空间地址精确匹配，GUID 形式忽略大小写并保留原大小写。每个命中项要求恰有一个 `thm15:themeFamily`。缺少必填属性、`id` 或 `vid` 不符合 `ST_Guid`、子元素结构错误均抛出 `INVALID_THEME`。`name` 保留原字符串，与根名称和字体、配色方案名称独立。只在主题根识别家族，家族自身可选的 `thm15:extLst` 沿用 `readonly DrawingExtension[]`。
    - 其他 URI 对应 `UnknownDrawingExtension`，`type` 为 `unknown`，`node` 保留完整的 `a:ext`。
- 严格校验 `CT_OfficeStyleSheet`、`CT_BaseStyles`、`CT_ColorScheme`（12 色槽位顺序必填）、`CT_FontScheme`、`CT_FontCollection`（`latin`/`ea`/`cs` 必填与 `font*`）及 `CT_StyleMatrix`（4 类样式列表各至少 3 项）。

`ThemeFormatScheme` 按文档顺序保留 `fillStyleLst`、`lnStyleLst`、`effectStyleLst` 和 `bgFillStyleLst`。两组填充复用 `DrawingFill`，线条复用 `DrawingLineProperties`，首次加载主题时接受相应的局部校验；样式索引和占位色 `phClr` 的解析留给上层，见[主题样式矩阵实测](../research/drawingml/theme.md#原生写出)。`effectStyleLst` 按声明顺序保留每个 `ThemeEffectStyle`，包括重复项和空效果列表；[Excel 重存样张](../research/drawingml/theme.md#边界输入读取与重存)中可以有第四项，因此只检查至少三项。每项的 `type` 区分 `effectLst` 与 `effectDag`，前者用第 3.3 节的 `DrawingEffectList` 读取效果，后者保留分支标识，两种分支均可带有第 3.3 节的 `scene3d` 和 `sp3d`；读取器校验各元素的顺序与次数，效果图的内容从主题的 `xmlDocument()` 查看。

### 3.3 通用图形、图片与文本框读取器（`src/main/geometry.ts`、`shape-geometry.ts`、`non-visual.ts`、`non-visual-locks.ts`、`hyperlink.ts`、`blip.ts`、`blip-effects.ts`、`shape-style.ts`、`effects.ts`、`scene3d.ts`、`shape3d.ts`、`text-body-properties.ts`、`shape-props.ts`、`text-body.ts`、`text-bullet.ts`、`text-font.ts`）

- 几何与变换：`DrawingCoordinate`、`DrawingPoint2D`、`DrawingSize2D`、`DrawingTransform2D`、`DrawingGroupTransform2D`、`DrawingRelativeRect` 及 `parseDrawingCoordinate` / `parsePositiveCoordinate` / `readDrawingPoint2D` / `readDrawingSize2D` / `readDrawingTransform2D` / `readDrawingGroupTransform2D` / `readDrawingRelativeRect`。
- 自定义几何：`DrawingCustomGeometry`、`DrawingGeomGuide`、`DrawingAdjustHandle`、`DrawingConnectionSite`、`DrawingAdjPoint2D`、`DrawingPath2D`、`DrawingPathCommand`。
- 非视觉属性与视觉属性：`DrawingNonVisualProps`、`DrawingFill`、`DrawingGradientShade`、`DrawingGradientStop`、`DrawingBlip`、`DrawingStretchInfo`、`DrawingTileInfo`、`DrawingBlipFill`、`DrawingLineProperties`、`DrawingLineDash`、`DrawingDashStop`、`DrawingLineJoin`、`DrawingLineEndProperties`、`DrawingPresetGeometry`、`DrawingShapeProperties`、`DrawingGroupShapeProperties`、`DrawingEffectList`、`DrawingGlow`、`DrawingOuterShadow`、`DrawingSoftEdge` 及对应 `read*` 流式读取器。
- 样式引用：`DrawingShapeStyle`、`DrawingStyleMatrixReference`、`DrawingFontReference`。
- 文本框：`DrawingTextBody`、`DrawingTextAutofit`、`DrawingTextBodyPr`、`DrawingTextListStyle`、`DrawingTextParagraph`、`DrawingTextParagraphPr`、`DrawingTextSpacing`、`DrawingTextTabStop`、`DrawingTextRun`、`DrawingTextRunPr`、`DrawingTextFont`、`DrawingTextUnderlineLine`、`DrawingTextUnderlineFill`、`readDrawingTextBody`、`readDrawingTextListStyle` 与纯文本提取函数 `drawingTextBodyToPlainText`。
- 项目符号与编号：`DrawingTextBullet`、`DrawingTextAutonumberScheme`、`DrawingTextBulletColor`、`DrawingTextBulletSize`、`DrawingTextBulletFont`。

`DrawingTextBodyPr` 按声明保留内边距、溢出、分栏、文字方向等布局属性以及 `extLst`。可选的 `autofit` 按元素名区分 `noAutofit`、`normAutofit`、`spAutoFit`。省略自动调整声明与显式禁用分开保留。缩放和行距缩减按第 2 节的百分比规则读取，不补默认值，不推算字号或形状大小。变形文字、场景和三维效果仅校验外层顺序及基数，内容通过 XML Tree 查看。见[文本框布局声明](../research/drawingml/main/text-body-layout.md)。

建模 `cNvPr` 时，宿主将 XML 游标、开始标签和 DrawingML Main 命名空间传给 `readNonVisualDrawingProps`。读取器消费整个子树，校验 `hlinkClick`、`hlinkHover`、`extLst` 的顺序与基数。

`DrawingNonVisualProps.hlinkClick` 和 `hlinkHover` 分别保留点击、悬停时的 `DrawingHyperlink` 声明。对于[正文和 XSD 有分歧的关系 ID](../research/drawingml/main/hyperlinks.md)，按两版 XSD 允许省略 `r:id`，使调用方能检查只有动作的声明。省略时 `rId` 为 `undefined`，显式空串保持为空串。声音声明 `snd` 必须带 `r:embed`。链接自己的 `extLst` 按通用扩展保留。关系目标由宿主 Part 的关系表提供，读取器不检查目标是否存在。

`DrawingNonVisualProps.extLst` 按文件顺序保留 `DrawingNonVisualExtension`。沿用扩展列表约定，未声明或没有条目时返回 `[]`。按[Excel 样张中的 URI](../research/drawingml/main/creation-id.md)识别创建标识，匹配时忽略 URI 大小写并保留其原大小写。该 URI 下要求恰有一个 `a16:creationId`，其他 URI 保留为 `UnknownDrawingExtension`。`DrawingCreationIdExtension.id` 省略时为 `undefined`，声明时校验 `ST_Guid`。宿主数字编号和创建标识独立保留，不推断跨对象唯一性。

对象专属的 `cNv*Pr` 与共有的 `cNvPr` 分开读取。五类对象各自保留对应的锁定属性，锁定元素省略时为 `undefined`，空元素保留为对象，布尔值不补默认值。专属元素与锁定元素各有独立的 `extLst`。连接线的 `stCxn`、`endCxn` 用 `DrawingConnection` 保存目标 ID 和连接点索引，不查找目标或计算坐标。见[对象锁定与连接线端点](../research/drawingml/main/object-locks.md)。

形状、图片和连接线的 `style` 与 `spPr` 分开保留。宿主遇到 `style` 时调用 `readDrawingShapeStyle`，依次读取线条、填充、效果和字体四项[样式引用](../research/drawingml/main/shape-style.md)。前三项使用 `DrawingStyleMatrixReference`，字体使用 `DrawingFontReference`。引用的颜色复用 `DrawingColor`，包括索引为零时声明的颜色和颜色变换。省略整个样式返回 `undefined`，空样式因缺少引用而报错。主题查找和样式合成留给上层。

`readDrawingShapeProperties` 读取绘图和图表的 `spPr`。`prstGeom` 与 `custGeom` 互斥，可以同时省略。预设形状名称沿用字符串，两个分支都保留调整值列表 `avLst`。可选列表省略时为 `undefined`，空列表为 `[]`。自定义几何必须声明 `pathLst`。每条路径的 `commands` 保留文件顺序，按 `type` 区分。移动和直线的 `pt` 为单点，二次和三次贝塞尔曲线的 `pt` 分别为二元组和三元组，终点排在最后。

可调整坐标和角度的联合类型允许导向值名称。范围内的整数读为数字，带单位的坐标、`3cd4` 等引用及超出整数范围的 token 保留为字符串。`path.w` 与 `path.h` 只接受范围内的非负整数。公式 `fmla` 保留 XML 属性文本，不解析引用或求值。见[形状几何与调整值](../research/drawingml/main/custom-geometry.md)。

`DrawingLineProperties` 用 `dash` 区分预设和自定义虚线，用 `join` 区分三种连接方式。省略时两者均为 `undefined`。空预设保留为 `val` 未声明的 `prstDash`，空自定义列表保留为 `ds` 为空数组的 `custDash`。线帽 `cap` 独立保留。线段、间隔和斜接限制使用千分之一百分点。见[虚线与线条连接方式](../research/drawingml/main/line-dashes.md)。

`DrawingLineProperties.headEnd` 和 `tailEnd` 分别保留线条两端的[装饰声明](../research/drawingml/main/line-ends.md)。省略元素返回 `undefined`，空元素保留为三个属性均未声明的 `DrawingLineEndProperties`。`type="none"`、`w="med"` 和 `len="med"` 均保留原值。宽度和长度是相对于线宽的枚举，不换算为绝对尺寸。

形状和组合形状的 `effectLst` 共用 `DrawingEffectList`，按顺序校验各效果的名称与出现次数。`glow` 和 `outerShdw` 各保留一个颜色及其变换。`glow.rad` 可省略，`softEdge.rad` 必填，半径以 EMU 表示。省略的属性保留 `undefined`。空列表和仅含未建模效果的列表可通过所属 Part 的 XML Tree 区分，`effectDag` 也从该入口查看。见[发光与柔化边缘](../research/drawingml/main/glow-soft-edge.md)和[外阴影](../research/drawingml/main/outer-shadow.md)。

`DrawingFill` 的 `gradFill` 分支用 `shade` 区分线性渐变（`lin`）与路径渐变（`path`）。路径的 `fillToRect` 和渐变本身的 `tileRect` 分别保留，二者的偏移基准不同。省略矩形时返回 `undefined`，空矩形保留四边均为 `undefined` 的对象。保留原始角度和偏移，不计算渲染坐标。见[渐变方向与区域](../research/drawingml/main/gradient-shading.md)。

`DrawingBlip.effects` 按文件顺序保留可重复的[图片效果](../research/drawingml/main/blip-effects.md)。`DrawingBlipEffect` 以元素名为 `type`，省略的属性为 `undefined`。颜色和叠加填充复用 `DrawingColor` 与 `DrawingFill`，双色效果保留两个颜色的顺序。`alphaMod.cont` 仅读取容器的 `type` 和 `name`，内部效果从 Part 的 XML Tree 查看。读取器不合并效果或计算像素值。

所有图片效果必须出现在可选的单个 `extLst` 之前。`DrawingBlip.extLst` 按声明顺序保留 `DrawingBlipExtension`。两份列表没有条目时均为 `[]`。

按[图片压缩设置的规范与实测](../research/drawingml/main/blip-compression.md)识别 `useLocalDpi` 的 GUID，接受带或不带花括号的写法，忽略大小写匹配并保留原大小写。该 URI 下必须恰有一个 `a14:useLocalDpi`，其他 URI（含多种扩展共用的命名空间地址）保留为 `UnknownDrawingExtension`。省略 `val` 时保留 `DrawingUseLocalDpiExtension.val` 为 `undefined`，不代入默认值。压缩状态 `cstate`、填充的 `dpi` 和这个开关独立读取，不推算实际分辨率。

绘图和图表的 `spPr`、组合形状的 `grpSpPr` 及主题的 `effectStyle` 共用 `DrawingScene3D`。`scene3d` 存在时必须声明相机和光照。两者各自保留旋转角，省略的 `fov` 和 `zoom` 保持 `undefined`。背景平面的锚点与向量沿用 `DrawingCoordinate`，场景和背景平面的扩展分别保存在各自的 `extLst` 中。见[三维场景实测](../research/drawingml/main/scene3d.md)。

`spPr` 和主题 `effectStyle` 的 `sp3d` 共用 `DrawingShape3D`，可以独立于 `scene3d` 声明。组合形状的 `grpSpPr` 不接受 `sp3d`。[Excel 会写出空的顶端斜面](../research/drawingml/main/shape3d.md#原生写出)，因此空 `bevelT` 和 `bevelB` 保留为各属性均为 `undefined` 的 `DrawingBevel`，省略元素时才返回 `undefined`。拉伸色和轮廓色各自保留 `DrawingColor` 及其变换。

`DrawingBlipFill.tile` 和 `stretch` 互斥。两者均可为 `undefined`，空的 `a:tile` 则保留为所有属性均为 `undefined` 的 `DrawingTileInfo`。解析器不补 Office 继承值。缩放按第 2 节的百分比规则读取，允许负值，保留换算后的小数部分，避免按 Excel 重存时的精度截断。见[平铺属性实测](../research/drawingml/main/tile.md)。

`readDrawingTextListStyle` 读取宿主元素内的 `a:CT_TextListStyle` 声明，供文本框、演示文稿和幻灯片母版共用。`DrawingTextBody.lstStyle` 区分省略和空列表。默认段落属性 `defPPr` 和 `lvl1pPr` 至 `lvl9pPr` 各自使用 `DrawingTextParagraphPr`。按元素名保留不连续的级别，避免把第三层误读为第二层。列表本身的 `extLst` 独立保留。即使 Excel 重存时清空某些[列表样式](../research/drawingml/main/list-styles.md)，读取时仍保留文件中的声明，不合并到段落或生成编号。

段落与域各自保留 `pPr`。`DrawingTextParagraphPr` 的行距、段前和段后间距均用 `DrawingTextSpacing` 区分 `spcPts`（百分之一磅）和 `spcPct`（千分之一百分点）。百分比沿用第 2 节的数值表示，保留换算后的小数。左右边距和首行缩进保留 EMU 整数。默认制表间距与制表位位置保留 EMU 整数或带单位的字符串。`tabLst` 省略时为 `undefined`，空列表为 `[]`，各项按文件顺序读取。两种断行属性独立保留，不推导布局或补省略值。见[段落布局的单位和重存差异](../research/drawingml/main/paragraph-layout.md)。

段落属性中的 `defRPr`、片段的 `rPr` 和段尾的 `endParaRPr` 共用 `DrawingTextRunPr`。未声明默认字符属性时为 `undefined`，空元素保留为空声明。各处格式独立读取，不合成继承值。段落属性和字符属性的扩展分别保留在各自的 `extLst` 中。字距的单位和图表区、图例的差异见[段落默认字符格式与字距](../research/drawingml/main/paragraph-defaults.md)。

`DrawingTextParagraphPr` 分别保留 `bulletColor`、`bulletSize`、`bulletFont` 和 `bullet`。四组各自以元素名作 `type`，省略为 `undefined`，显式跟随文字和取消项目符号均保留。自动编号的 XML 属性 `type` 读为 `autoNumType`，不补起始值或生成序号。图片引用复用 `DrawingBlip`，不加载目标图片。项目符号不写入纯文本。

`buSzPts` 以百分之一磅计。`buSzPct` 按第 2 节统一为千分之一百分点。两版都接受 25% 至 400% 的整百分数。Transitional 另接受 25000 至 400000 的整数，覆盖 Excel 原生写出。这两种表示使用相同的比例，等值输入重存时写成相同整数。原始拼写可在所属 Part 的 XML Tree 核对。见[项目符号与编号的规范及实测](../research/drawingml/main/paragraph-bullets.md)。

字符属性的 `latin`、`ea`、`cs` 和 `sym` 分别返回 [`DrawingTextFont`](../research/drawingml/main/text-fonts.md) 或 `undefined`。字体名称从 `typeface` 读取，保留空串与主题占位名称。可选的 `panose` 保留十六进制字母大小写，`pitchFamily` 遵循 XSD 枚举，`charset` 保留有符号值。省略时不补默认值。主题中的 `ThemeFont` 与字符属性共用字体声明和属性校验。

`DrawingTextRunPr` 分别保留字符轮廓 `ln`、填充 `fill` 和高亮 `highlight`。下划线样式 `u` 与线条 `underlineLine`、填充 `underlineFill` 独立。后两者用元素名作 `type`，区分跟随文字和显式指定，省略时为 `undefined`。颜色、线条和填充沿用已有读取器，不推导显示效果。`cap` 和 `normalizeH` 不改变纯文本。

字符方向 `rtl` 省略时为 `undefined`，空元素为 `{ val: undefined }`。显式值按对应命名空间的 `ST_OnOff` 读取，Transitional 接受 `on` 和 `off`。校对和智能标记只保留声明，不核对标识符的全局唯一性。`rtl.val` 和 `smtClean` 均不补默认值，见[字符格式的规范分歧与重存结果](../research/drawingml/main/text-character-formatting.md)。

### 3.4 图表 Part（`src/chart/`）

- `parseChartPart(part: Part): ChartPart`
- `ChartPart`（实现 `DrawingMlPartModel`，提供 `path`、`rawPart` 与懒解析缓存的 `xmlDocument()`）：
  - 顶层属性：`date1904`、`lang`、`roundedCorners`、`style`、`styleAlternatives`、`clrMapOvr`、`pivotSource`、`protection`、`chart`、`spPr`、`txPr`、`externalData`、`printSettings`、`userShapesRId`、`extLst: readonly DrawingExtension[]`（按 `dml-chart.xsd` `CT_Extension`，`uri` 可选；尽管 XSD 的 `<xsd:any processContents="lax"/>` 默认 `minOccurs="1"`，真实 Excel 会写出零子元素的自闭合 `<c:ext uri="..."/>`，因此刻意不对未知 `<c:ext>` 强校验子元素个数，仅在后续为特定 URI 强类型建模时校验其载荷结构）。
  - [图表样式](../research/drawingml/chart-styles.md)占一个位置。直接声明读入 `style`（1–48）。含已建模样式的 `mc:AlternateContent` 读入 `styleAlternatives: ChartStyleAlternatives | undefined`，此时 `style` 仍为 `undefined`。两种写法在 Excel 中可以读到相同编号，但重存后仍有区别。
    - `choices` 按文档顺序保留 `requires` 原文及各分支直接声明的 `style` 或 `c14Style`（101–148）。未知内容不占用样式字段，原文可查 `xmlDocument()`。`requiresNamespaces` 按 `Choice` 处的前缀绑定列出 URI，顺序与 `requires` 中的前缀一致，重复项保留。省略回退分支时 `fallback` 为 `undefined`，空回退分支则保留对象。
    - 正文要求扩展编号比回退编号大 100。Excel 会补写或改写回退编号。为保留重存前的差异，两个分支各自校验编号范围，允许缺少回退或配对不一致。编号越界、前缀未绑定、分支顺序或样式位置错误时抛出 `INVALID_CHART`。读取器不选择生效分支，也不展开嵌套的备选内容。
  - `chart: Chart`：`title`（`ChartTx` 支持 `strRef` 与 `rich` 复用 `DrawingTextBody`）、`autoTitleDeleted`、`pivotFmts`、`view3D`、`floor`、`sideWall`、`backWall`、`plotArea`、`legend`、`plotVisOnly`、`dispBlanksAs`、`showDLblsOverMax`、`extLst: readonly ChartExtension[]`。
    - `ChartPart.chart.extLst` 只读图表主体扩展，与根上的 `ChartPart.extLst` 分开。按[样张中的 URI](../research/drawingml/chart-data-display.md) 忽略大小写识别 `dataDisplayOptions16`，保留 URI 大小写和条目顺序。已知载荷结构或布尔词法非法时抛出 `INVALID_CHART`。其他条目（含未写 URI 的条目）保留为 `UnknownDrawingExtension`。
    - 缺少 `dispNaAsBlank` 元素时该字段为 `undefined`。元素存在但省略 `val` 时读为 `false`，依据是 `CT_BooleanFalse` 的默认值和 Excel 重存结果。可通过 `xmlDocument()` 检查原始写法。该开关与 `dispBlanksAs` 分别读取，不推算图表显示效果。
  - `plotArea: ChartPlotArea`：`layout`、`charts: readonly ChartPlot[]`（覆盖 ECMA-376 全部 16 种图表元素及组合图顺序）、`axes: readonly ChartAxis[]`（`catAx`/`valAx`/`dateAx`/`serAx`）、`dTable`、`spPr`。
  - 数值轴的 `dispUnits.dispUnitsLbl` 对应[显示单位标签](../research/drawingml/chart-display-units.md)。省略时为 `undefined`，空元素返回四个字段均为 `undefined` 的 `ChartDisplayUnitsLabel`。按序读取 `layout`、`tx`、`spPr`、`txPr`。文本沿用 `ChartTx`，保留富文本或字符串引用，不补默认单位文字。
  - 数据源与系列细节：`ChartNumDataSource`、`ChartAxDataSource`（含 `multiLvlStrRef`）、`ChartSerTx`、`ChartDataLabels`/`ChartDataLabel`、`ChartDataPoint`、`ChartMarker`、`ChartTrendline`、`ChartErrorBars`。
  - `ChartSeriesBase`、`ChartDataPoint` 与 `ChartDataLabel` 的 `extLst` 各自按顺序返回 `readonly ChartSeriesExtension[]`。按[实测 URI](../research/drawingml/chart-identifiers.md) 忽略大小写识别 `uniqueId`，保留 URI 大小写和 `val` 字符串。已知条目应当有且只有一个 `c16:uniqueId` 子元素，且必须声明 `val`，否则抛出 `INVALID_CHART`。其他条目（含省略 URI 的条目）保留原始节点。
    - `CT_ChartUniqueID` 的 `val` 使用字符串类型。上述挂载位置依据样张识别，不另加 GUID 格式限制。缺少标识时不生成新值，不要求不同对象的标识互异，也不依据标识关联数据点和标签。
  - `ChartDataLabels.extLst` 只描述标签集合，与单个标签的扩展分开。按 URI 忽略大小写识别 `dataLabels`，其余条目保留原始节点。[Excel 会写出空扩展，也会把开关和样式放进同一条扩展](../research/drawingml/chart-label-leaders.md)，因此 `children` 按顺序保留所有子元素，允许空数组。仅展开 `c15:showLeaderLines` 和 `c15:leaderLines`，后者复用 `ChartLines`，其他子元素保留为独立的 `XmlNode`。
    - 扩展开关的 `val` 省略时为 `undefined`。原有标准字段 `showLeaderLines` 仍按图表布尔值的规则将空元素读为真。两处开关分别读取，不判断最终显示效果。
  - 严格区分 ChartML 整百分比词法（Strict 必须带 `%`，Transitional 接受裸整数或 `%`）与 Strict 禁止 `<c:legacyDrawingHF>` 的约束。

`Chart.pivotFmts` 按声明顺序返回 `readonly ChartPivotFormat[]`。省略容器为 `undefined`，显式空容器为 `[]`。每条格式保留必填的 `idx`，形状、文本、标记和单个标签复用对应的读取器。格式项自身的未知扩展保存在 `extLst`。格式索引与标签索引分别读取，不根据数组位置改写，也不加载透视表来核对引用。

[ECMA 与 Office 对透视图格式的要求不同](../research/drawingml/pivot-chart-formats.md)。与其他图表索引一致，按 ECMA 的无符号整数读取 `idx`，不限制为 31 位或拒绝同一列表内的重复值。保留标准允许的 `pivotFmt/txPr`。缺少必填索引、格式子元素重复或乱序等结构错误抛出 `INVALID_CHART`。

`ChartPlot` 的 `surfaceChart` 和 `surface3DChart` 通过 `bandFmts` 按文件顺序保留 `ChartBandFormat`。省略集合时为 `undefined`，空集合为 `[]`。每条格式用 `idx` 标识色带，`spPr` 可省略。未设格式的色带可以跳过，按索引查找时应比较 `idx`。解析器不补齐缺项，也不推导数值区间。

色带索引沿用系列索引的 `unsignedInt` 校验。缺少索引、值越界或子元素违反顺序与基数时抛出 `INVALID_CHART`。共享层保留重复索引和超过 Office 上限的合法无符号整数，便于检查原始声明。参见[曲面图色带格式的规范与实测](../research/drawingml/chart-surface-bands.md)。

`Chart.floor`、`sideWall`、`backWall` 分别读取底面、侧墙和后墙。省略时为 `undefined`，显式空元素保留 `ChartSurface` 对象。厚度 `thickness` 以整百分点表示。与其他 ChartML 百分比不同，裸整数保留为数值，带百分号的写法保留为字符串。两种写法在 [Mac Excel 的打开实验](../research/drawingml/chart-surfaces.md)中结果不同。Strict 只接受后者，Transitional 两者均可。读取范围依照 XSD，不按 Office 的 100 上限或图表类型拒收表面声明。

`ChartSurface`、`ChartBarSeries`、`ChartAreaSeries` 和 `ChartDataPoint` 共用 `pictureOptions: ChartPictureOptions | undefined`。三个应用面开关沿用 ChartML 布尔元素规则，元素省略为 `undefined`，显式空元素为真。堆叠单位须为有限正数，并按 MS-OI29500 §2.1.1517 要求同一容器中的 `pictureFormat` 为 `stackScale`。反过来，声明 `stackScale` 时可以省略单位。非法组合、缺少必填值、同命名空间的子元素重复或乱序均抛出 `INVALID_CHART`。选项与 `spPr` 分别读取，不推断填充效果或从系列补全点的声明。

`ChartPlot` 的折线图、面积图（均含三维）和股价图提供 `dropLines`。二维折线图和股价图还提供 `hiLowLines` 和 `upDownBars`。两类线条用 `ChartLines` 表示。`ChartUpDownBars` 的 `upBars` 和 `downBars` 各自保留为 `ChartUpDownBar`。空的线条或单侧柱元素保留对象，其中 `spPr` 为 `undefined`。整个元素省略才返回 `undefined`。不根据系列数、点值或默认颜色生成样式。

`upDownBars.gapWidth` 沿用 ChartML 的整百分点表示，范围为 0–500。省略元素为 `undefined`，出现元素但省略 `val` 时按 `CT_GapAmount` 读取为 150。两种命名空间的取值和[Excel 实测](../research/drawingml/chart-up-down-bars.md)分开记录。`upDownBars.extLst` 保留未知扩展。间距非法、子元素重复或乱序时抛出 `INVALID_CHART`。

### 3.5 ChartEx Part（`src/chart-ex/`）

`parseChartExPart(part)` 流式读取 [`cx:chartSpace`](../research/drawingml/chart-ex.md)，返回 `ChartExPart`。它与普通图表共用数值、富文本、未知扩展和按需 XML Tree 读取器。两种图表有各自的数据组织方式，分别建模。

- `chartData.data` 按顺序保留数据声明，拒绝重复的声明 ID 和没有维度的 `data`。维度可以只有公式，也可以只含层级，或同时提供两者。每个层级保留声明的 `ptCount` 和实际点列，按实际点数分配空间。数值限于有限的 double。
- `chart` 与 `dashboard` 二选一。图表保留系列、标题、图例、轴与缩放声明。系列上的 `dataId`、`axisIds` 和公式都保留原始引用，不检查目标或计算数据。仪表板的 HTML 资源只作为文本读取。
- 图表区、标题与图例各自保留 `spPr` 和 `txPr`，文本主体保留原有段落与片段。绘图区的 `spPr` 与 `plotAreaRegion.plotSurface` 的 `spPr` [分别读取](../research/drawingml/chart-ex.md#原生图表与数据点线宽)。省略的绘图表面为 `undefined`，空元素保留 `ChartExPlotSurface` 对象。
- `ChartExSeries.dataPts` 按顺序保存 `ChartExDataPoint`，包括重复的 `idx`，无声明时为 `[]`。系列与单点各自保留形状属性和扩展，不解析索引目标或计算继承格式。
- `ChartExAxis` 按[坐标轴原始声明](../research/drawingml/chart-ex.md#原生坐标轴设置)分别保留标题、显示单位、主次网格线、主次刻度线、刻度标签、数字格式、形状和文本属性。标题与显示单位标签共用 `ChartExAxisText`，只有标题可声明英寸偏移。省略的 `unitsLabel`、`tickLabels` 等为 `undefined`，空元素保留对象。保留文件中的轴编号和线宽，不重新编号或换算显示值。
- `ChartExSeries.axisIds` 按声明顺序保留 `ChartExAxisId`。每项的 `source` 区分[排列图中的 `val` 属性](../research/drawingml/chart-ex.md#排列图的坐标轴引用)和 XSD 的元素文本（`text`），`value` 为无符号整数。两处同时给出数值时拒绝，即使数值相等。
- `ChartExSeries.dataLabels` 省略时为 `undefined`。[`ChartExDataLabels`](../research/drawingml/chart-ex.md#数据标签) 与单点的 `ChartExDataLabel` 分别保留本层的格式、位置、显示开关、分隔符和扩展。`labels` 按顺序保存单点声明，`hiddenIndices` 按顺序保存 `dataLabelHidden` 的索引。两组都保留重复项，不检查目标点、不合并两层设置。分隔符保留空串和首尾空白。
- `ChartExSeries.layoutPr` 保留标签布局、显示开关、聚合或分箱、统计方法、小计及扩展。空小计保留为 `[]`，省略时为 `undefined`。索引按声明顺序保存，不检查目标点。
- 分箱数和宽度互斥，均用 `ChartExBinValue` 保留[属性或文本来源](../research/drawingml/chart-ex.md#分箱写法对照)。两处同时给值时拒绝。两个参数都省略时不推算分箱数或宽度。
- 已建模节点的 `cx:extLst` 保留为 `DrawingExtension` 列表。地理配置、系列颜色渐变、打印设置等未建模内容可查 `xmlDocument()`。结构和字段违规抛出 `DrawingMlError`（`INVALID_CHART`），XML 语法错误透出 `XmlError`。

### 3.6 图表配色 Part（`src/chart-color-style.ts`）

`parseChartColorStylePart(part)` 流式读取 [`cs:colorStyle`](../research/drawingml/chart-color-style.md)，返回 `ChartColorStylePart`。保留方法名 `meth` 原文和可选编号 `id`。`colors` 复用 `DrawingColor`，记录每种颜色自身的变换。`variations` 按顺序返回 `ChartColorStyleVariation`，空变体的 `transforms` 为空数组，不能跳过。读取器不展开变体或计算系列颜色。

颜色、变换与 `cs:extLst` 内的 `a:ext` 按 §5.15 引用的 DrawingML Main 命名空间读取。未知扩展保留为 `DrawingExtension`。结构和属性非法时报告 `INVALID_CHART`，XML 语法错误透出 `XmlError`。

### 3.7 图表样式 Part（`src/chart-style.ts`）

`parseChartStylePart(part)` 按 [`cs:chartStyle` 的元素顺序与基数](../research/drawingml/chart-style.md)读取 `ChartStylePart`。各样式条目直接用元素名访问。可选的 `dataLabelCallout` 与 `dataPointMarkerLayout` 省略时为 `undefined`。根和条目的扩展均保留为 `DrawingExtension`。

`ChartStyleEntry` 分开保存四个引用与显式格式。引用中的 `color` 和 `styleClr` 可同时存在。`styleClr.val` 保留字符串，避免把 `"001"` 归一成 `1`。`mods` 按 XML 空白分词，保留顺序和重复项。线宽倍率 `lineWidthScale` 省略时为 `undefined`，显式空元素为 `''`，非空文本沿用图表的有限双精度数校验。这样可以区分省略、空元素和显式数值 `1`。

`spPr`、`defRPr`、`bodyPr` 复用 DrawingML Main 的形状、文本片段和文本框属性模型，模型未覆盖的内容可经 `xmlDocument()` 核对。读取样式不解析主题与配色引用，也不计算最终格式。
