# DrawingML Main（`a:`）专题设计

本文档记录 `@ooxml-inspector/drawingml` 中 DrawingML Main（`src/main/`）各读取器与 `ThemePart` 的刻意偏离、局部硬不变量与单位约定。通用省略、百分比词法与错误通则见 [README.md](./README.md)，完整接口签名以 `dist/*.d.ts` 为准。

## 1. 颜色与主题

- **颜色基元**：`DrawingColor` 以 6 种 `EG_ColorChoice`（`srgbClr`、`scrgbClr`、`hslClr`、`sysClr`、`schemeClr`、`prstClr`）忠实建模，各自携带 `transforms`（覆盖全部 28 种 `EG_ColorTransform`）。对外提供 `readDrawingColor`、`readDrawingColorElement` 与 `isDrawingColorTag`。
- **主题结构校验（`parseThemePart` → `ThemePart`）**：严格校验 `CT_OfficeStyleSheet`、`CT_BaseStyles`、`CT_ColorScheme`（12 色槽位顺序必填）、`CT_FontScheme`、`CT_FontCollection`（`latin`/`ea`/`cs` 必填与 `font*`）及 `CT_StyleMatrix`（4 类样式列表各至少 3 项）。
- **主题覆盖**：`parseThemeOverridePart` 读取[独立的主题覆盖部件](../../research/drawingml/theme.md#主题覆盖部件)。`ThemeOverridePart` 的 `clrScheme`、`fontScheme`、`fmtScheme` 均可省略，声明时与基础主题共用内部结构校验。省略时保留 `undefined`，不合并基础主题。
- **主题对象默认值**：`ThemePart.objectDefaults` 省略时为 `undefined`，显式空元素保留对象。[PowerPoint 重存](../../research/drawingml/theme.md#主题对象默认值)可能补出空元素。形状、线条和文本的 `spDef`、`lnDef`、`txDef` 分别保留形状属性、文本框属性、列表样式、可选样式引用与扩展，不将这些声明应用到实际对象。容器与定义各自的扩展列表区分省略和空列表。
- **样式矩阵与效果样式**：`ThemeFormatScheme` 按文档顺序保留 `fillStyleLst`、`lnStyleLst`、`effectStyleLst` 和 `bgFillStyleLst`，样式索引与占位色 `phClr` 留给上层解析（[主题样式矩阵实测](../../research/drawingml/theme.md#原生写出)）。[Excel 重存样张](../../research/drawingml/theme.md#边界输入读取与重存)中 `effectStyleLst` 可以有第 4 项，因此仅校验至少 3 项；每项按 `type` 区分 `effectLst` 与 `effectDag`，均可携带 `scene3d` 和 `sp3d`，`effectDag` 内容由主题 `xmlDocument()` 查看。
- **主题家族扩展（`ThemePart.extLst`）**：每个 `a:ext` 须声明 `uri`（允许空串）。仅在主题根识别 `themeFamily`（[规范与实测](../../research/drawingml/theme-family.md)）：命名空间 URI 精确匹配，GUID URI 忽略大小写匹配并保留原文；命中项要求恰有一个 `thm15:themeFamily`，`id`/`vid` 校验 `ST_Guid`，`name` 保留原文，自身 `thm15:extLst` 沿用 `DrawingExtension[]`。

## 2. 几何、变换与自定义路径

- **二维缩放（`readDrawingScale2D`）**：按顺序读取 `sx` 和 `sy`。为避免 64 位整数精度损失，比例的 `n` 和 `d` 保留为规范化十进制字符串，不约分或求值。[视图属性实测](../../research/pptx/view-properties.md)中零分母可打开，重存可能改写比例。

- **基础变换**：提供 `parseDrawingCoordinate`、`parsePositiveCoordinate`、`readDrawingPoint2D`、`readDrawingSize2D`、`readDrawingTransform2D`、`readDrawingGroupTransform2D` 与 `readDrawingRelativeRect`。
- **组合属性扩展**。`DrawingGroupShapeProperties.extLst` 省略时为 `undefined`，显式空的 `a:extLst` 为 `[]`。非空列表通过 `readDrawingExtLst` 按序保留未知 `a:ext` 的 URI 和独立节点。缺少 `uri` 或重复声明 `a:extLst` 时抛出 `DrawingMlError`。宿主组合自身的扩展列表单独读取。
- **预设与自定义几何（`readDrawingShapeProperties`）**：`prstGeom` 与 `custGeom` 互斥且可同时省略；两者的 `avLst` 区分省略（`undefined`）与空列表（`[]`）。`custGeom` 必须声明 `pathLst`，每条路径的 `commands` 保序读取（二次/三次贝塞尔曲线分别为二/三元组，终点在最后）。
- **导向值与公式保留**：可调整坐标和角度在安全整数范围内读为 `number`，带单位坐标、`3cd4` 等导向引用及超范围 token 保留为 `string`；`path.w`/`path.h` 仅接受范围内非负整数；`fmla` 保留原文本，不求值（[形状几何与调整值实测](../../research/drawingml/main/custom-geometry.md)）。

## 3. 非视觉属性、对象锁定与样式引用

- **媒体声明（`readDrawingMedia`）**：宿主定位 [EG_Media 中的五种元素](../../research/pptx/common-slide.md#媒体声明)，读取器按元素名区分分支。CD 起止点分别保留轨号与可选秒数。WAV 与超链接声音共用读取逻辑。文件关系按宿主版本读取，仅要求对应属性存在，显式空串原样保留，不验证目标。除 WAV 外的分支均保留末尾的扩展。
- **通用非视觉属性（`readNonVisualDrawingProps`）**：顺序校验 `hlinkClick`、`hlinkHover`、`extLst`。
  - **超链接 `r:id` 刻意从宽**：对于[正文与 XSD 存在分歧的关系 ID](../../research/drawingml/main/hyperlinks.md)，按两版 XSD 允许省略 `r:id`（保留 `undefined` 与显式空串 `""`）以支持仅动作声明；`snd` 必须带 `r:embed`。
  - **创建标识扩展**：按[Excel 样张 URI](../../research/drawingml/main/creation-id.md)忽略大小写匹配 `creationId`，要求恰有一个 `a16:creationId`，可选 `id` 声明时校验 `ST_Guid`；与宿主数字编号独立保留。
- **对象专属 `cNv*Pr` 与锁定**：与 `cNvPr` 分开读取，五类对象各自保留锁定对象（省略为 `undefined`，空锁定元素保留对象），专属元素与锁定元素各有独立 `extLst`；连接线 `stCxn`/`endCxn` 仅记录目标 `id` 与连接点 `idx`（[对象锁定与连接线实测](../../research/drawingml/main/object-locks.md)）。
- **样式引用（`readDrawingShapeStyle`）**：与 `spPr` 分开保留，按序读取线、填、效、字四项引用，索引 0 时仍保留声明的颜色与变换；空 `<style/>` 因缺少四项必填引用而报错（[绘图样式引用实测](../../research/drawingml/main/shape-style.md)）。

## 4. 填充、线条、图片效果与 3D

- **渐变填充**：`gradFill` 用 `shade` 区分 `lin` 与 `path`，分别保留偏移基准不同的 `fillToRect` 与 `tileRect`（空矩形保留四边为 `undefined` 的对象，[渐变实测](../../research/drawingml/main/gradient-shading.md)）。
- **图片填充、平铺与效果**：
  - `DrawingBlipFill.tile` 与 `stretch` 互斥，均可省略；空 `a:tile` 保留对象。缩放按百分比规则读取，允许负值并保留换算小数，避免按 Excel 重存时的精度截断（[平铺实测](../../research/drawingml/main/tile.md)）。
  - `DrawingBlip.effects` 保序保留可重复的[图片效果](../../research/drawingml/main/blip-effects.md)，全部必须位于可选单 `extLst` 之前；`alphaMod.cont` 仅读容器 `type` 和 `name`，内部效果看 `xmlDocument()`。
  - **[SVG 原图](../../research/drawingml/main/svg.md)**：在 `a:blip` 的扩展列表按带花括号的 GUID 识别 `svgBlip`，匹配忽略大小写并保留原拼写。每项必须有一个同名 SVG 命名空间载荷，关系属性固定使用 Transitional 地址。按第 4 级拒绝两个关系属性均省略或为空串的输入，其余按项区分省略和显式空串。不推断主图片与原图的优先级。访问未知扩展的 `node` 前需判别 `type`。
  - **图片压缩开关**：按[压缩设置实测](../../research/drawingml/main/blip-compression.md)识别带或不带花括号的 `useLocalDpi` GUID（忽略大小写保留原文），要求恰有一个 `a14:useLocalDpi`，省略 `val` 保持 `undefined`，与 `cstate`/`dpi` 独立读取。
- **线条属性**：`dash` 区分 `prstDash`（空预设保留）与 `custDash`（空列表保留 `[]`），`join` 区分三种连接，`cap` 独立，线段/间隔/斜接限制以千分之一百分点计（[虚线与连接实测](../../research/drawingml/main/line-dashes.md)）。`headEnd`/`tailEnd` 空元素保留对象，原样保留 `type="none"`、`w="med"`、`len="med"`（[线端实测](../../research/drawingml/main/line-ends.md)）。
- **隐藏格式（`DrawingShapeProperties.extLst`）**：按[样张中的三个 GUID](../../research/drawingml/main/hidden-formatting.md) 忽略大小写匹配，保留 URI 大小写及扩展顺序。每项须有一个对应的 `a14` 载荷，其内部按 MS-ODRAWXML §5.1 使用 Transitional DrawingML，外层扩展列表沿用宿主命名空间。`hiddenFill.fill` 读取必填的单项填充，`hiddenLine.ln` 复用线条读取器，允许空线条。线条自身的 `extLst` 保留未知扩展。传入宿主 `PartParseContext` 时，对[实测可打开](../../research/drawingml/main/hidden-formatting.md#边界输入读取与重存)的隐藏线条单独声明 `grpFill` 按第 3 级保留并记录 `UNEXPECTED_ELEMENT`，仅传路径时仍按 XSD 拒绝。[Excel 原生 Strict 绘图](../../research/drawingml/main/hidden-formatting.md#strict-绘图中的隐藏效果)还会在 `hiddenEffects` 内沿用 Strict DrawingML，按第 1 级读取，不记诊断。Strict 宿主在两种命名空间内合计只允许一个效果分支，列表和阴影颜色按分支的实际命名空间读取。`hiddenEffects.effectLst` 读取隐藏效果列表，空列表保留对象，`effectDag` 分支为 `undefined`，图内容从所属 Part 的 XML Tree 读取。三种隐藏声明均与直接格式独立。其他 URI 保留为未知扩展。
- **[模糊与填充叠加](../../research/drawingml/main/blur-fill-overlay.md)**：`DrawingEffectList.blur` 保留半径和扩张开关，省略时不补默认值。`fillOverlay` 单独保留混合模式和填充，与图片效果共用读取规则。
- **[预设阴影](../../research/drawingml/main/preset-shadow.md)**：`DrawingEffectList.prstShdw` 保留预设名称与颜色，距离和方向省略时为 `undefined`。
- **[倒影](../../research/drawingml/main/reflection.md)**：`DrawingEffectList.reflection` 保留缩放、渐变、偏移、模糊、倾斜、对齐与旋转声明。百分比以千分之一百分点表示，省略属性不补默认值。
- **阴影、发光与柔化边缘**：形状、组合形状与幻灯片直接背景共用 `DrawingEffectList`；[内阴影](../../research/drawingml/main/inner-shadow.md)与外阴影分别保留颜色、半径、距离和方向，省略的属性不补零；`glow.rad` 可省略、`softEdge.rad` 必填，半径单位为 EMU；空列表保留对象，`effectDag` 通过 `xmlDocument()` 查看（[发光与柔化边缘](../../research/drawingml/main/glow-soft-edge.md)、[外阴影](../../research/drawingml/main/outer-shadow.md)）。
- **3D 场景与形状**：`DrawingScene3D` 供 `spPr`、`grpSpPr`、`bodyPr` 与主题 `effectStyle` 共用，出现时必须声明相机与光照，场景与背景平面各有独立 `extLst`（[三维场景实测](../../research/drawingml/main/scene3d.md)）。`DrawingShape3D` 供 `spPr`、`bodyPr` 与 `effectStyle` 共用（`grpSpPr` 拒绝 `sp3d`），可独立于 `scene3d` 声明；因[Excel 会写出空的顶端斜面](../../research/drawingml/main/shape3d.md#原生写出)，空 `bevelT`/`bevelB` 保留为各属性 `undefined` 的 `DrawingBevel`。

## 5. 文本框、列表样式、段落与字体

- **文本框布局（`DrawingTextBodyPr`，宿主可单独调用 `readDrawingTextBodyPr`）**：保留内边距、溢出、分栏、文字方向及 `autofit`（`noAutofit`/`normAutofit`/`spAutoFit` 区分省略与显式禁用），缩放与行距缩减走百分比通则；`prstTxWarp` 保留预设文字变形名称和有序调整值，区分省略、`textNoShape` 和空调整列表，不计算公式或变形路径（[文本框布局实测](../../research/drawingml/main/text-body-layout.md)）。
- **文字三维声明**：`bodyPr.scene3d` 和 `bodyPr.sp3d` 复用场景与形状读取器，独立于形状的 `spPr`。`sp3d` 与 `flatTx` 互斥，均可省略。显式空的 `flatTx` 保留为 `{ z: undefined }`，显式 `z` 按 `DrawingCoordinate` 保留 EMU 整数或带单位字符串，不计算文字位置。
- **列表样式（`readDrawingTextListStyle`）**：供文本框、演示文稿 `defaultTextStyle` 与幻灯片母版 `txStyles` 共用。区分省略与空列表，按元素名保留 `defPPr` 与不连续的 `lvl1pPr`–`lvl9pPr`（避免将第三层误读为第二层），独立保留 `extLst`（[列表样式实测](../../research/drawingml/main/list-styles.md)）。
- **段落布局与默认字符**：行距、段前与段后间距用 `DrawingTextSpacing` 区分 `spcPts`（1/100 磅）与 `spcPct`（1/1000 百分点保留小数）；左右边距与缩进保留 EMU 整数；制表间距与制表位保留 EMU 整数或带单位串，`tabLst` 区分省略（`undefined`）与空列表（`[]`）。`defRPr`、`rPr` 与 `endParaRPr` 共用 `DrawingTextRunPr`（[段落布局](../../research/drawingml/main/paragraph-layout.md)、[段落默认字符与字距](../../research/drawingml/main/paragraph-defaults.md)）。
- **项目符号与编号**：`bulletColor`、`bulletSize`、`bulletFont`、`bullet` 各自以元素名为 `type`，保留跟随文字与显式取消；自动编号属性 `type` 读为 `autoNumType`，图片项目符号复用 `DrawingBlip`，均不写入纯文本。`buSzPts` 以 1/100 磅计；`buSzPct` 统一为 1/1000 百分点，两版接受 `25%`–`400%` 整百分数，Transitional 另接受 `25000`–`400000` 整数（[项目符号实测](../../research/drawingml/main/paragraph-bullets.md)）。
- **字体与字符格式**：`readDrawingTextFontAttributes` 读取 `CT_TextFont` 的属性，宿主校验子元素。`latin`/`ea`/`cs`/`sym` 与主题 `ThemeFont` 共用 `DrawingTextFont`（保留空串、主题占位名、`panose` 十六进制大小写与有符号 `charset`；`pitchFamily` 按 `ST_PitchFamily` 基类型 `xsd:byte` `-128..127` 忠实读取，不限于 `dml-main.xsd` 枚举的 18 值子集，以兼容原生 Excel/PowerPoint 写出的 `7`/`-84`/`-111` 等值且零诊断，[字体实测](../../research/drawingml/main/text-fonts.md)）。`DrawingTextRunPr` 分别保留 `ln`/`fill`/`effectLst`/`highlight` 与独立的 `u`/`underlineLine`/`underlineFill`；`rtl` 区分省略（`undefined`）与空元素（`{ val: undefined }`），Transitional 接受 `on`/`off`；`cap` 与 `normalizeH` 不改变纯文本（[字符格式实测](../../research/drawingml/main/text-character-formatting.md)）。
- **字符链接**：`DrawingTextRunPr.hlinkClick` 和 `hlinkMouseOver` 保留[各自的链接声明](../../research/drawingml/main/hyperlinks.md)，与对象的 `hlinkClick`、`hlinkHover` 独立。用声明所在 Part 的关系表查找目标，不推导继承或执行动作。
- **字符效果**：`DrawingTextRunPr.effectLst` 复用 `DrawingEffectList`，与形状自身的效果独立。省略列表时为 `undefined`，显式空列表保留对象。互斥的 [`effectDag`](../../research/drawingml/main/text-character-formatting.md#字符效果图) 按顺序保留嵌套容器、引用和外阴影，其他效果仅记录种类，载荷经所属 Part 的 `xmlDocument()` 查看。容器名称与引用保留原文，不解析依赖或合成效果。根下最多嵌套 32 层 `cont`。

## 6. 表格

`readDrawingTable` 流式读取 [DrawingML 表格](../../research/drawingml/main/table.md)。`DrawingTable.tblGrid` 按列记录宽度，`tr[].tc[]` 按原始顺序保留包括合并延续格在内的所有单元格。行列尺寸和边距保留 EMU 数值或带单位量值。单元格文本、填充和边线复用共享读取器。

列和行的 `extLst` 分别识别 `a16:colId` 与 `a16:rowId`，按 `type` 缩窄后读取 `val`。扩展 GUID 按大小写不敏感匹配，返回时保留原大小写。已知 URI 必须在对应宿主下匹配单个正确命名空间的载荷，值为必填无符号 32 位整数。其他 URI 仍保留为未知扩展。零值和重复值原样返回。

表内标识唯一性和表头引用有效性不影响单元格读取。按[校验分级](../architecture.md#part-model-校验宽严分级)保留重复 id 与整数跨度（含零），不按重存结果改写声明。不展开合并区域，不套用表格样式。内联 `tableStyle`、`effectDag` 和 `cell3D` 仅检查位置和基数，内容可经宿主 Part 的 XML Tree 检查。

## 7. 表格样式 Part

`parseTableStylesPart` 读取[表格样式列表](../../research/drawingml/table-styles.md)。`TableStylesPart.def` 保留默认 ID，`tblStyle` 按文档顺序保留定义，允许空数组。各区域按元素名读取，直接格式与主题引用分开保留，不按 ID 匹配表格或合并区域。文字样式的显式 `def` 与省略可区分。

内联字体集合 `font` 复用主题的字体集合读取器并保留扩展。`cell3D` 和 `effectDag` 只校验所在位置和基数，内容可经 `xmlDocument()` 查看。结构与词法错误使用 `DrawingMlError('INVALID_DRAWING')`，底层 XML 错误原样透出。

## 8. 图形动画构建

`readDrawingAnimationBuild` 在宿主容器内按传入的 DrawingML 命名空间读取唯一的 `a:bldDgm` 或 `a:bldChart`，以 `DrawingAnimationBuild.type` 区分。两者分别保留 `rev` 或 `animBg`，不补默认值。图示的 `bld` 枚举区别于 PresentationML 的同名元素，见[构建列表规范](../../research/pptx/timing.md#规范)。

## 9. 图形动画目标

`readDrawingAnimationTarget` 从宿主容器读取 [图示或图表目标](../../research/pptx/timing.md#时间节点与条件)。`DrawingAnimationTarget` 保留显式索引（包括 −1）、GUID 和构建步骤，不补默认值。时间节点使用 `parseDrawingPercentage` 与 `parsePositivePercentage` 读取有符号和非负百分比，两者沿用千分之一百分点单位。[颜色动画](../../research/pptx/timing.md#动画变换与命令)中的有符号固定百分比使用 `parseFixedPercentage`，范围为 −100000 至 100000。
