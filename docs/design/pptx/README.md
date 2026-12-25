# `@ooxml-inspector/pptx` 模块总体设计

`@ooxml-inspector/pptx` 是面向程序化读取、单元测试、评测系统与导出检查的 PowerPoint（`.pptx` / `.pptm` / `.potx`）只读检查单入口包。当前依托 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml` 流式解析演示文稿、幻灯片、备注页、版式与母版，提供 `FPresentation`、`FSection`、`FSlide`、`FSlideLayout`、`FSlideMaster`、`FNotesSlide`、画布对象与批注门面，并在公共画布读取器中复用 `@ooxml-inspector/drawingml` 的图形、填充和文本模型，整体沿用与 `@ooxml-inspector/xlsx` 一致的三层架构。

- 整体架构：[../architecture.md](../architecture.md)
- Facade 专项设计：[./facade.md](./facade.md)
- XML 底座设计：[../xml.md](../xml.md)
- OPC 容器设计：[../opc.md](../opc.md)
- DrawingML 共享层设计：[../drawingml/README.md](../drawingml/README.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范考证与真 PowerPoint 实测档案：`docs/research/pptx/`

## 1. 三层检查视图与职责边界

```mermaid
flowchart TB
    entry["src/index.ts (最小 @public 导出面)"]
    facade["src/facade/* (Facade: FPresentation、FSection、画布容器、FSlideObject 与批注)"]
    parts["src/parts/* (Part Model: 按 OOXML Part 1:1 流式解析的纯只读内存模型 + Part 级按需 XML Tree)"]
    common["src/common/* & src/errors.ts (命名空间、词法解析、XmlPartModel、PptxError)"]

    entry --> facade
    entry --> parts
    facade --> parts
    parts --> common
```

- **Part Model（`src/parts/*`）**：单遍流式读取单个 PresentationML Part，1:1 忠实保留声明与省略态（`undefined`）；常规子元素保持纯只读数据不持有 `XmlNode`，未建模 `<p:extLst>` 条目以独立 `XmlNode`（`UnknownExtension`）无损保留；每个 Part 级模型实现 `XmlPartModel`，提供非致命规范诊断 `diagnostics` 与懒解析缓存的 `xmlDocument()`。
- **Facade（`src/facade/*`）**：由 `FPresentation` 经 `officeDocument` 定位主 Part，补全起始页码并提供条目元信息。访问具体幻灯片时才解析该页并创建 `FSlide`。从主 Part 枚举母版及其版式，或从单页导航到版式、母版和备注页。画布对象门面按各自宿主 Part 根的 Strict / Transitional 变体展开兼容分支，保留组合层级，提供形状和表格单元格文本、[对象与文本超链接](./facade.md#38-超链接与动作)和按需关系解引用。通过 `.parts` 下钻所属 Part、备注页、版式、母版、主题与关联图表。
- **XML Tree 与 OPC**：经 `xmlDocument()`、`rawPart`、`rawPackage` 无损下钻未建模区块（如非常规位置的 `<mc:AlternateContent>`）。

## 2. Part Model 按需加载与缓存

| OOXML Part | 顶层类型 | 访问入口 | 加载时机与缓存 |
| --- | --- | --- | --- |
| `ppt/presentation.xml` | `PresentationPart` | `pres.parts.presentation` | `openPresentation()` 时经根关系 `officeDocument` 流式解析 |
| `ppt/presProps.xml` | `PresentationPropertiesPart` | `pres.parts.presentationProperties()` | 首次调用按主 Part 的 `presProps` 关系加载 |
| `ppt/comments/comment*.xml` | `LegacyCommentsPart` | `slide.parts.legacyComments()` | 按需沿当前页的 comments 关系读取 |
| `ppt/commentAuthors.xml` | `LegacyCommentAuthorsPart` | `pres.parts.legacyCommentAuthors()` | 按需沿主 Part 的 commentAuthors 关系读取 |
| `ppt/tags/tag*.xml` | `TagsPart` | `pres.parts.tags(source, rId)` | 按声明所在部件和关系 ID 读取[用户定义标签](../../research/pptx/customer-data.md) |
| `ppt/comments/modernComment*.xml` | `ModernCommentsPart` | `slide.parts.modernComments()` | 首次调用按幻灯片的显式引用加载，按路径复用 |
| `ppt/authors.xml` | `AuthorsPart` | `pres.parts.authors()` | 首次调用按主 Part 的现代批注作者关系加载 |
| `ppt/viewProps.xml` | `ViewPropertiesPart` | `pres.parts.viewProperties()` | 首次调用按主 Part 的 `viewProps` 关系加载 |
| `ppt/slides/slide*.xml` | `SlidePart` | `slide.parts.slide` | 按页序、标识或 `FHyperlink.targetSlide()` 首次访问该页时加载，按规范路径复用 Part。构造链接不解析目标页 |
| `ppt/slideLayouts/slideLayout*.xml` | `SlideLayoutPart` | `pres.parts.slideLayouts()` / `master.parts.slideLayouts()` / `slide.parts.slideLayout()` / `layout.parts.slideLayout` | 按需沿母版 `sldLayoutIds` 或单页关系加载；按路径复用 |
| `ppt/slideMasters/slideMaster*.xml` | `SlideMasterPart` | `pres.parts.slideMasters()` / `slide.parts.slideMaster()` / `layout.parts.slideMaster()` / `master.parts.slideMaster` | 按需沿主 Part `sldMasterIds` 或版式关系加载；按路径复用 |
| `ppt/notesSlides/notesSlide*.xml` | `NotesSlidePart` | `slide.parts.notesSlide()` / `notes.parts.notesSlide` | 按需沿单页 `notesSlide` 关系加载；按路径复用 |
| `ppt/notesMasters/notesMaster*.xml` | `NotesMasterPart` | `pres.parts.notesMaster()` / `slide.parts.notesMaster()` / `notes.parts.notesMaster()` | 按需沿主 Part `notesMasterId` 或备注页关系加载；按路径复用 |
| `ppt/handoutMasters/handoutMaster*.xml` | `HandoutMasterPart` | `pres.parts.handoutMaster()` | 按需沿主 Part `handoutMasterId` 关系加载；按路径复用 |
| `ppt/tableStyles.xml` | [`TableStylesPart`](../drawingml/main.md#7-表格样式-part) | `pres.parts.tableStyles()` | 按需沿主 Part 的单条内部 `tableStyles` 关系读取，不匹配或套用表格样式 |
| `ppt/theme/theme*.xml` | `ThemePart` | `pres.parts.theme()` / `slide.parts.theme()` / `master.parts.theme()` | 按需分别沿主 Part 或幻灯片母版 `theme` 关系加载（不回退、不合并 `themeOverride`）；按路径复用 |
| `ppt/theme/themeOverride*.xml` | `ThemeOverridePart` | `slide.parts.themeOverride()` / `slide.parts.slideLayoutThemeOverride()` / `slide.parts.notesSlideThemeOverride()` / `layout.parts.themeOverride()` / `notes.parts.themeOverride()` / `pres.parts.chartThemeOverride(chart)` | 分别沿幻灯片、版式、备注页、普通或扩展图表的内部关系读取，不合并 |
| `ppt/theme/theme*.xml` | `ThemePart` | `pres.parts.notesMasterTheme()` / `slide.parts.notesMasterTheme()` / `notes.parts.notesMasterTheme()` / `pres.parts.handoutMasterTheme()` | 按需沿对应备注或讲义母版的 `theme` 关系加载，不回退；按路径复用 |
| `ppt/diagrams/layout*.xml` | [`DiagramLayoutPart`](../drawingml/diagrams.md) | `slide.parts.diagramLayouts()` | 按本页 `r:lo` 声明顺序按需读取 |
| `ppt/diagrams/colors*.xml` | [`DiagramColorsPart`](../drawingml/diagrams.md) | `slide.parts.diagramColors()` | 按本页 `r:cs` 声明顺序按需读取 |
| `ppt/diagrams/quickStyle*.xml` | [`DiagramQuickStylePart`](../drawingml/diagrams.md) | `slide.parts.diagramQuickStyles()` | 按本页 `r:qs` 声明顺序按需读取 |
| `ppt/diagrams/drawing*.xml` | [`DiagramDrawingPart`](../drawingml/diagrams.md) | `slide.parts.diagramDrawings()` | 数据扩展声明关系 ID，本页关系表定位绘图缓存 |
| `ppt/diagrams/data*.xml` | [`DiagramDataPart`](../drawingml/diagrams.md) | `slide.parts.diagramData()` | 按本页 `r:dm` 声明顺序按需读取，按路径复用 |
| `ppt/charts/chart*.xml` | `ChartPart` | `slide.parts.charts()` / `layout.parts.charts()` / `frame.chart()` | 首次调用按需加载；跨页按路径复用 |
| `ppt/charts/chartEx*.xml` | `ChartExPart` | `slide.parts.chartExs()` / `layout.parts.chartExs()` / `frame.chartEx()` | 首次调用按需加载；跨页按路径复用 |
| `ppt/drawings/drawing*.xml` | `ChartDrawingPart` | `pres.parts.chartDrawing(chart)` | 仅沿普通图表的 userShapes 显式关系读取 |
| `ppt/embeddings/*`（图表数据） | OPC `Part` | `pres.parts.chartExternalData(chart)` | 仅按普通或扩展图表的显式引用读取内部目标 |
| `ppt/charts/style*.xml` | `ChartStylePart` | `pres.parts.chartStyle(chart)` | 普通图表或扩展图表的独立样式 |
| `ppt/charts/colors*.xml` | `ChartColorStylePart` | `pres.parts.chartColorStyle(chart)` | 普通图表或扩展图表的独立配色 |
| `ppt/media/*`（嵌入 SVG） | OPC `Part` | `slide.parts.embeddedSvgPictures()` | 按图片扩展声明定位，含 OLE 预览图，不读载荷 |
| 嵌入图片（按单条关系） | OPC `Part` | `pres.parts.embeddedImage(source, rId)` | 按[图片关系的来源](../../research/pptx/embedded-images.md)定位，含母版和版式的背景与形状填充 |
| `ppt/media/*`（嵌入图片） | OPC `Part` | `slide.parts.embeddedPictures()` | 按主图片嵌入声明定位，含 OLE 预览图，不读载荷 |
| `ppt/media/*`（形状音视频） | OPC `Part` | `slide.parts.shapeMedia()` | 按非可视属性声明定位包内目标，不读载荷 |
| `ppt/fonts/*` | OPC `Part` | `pres.parts.embeddedFonts()` | 按字体及字形顺序定位包内目标，不读载荷 |
| `ppt/embeddings/*` | OPC `Part` | `slide.parts.embeddedObjects()` | 按嵌入声明定位包内目标，复用 OPC 实例，不读载荷 |
| `docProps/core.xml` | `CoreProperties` | `pres.parts.coreProperties()` | 首次调用；`Package` 缓存 |
| `docProps/app.xml` | `ExtendedPropertiesPart` | `pres.parts.extendedProperties()` | 按需沿包根扩展属性关系读取，按路径复用 |
| `docProps/custom.xml` | `CustomPropertiesPart` | `pres.parts.customProperties()` | 按需沿包根自定义属性关系读取，按路径复用 |

- `pres.slideMasters()`、`pres.slideLayouts()`、`master.layouts()` 按声明顺序列出门面。`slide.layout()`、`layout.master()`、`slide.notesSlide()` 独立沿各自关系读取。两条路径共享门面及其 `.parts` 中的模型，访问某个画布不预读关联画布。
- 演示文稿与所有画布入口按 Part 类型与 OPC 规范路径共享成功解析的实例；列表入口（`slideMasters()`、`slideLayouts()`、`embeddedFonts()`、`charts()`、`chartExs()`、`embeddedObjects()`、`embeddedPictures()`、`embeddedSvgPictures()`、`shapeMedia()`、`modernComments()`）仅在全部成功后缓存数组。
- 单条关系按 Strict / Transitional 类型匹配（[图表样式与配色](../../research/pptx/chart-relationships.md)分别接受 2011 与 2012 两种关系地址，ChartEx 与现代批注作者分别固定匹配 `http://schemas.microsoft.com/office/2014/relationships/chartEx` 与 `http://schemas.microsoft.com/office/2018/10/relationships/authors`）；缺少匹配关系或前置 Part 时缓存并返回 `undefined`，前置加载、关系解析或目标解析失败均不缓存失败结果（可重试）。
- [批注门面](./facade.md#37-批注与作者)按页分别缓存 `slide.legacyComments()` 和 `slide.modernComments()`。批注与回复复用演示文稿级的 `pres.legacyCommentAuthor(id)` 和 `pres.author(id)` 索引，仅在存在对应批注时查询作者。
- Facade 层公开契约、页码/隐藏语义、MCE 展开清单与对象关系解引用见 [Facade 专项设计](./facade.md)。

## 3. Part Model 关键规则

完整字段与枚举定义以 `dist/*.d.ts` 为单一事实源；下述各节记录各 Part 中超出通用约定的校验规则、刻意取舍与跳过区块。

### 3.1 `PresentationPart`（`ppt/presentation.xml`）

按 `pml.xsd` `CT_Presentation` 严格校验子元素顺序、基数、属性词法与值域，省略的可选标量保留 `undefined`，省略的列表容器（`sldMasterIdLst`、`sldIdLst`、`extLst`）返回空数组 `[]`：

- 列表与引用：`sldMasterIds`（`id: number | undefined`、`rId: string`、`extLst`）、`notesMasterId`（`rId`、`extLst`）、`handoutMasterId`（`rId`、`extLst`）、`sldIds`（`id: number`、`rId: string`、`extLst`，保持文档顺序）；
- 尺寸：`sldSz`（元素可选；出现时 `cx`/`cy` EMU 必填，`type: SlideSizeType | undefined` 可选）、`notesSz`（必填，`cx`/`cy` EMU 必填）；
- 文本样式：`defaultTextStyle`（省略时为 `undefined`，显式空元素保留为 `DrawingTextListStyle`，不计算继承）；
- 顶层属性：`serverZoom`（折算为千分之一百分点，Strict 须带 `%`，Transitional 兼容整数与 `%`）与其余可选标量均保留省略态；
- 扩展参考线：根级 `extLst` 按[宿主和 URI](../../research/pptx/guides.md)识别 `sldGuideLst` 与 `notesGuideLst`。GUID 忽略大小写匹配，返回原大小写。每项要求唯一对应的 p15 载荷，内部颜色和扩展子项按 MS-PPTX §5.2 使用 Transitional 命名空间。未知扩展和引用条目内扩展仍为 `UnknownExtension`；
- `GuideListExtension.guide` 保留空列表与声明顺序，每条须有无符号整数标识和颜色。正文要求标识在列表内唯一，XSD 未约束，PowerPoint [可打开重复标识并在重存时重新编号](../../research/pptx/guides.md#边界输入读取与重存)。按第 2 级保留重复标识，不补默认值，不合并视图属性中的参考线；
- [节列表](../../research/pptx/sections.md)：`PresentationExtension` 按根级 URI 识别 `sectionLst`，保留节顺序和节内页标识顺序。每节的 `sldIdLst` 可以为空，不检查数字标识是否指向现有页，不补齐或重新分配页面。节内扩展区分省略与空列表。根据[重存实测](../../research/pptx/sections.md#边界输入读取与重存)，保留空名称与同名节。按第 4 级拒绝缺名称、缺 GUID、重复 GUID 及同一节列表内重复的页标识。GUID 按 token 去除首尾空白，忽略大小写判重。含小写十六进制字母时按第 3 级保留原大小写，向演示文稿记录 `INVALID_VALUE` 及原始属性；
- [嵌入字体](../../research/pptx/embedded-fonts.md)：`embeddedFontLst` 省略为 `undefined`，显式空列表为 `[]`。保留字体属性、字形关系 ID 和重复声明，不依据嵌入或子集开关增删条目。
- [自定义数据列表](../../research/pptx/customer-data.md)：`PresentationPart`、`CommonSlideData` 和 `NonVisualAppProps` 分别保留自身的 `custDataLst`。省略时为 `undefined`，空列表保留对象。`custData` 按顺序保留重复引用，`tags` 单独保留。解析时不检查目标。
- [自定义放映](../../research/pptx/custom-shows.md)：`custShowLst` 省略为 `undefined`，显式空列表为 `[]`。每项必须声明名称、编号和 `sldLst`，允许空名称和空页列表。放映定义中的 `extLst` 同样区分省略和空列表，不接受 `mod`。正文建议编号唯一，XSD 未约束编号和名称唯一性。因[重复编号或完全同名会提示修复](../../research/pptx/custom-shows.md#边界输入读取与重存)，按第 4 级拒绝这两种情况。名称按原文比较。幻灯片关系 ID 按宿主命名空间读取，拒绝空白值，保留声明顺序和重复引用。不检查目标页或 `showPr` 引用有效性；
- [相册设置](../../research/pptx/presentation.md#相册设置)：`PresentationPart.photoAlbum` 分别保留黑白和题注开关、布局、边框与扩展列表。省略属性不补默认值，不由设置推断照片或幻灯片。
- [智能标记、禁则与修改验证](../../research/pptx/presentation.md#智能标记禁则与修改验证)均不接受宿主 PresentationML 子元素。`smartTags` 仅按宿主关系命名空间读取 `r:id`，裁剪 XML 空白后不得为空，不加载目标。`kinsoku` 要求声明行首与行尾禁用字符，语言可省略，三个字符串均保留空串和首尾空白。
- `modifyVerifier` 保留显式空元素。Strict 仅接受四项公共属性，拒绝十二项 Transitional 专有属性。分别校验枚举、无符号整数与 Base64 词法，Base64 字符串移除 XML 空白，不验证密码。
- **第 3 级第三方兼容（[桌面 PowerPoint 16 实测](../../research/pptx/presentation.md#边界输入读取与重存)）**：
  - 放行 `<p:notesMasterIdLst>` 乱序出现在 `<p:sldIdLst>` 等后续兄弟之后、`<p:extLst>` 之前（保留 `notesMasterId` 并记录 `OUT_OF_ORDER_ELEMENT` 诊断（`element: 'notesMasterIdLst'`）；仍拒绝重复出现或位于 `<p:extLst>` 之后）；
  - 放行 `<p:sldSz>` 非空非标 `type` 值（如 `type="wide"`）：`sldSz.type` 置为 `undefined` 保持公开枚举纯净，原始值记录于 `INVALID_VALUE` 诊断（`element: 'sldSz'`、`attribute: 'type'`）的 `rawValue`（空白串仍抛错）。

### 3.2 公共画布 `CommonSlideData`（`p:cSld`）

包内共享流式读取器 `readCommonSlideData(ctx, tag)` 供幻灯片、版式、母版和备注页复用：

- **模型结构与省略语义**：
  - `CommonSlideData` 区分省略的 `name`（`undefined`）与显式空串 `""`，保留可选背景 `bg`、必填形状树 `spTree` 和扩展列表 `extLst`。
  - `SlideBackground` 以 `type` 区分直接背景 `bgPr`（必填 `fill`、可选 `shadeToTitle` 和 `extLst`）与主题引用 `bgRef`（必填 `idx` 与可选 `color`），保留 `bwMode` 省略态，不解析主题样式矩阵。直接背景的 `effectLst` 复用[绘图效果列表](../drawingml/main.md#4-填充线条图片效果与-3d)，分别保留八种效果的声明。省略时为 `undefined`，[原生空列表](../../research/pptx/common-slide.md#原生写出)保留对象。
  - 根 `<p:spTree>` 与嵌套 `<p:grpSp>` 统一读为 `GroupShapeObject`，`children` 按文档顺序保留六类对象（`sp`、`pic`、`cxnSp`、`grpSp`、`graphicFrame`、`contentPart`）及对象位 `<mc:AlternateContent>`。`Placeholder` 保留 `type`、`orient`、`sz`、`idx` 与 `hasCustomPrompt` 省略态。`SlideGraphic` 保留 `graphicData/@uri` 及直接图表引用 `chartRId`、`chartExRId`，以及直接子元素 `a:tbl` 对应的 [表格声明](../drawingml/main.md#6-表格) `table`。按宿主命名空间和局部名识别，省略为 `undefined`，重复表格报错。
  - [SmartArt 关系](../../research/pptx/diagram.md)按顺序进入 `SlideGraphic.diagramRelIds`，仅收集 `a:graphicData` 的直接子元素 `dgm:relIds`。保留重复声明和显式空串，不查关系表。缺少 `dm` 时拒绝。对 `lo`、`qs`、`cs` 中每个缺失的属性，按第 3 级保留 `undefined` 并分别记录 `MISSING_REQUIRED_ATTRIBUTE`。
  - [OLE 声明](../../research/pptx/ole.md)按出现顺序进入 `SlideGraphic.oleObjects`，无声明时为空数组。保留直接对象和含对象的兼容包装，不选分支。图形数据内最多探查 32 层兼容包装。超限时，Strict 或 Transitional 的 OLE URI 报错，其他 URI 跳过更深的未识别包装，由 `xmlDocument()` 兜底。对象保留嵌入或链接声明、程序标识、关系、尺寸及预览图，解析声明时不解引用或激活载荷。Strict 要求预览图且不允许 `spid`。对 Transitional 中不在任何 Choice 内（包括形状树分支）且无有效 `spid` 的嵌入对象，按[第 4 级实测](../../research/pptx/ole.md#边界输入读取与重存)要求关系 ID 和预览图，关系 ID 沿用公共画布的非空白检查。
  - `nvPr.media` 保留单个 [DrawingML 媒体声明](../drawingml/main.md#3-非视觉属性对象锁定与样式引用)，省略时为 `undefined`。它与同级扩展的关系 ID 可以不同，不能从 `link` 名称推断目标在包外。
  - 公共画布与宿主 Part 共用解析上下文。`spPr.extLst` 中的[隐藏格式](../drawingml/main.md#4-填充线条图片效果与-3d)独立于直接填充和线条。`hiddenLine` 单独使用 `grpFill` 时按[第 3 级](../architecture.md#part-model-校验宽严分级)保留声明，并向宿主记录 `UNEXPECTED_ELEMENT`（[PowerPoint 重存实测](../../research/drawingml/main/hidden-formatting.md#边界输入读取与重存)）。
  - 按[变更跟踪扩展](../../research/pptx/common-slide.md#变更跟踪扩展)的宿主与 URI，在 `cSld.extLst` 读取 `creationId`，在 `nvPr.extLst` 读取 `modId`。各条目必须含唯一对应的 p14 元素和无符号整数 `val`。按校验分级第 2 级保留同页重复修改标识，因[实测](../../research/pptx/common-slide.md#变更标识重存)可打开，不按重存结果去重或移除零值。
  - 仅 `nvPr.extLst` 按[媒体扩展 URI](../../research/pptx/common-slide.md#媒体扩展) 识别 `type: 'media'`，要求其中恰有一个 `p14:media`。宿主未识别的 URI 条目仍为 `type: 'unknown'`。读取 `node` 前应先按 `type` 区分。媒体扩展中的时间保留原始字符串，省略书签列表与显式空列表分别返回 `undefined` 与 `[]`。
  - MS-PPTX 正文要求至少一个关系属性、书签名和时间分别唯一，XSD 无这些约束。[PowerPoint 实测](../../research/pptx/common-slide.md#边界输入读取与重存)三种偏差均可无提示打开。重存保留无关系声明和同名书签，同一时间只剩首个书签。按校验分级第 2 级保留这些声明，不推断来源、不合并书签。裁剪时间 `bad` 触发修复，非法时间按第 4 级报错。
  - 对象的 `cNvPr.hlinkClick` / `hlinkHover` 与文本片段的 `rPr.hlinkClick` / `hlinkMouseOver` 共用 `DrawingHyperlink`。保留省略与显式空字符串的区别，关系检查留给门面。
  - 在 `cNvPr` 与 `nvPr` 之间，形状、图片、连接线、图形框架和组合分别保留必填的 `cNvSpPr`、`cNvPicPr`、`cNvCxnSpPr`、`cNvGraphicFramePr` 和 `cNvGrpSpPr`。这些字段保留各自的锁定声明和扩展。省略的 `cNvSpPr.txBox`、`cNvPicPr.preferRelativeResize` 和锁定属性均为 `undefined`。连接线的 `cNvCxnSpPr.stCxn` 和 `endCxn` 只记录目标 `id` 与连接点 `idx`，不校验目标是否存在。
  - `sp`、`pic` 和 `cxnSp` 的 `style`（`DrawingShapeStyle`）保留线条、填充、效果和字体引用的索引、可选颜色及颜色变换，不解析主题。省略 `<p:style>` 时返回 `undefined`。
  - 各层未知 `<p:ext>` 沿用 `UnknownExtension` 保留独立 `XmlNode`；所有带 `CT_ExtensionListModify` 的对象（`sp`、`pic`、`cxnSp`、`grpSp`、`graphicFrame` 与 `ph`）均暴露 `extLstMod: boolean | undefined`，区分省略与显式布尔值。
- **命名空间、未知命名空间与错误包装**：
  - 按宿主传入的 PresentationML 命名空间自动切换对应的 Strict / Transitional DrawingML Main、Diagram、Chart 与 Relationship 命名空间；扩展图表 `cx:chart` 的 `r:id` 和 `p14:media` 的 `r:embed`、`r:link` 均按扩展架构中的 Transitional `OFFICE_REL_NS` 读取。`p14:extLst` 内的 `p:ext` 使用该架构导入的 Transitional PresentationML 命名空间。
  - 顺序容器（如 `<p:cSld>`、`<p:sp>`、`<p:nvPr>`）内仅严格校验宿主 PML 与 DML 命名空间元素的顺序与基数，非宿主命名空间子元素静默跳过；形状树对象位与 `<mc:Choice>` / `<mc:Fallback>` 内同样只采集宿主 PML 对象与 `<mc:AlternateContent>`，其余命名空间子元素静默跳过（与 XLSX 绘图一致）。
  - 下层抛出的 `DrawingMlError` 统一包装为宿主传入错误码的 `PptxError`，原始错误保留在 `cause` 中。
- **MCE 与递归深度保护**：
  - 对象位 `<mc:AlternateContent>` 遵循[MCE 建模约定](../architecture.md#mcemcalternatecontent建模约定)，保留每个 Choice 的原始 `requires`、按作用域解析的 `requiresNamespaces` 和对象列表，缺失 Fallback 与空 Fallback 分别为 `undefined` 和 `{ objects: [] }`；组合与兼容分支共用递归深度上限 32（对齐 XLSX 绘图）。
- [画布控件](../../research/pptx/common-slide.md#画布控件声明)按顺序进入 `CommonSlideData.controls`，省略时为 `undefined`，空列表为 `[]`。只读取控件属性、扩展和预览图片，保留关系 ID，不加载控件或合并到形状树。非法声明沿用宿主错误码。
- **已校验位置后跳过的未建模载荷**（均可通过所属 Part 的 `xmlDocument()` 无损查看）：
  - `<p:bgPr>` 填充后的 `a:effectDag`；
  - `<p:graphicFrame>` 中除 `<c:chart>`、`<cx:chart>`、`<a:tbl>`、`<dgm:relIds>` 和上述 OLE 声明外的载荷。

### 3.3 `SlidePart`（`p:sld`）

按 Strict / Transitional 根命名空间选择对应的 DrawingML 命名空间。保留 `showMasterSp`、`showMasterPhAnim`、`show` 的省略态。根下按序读取必填 `cSld` 和可选 `clrMapOvr`、`transition`、`timing`、`extLst`，各至多一次，切换也可由根级 MCE 包裹。根级扩展保留 `extLst: readonly SlideExtension[]` 和可选布尔值 `extLstMod`。按[现代批注 URI](../../research/pptx/modern-comments.md)识别 `commentRel`，要求唯一的对应载荷和非空白关系 ID。其他条目仍为 `UnknownExtension`。

`clrMapOvr` 省略时为 `undefined`。出现时 `ColorMappingOverride` 区分 `{ type: 'master' }` 与 `{ type: 'override', mapping: ColorMapping }`，对应唯一的 `a:masterClrMapping` 或 `a:overrideClrMapping`。前者必须没有 DrawingML 子元素，后者校验全部 12 个必填槽位的 `ColorSchemeIndex`，允许一个可选 `a:extLst`，其内容留给 XML Tree。不推导母版颜色。因 `@ooxml-inspector/drawingml` 尚未公开导出 `a:CT_ColorMapping` 读取器，PPTX 在 `src/parts/shared/color-map.ts` 复用 `ColorMapping` 类型并维护独立读取器（同时供母版 `p:clrMap` 复用）。

**[切换声明](../../research/pptx/transition.md)** 在幻灯片、版式和母版各自的 `transition` 上读取，不计算继承。直接声明保留速度、换页条件、标准效果、声音关系和扩展。仅将 p14 命名空间的 `dur` 读为原始时长字符串。按正文时间语法校验，非法输入触发宿主 Part 错误，依据为 PowerPoint 对非法时长的修复提示。

根级 `mc:AlternateContent` 至少一个分支直接含切换时，占用同一个切换位置。`type: 'alternateContent'` 保留全部 Choice 的原始 Requires、解析后的命名空间及可选切换，区分缺少 Fallback 与回退中无切换。各分支均校验，不选择生效项。扩展效果、嵌套包装及其他未建模内容经所属 Part 的 XML Tree 查看。

**[动画构建列表](../../research/pptx/timing.md)** 由三个宿主的 `timing.bldLst` 按声明顺序读取。省略时间线或列表时相应字段为 `undefined`，显式空时间线保留对象，显式空构建列表报错。段落模板列表可为空。保留时间线的扩展与 `extLstMod`。

`SlideBuild.type` 区分段落、图示、嵌入式图表与图形。图形的 `bldSub` 交给 [DrawingML](../drawingml/main.md#8-图形动画构建) 读取。按校验分级第 2 级保留同一形状的重复组 ID，实测可无提示打开，重存会合并。只记录 `spid`、`grpId`，不关联形状和时间节点，不计算播放顺序。

构建列表中的 [MCE 包装](../../research/pptx/timing.md#兼容分支)以 `SlideBuildAlternateContent` 占据原位置，保留各分支的 `builds`、选择条件和解析出的命名空间。区分空回退与无回退，不选择生效分支。沿用形状树的 32 层嵌套上限。

**[时间节点](../../research/pptx/timing.md#时间节点与条件)** 从 `timing.tnLst` 或构建模板的 `tnLst` 进入。前者可省略，模板必须有列表。时间节点列表、条件列表和属性名列表均拒绝显式空容器。时间节点列表允许 MCE 分支，保留所有选择与回退，分支内部可为空。根列表算第 1 层，递归进入子列表或兼容分支时再计一层，超过 32 层触发宿主错误。

`SlideTimeNode.type` 区分容器、行为、音视频和兼容分支。`cTn` 保留原始重复次数、起止条件和迭代间隔。百分比统一用千分之一百分点。行为和媒体分别经 `cBhvr`、`cMediaNode` 读取公共属性与目标。`oleChartEl` 用 `chartType` 表示同名的 XML `type` 属性。节点 ID 与目标只记录声明，不补编号或推算播放结果。

**[动画值与关键帧](../../research/pptx/timing.md#动画值与关键帧)** 在 `anim.tavLst`、`set.to` 和 `animEffect.progress` 中按实际子元素区分值类型，不根据 `valueType` 强转。关键帧列表区分省略与空列表，时间保留千分之一百分点或 indefinite。浮点值校验词法后保留裁剪 XML 空白的字符串，避免 JSON 序列化丢失特殊值。公式、滤镜和字符串表达式原样读取，不求值。即使[重存](../../research/pptx/timing.md#飞入动画与关键帧重存)省略显式默认值，仍区分空公式、indefinite 与未声明。

**[动画变换与命令](../../research/pptx/timing.md#动画变换与命令)** 按节点类型读取 `by`、`from` 和 `to`。运动与缩放用 `SlideAnimationPoint` 保留有符号百分比，颜色变化用 `SlideAnimationColorBy` 区分 RGB 与 HSL。角度保留六万分之一度，路径与点类型保留字符串。命令节点用 `commandType` 表示 XML 的 `type` 属性。按校验分级第 2 级保留 `cmd` 原文，包括[实测可重存](../../research/pptx/timing.md#变换边界与命令重存)的非整数 verb。读取器不执行命令。

### 3.4 `SlideLayoutPart`、`SlideMasterPart` 与 `SlideHeaderFooter`

两类 Part 均按 Strict / Transitional 宿主命名空间严格检查根及其直接 PML 子元素的顺序和基数，除包裹切换的 MCE 外跳过非宿主子元素。切换与时间线复用幻灯片读取器。可选标量不补默认值，画布共用 `CommonSlideData`。不计算占位符继承或主题颜色。

- `SlideLayoutPart`（`p:sldLayout`）依次读取必填 `cSld` 和可选 `clrMapOvr`、`transition`、`timing`、`hf`、`extLst`。`matchingName` 原样保留空串和首尾空白，`type` 仅裁剪 XML 空白并校验 `SlideLayoutType` 的 36 个枚举值。`showMasterSp`、`showMasterPhAnim`、`preserve`、`userDrawn` 按 XML 布尔值读取。
- `SlideMasterPart`（`p:sldMaster`）保留可选布尔属性 `preserve`，依次读取必填 `cSld`、`clrMap`（`ColorMapping` 的 12 个槽位）和可选 `sldLayoutIdLst`、`transition`、`timing`、`hf`、`txStyles`、`extLst`。`sldLayoutIds` 仅记录版式引用，容器省略或为空时均没有引用，返回 `[]`。每个 `SlideLayoutIdEntry` 的可选 `id` 在 2147483648–4294967295 内且同列表不得重复，必填 `r:id` 按宿主关系命名空间读取，裁剪 XML 空白后不得为空。条目的 `extLst` 为 `CT_ExtensionList`，不接受 `mod`。
- `SlideMasterPart.txStyles` 省略时为 `undefined`。出现时按序读取宿主 PML 命名空间下的 `titleStyle`、`bodyStyle`、`otherStyle` 和 `extLst`，各至多一次（非宿主子元素静默跳过），不计算继承。空的 `<p:txStyles/>` 保留为 `SlideMasterTextStyles` 对象，三项 `DrawingTextListStyle` 均为 `undefined`，扩展列表为 `[]`。这里的 `p:extLst` 不接受 `mod`。
- `SlideHeaderFooter`（`p:hf`）保留 `sldNum`、`hdr`、`ftr`、`dt` 四个可选布尔值。页眉页脚和两个 Part 根节点的 `extLst` 均为 `CT_ExtensionListModify`，保留 `extLstMod` 省略态。版式和幻灯片母版根级识别各自的 [`sldGuideLst`](../../research/pptx/guides.md)，其他扩展与页眉页脚扩展保留为 `UnknownExtension`。

### 3.5 `NotesSlidePart`（`p:notes`）

按 Strict / Transitional 的 `CT_NotesSlide` 读取备注页。根上仅允许两个无命名空间的布尔属性 `showMasterSp` 和 `showMasterPhAnim`，省略时保留 `undefined`。按序读取必填的 `cSld`（`CommonSlideData`）、可选的 `clrMapOvr`（`ColorMappingOverride`）与 `extLst`（`CT_ExtensionListModify`），各至多一次。拒绝 `transition`、`timing`、`hf` 等未允许的宿主 PML 子元素，跳过非宿主子元素。

根级 `extLst` 省略时返回空数组，`NotesSlideExtension` 以 `UnknownExtension` 保留扩展节点，`extLstMod` 保留布尔值或省略态。备注正文与页码字段保留在各自形状的 `txBody` 中，不合并文本或计算备注母版继承。

### 3.6 `NotesMasterPart` 与 `HandoutMasterPart`

两类母版按 Strict / Transitional 宿主命名空间依次读取必填的 `cSld`（`CommonSlideData`）、`clrMap`（`ColorMapping`）与可选的 `hf`（`SlideHeaderFooter`）。仅备注母版在此后允许可选的 `notesStyle`（`DrawingTextListStyle`）。省略的页眉页脚与备注样式保留 `undefined`，显式空样式保留对象，不计算继承。

末尾可选的 `extLst` 保留 `extLstMod` 布尔值或省略态，省略列表返回 `[]`。备注母版和讲义母版根级均按各自 URI 识别 [`sldGuideLst`](../../research/pptx/guides.md)，其他扩展保留为 `UnknownExtension`。各子元素至多一次，跳过非宿主子元素，拒绝 `transition`、`timing` 等非法 PML 子元素。

### 3.7 `PresentationPropertiesPart`（`p:presentationPr`）

[规范与重存实测](../../research/pptx/presentation-properties.md)表明，虽然规范要求一个属性 Part，PowerPoint 也能打开没有该关系和 Part 的包。沿用单条关系入口的缺省规则，缺少关系时返回 `undefined`，不猜路径或生成默认对象。

`prnPr` 与 `showPr` 保留打印、放映声明。放映方式和范围是两个独立的可选选择组，不用 `firstSlideNum` 改写范围，不解引用自定义放映。画笔颜色与最近颜色复用 DrawingML，`clrMru` 省略时为 `undefined`，显式空容器为 `[]`，保持文档顺序和重复项。仅 Transitional 接受开头的 `htmlPubPr` 与 `webPr`，校验位置和基数后跳过，内容可经 `xmlDocument()` 查看。

按宿主、URI 和扩展元素的命名空间与名称识别[图片保存设置](../../research/pptx/presentation-properties.md#图片保存设置)及[放映与图表扩展](../../research/pptx/presentation-properties.md#放映与图表扩展)。每个已知条目要求恰有一个对应元素。不归并重复条目。当前宿主未识别的 URI 按 `type: 'unknown'` 保留节点，读取 `node` 前须按 `type` 区分。

- 根级 `extLst` 中的 `discardImageEditData` 与 `defaultImageDpi` 分别保留显式布尔值和无符号整数。`chartTrackingRefBased` 保留布尔值，不推算图片分辨率或图表更新结果。
- `showPr.extLst` 中的 `browseMode.showStatus` 省略时保留 `undefined`，与标准 `browse.showScrollbar` 独立。`showMediaCtrls.val` 必填。`laserClr.color` 按扩展架构复用 Transitional DrawingML 颜色读取器，不与画笔颜色合并。

### 3.8 `ViewPropertiesPart`（`p:viewPr`）

按[视图属性声明](../../research/pptx/view-properties.md)保留六种视图、网格间距和扩展，不推算实际窗口布局。普通窗格比例按千分之一百分点表示。XSD 的百分号分支可匹配 `100.01%`，但正文上限为 100%，实测越界触发修复，按第 4 级拒绝。

缩放沿用 DrawingML 的 `DrawingScale2D`，分子和分母分别为十进制字符串。保留零分母，不按重存结果改写比例。参考线位置区分整数与带单位的长度，大纲条目只记录关系 ID。参考线和大纲页列表省略时为 `undefined`，显式空容器为 `[]`。

### 3.9 `AuthorsPart`（`p188:authorLst`）

[现代批注作者](../../research/pptx/authors.md)与传统 `commentAuthors` 分开。只读取作者声明，不解析用户身份、合并条目或核对批注引用。按[重存实测](../../research/pptx/authors.md#边界输入读取与重存)保留空列表、重复作者和缩写省略态。GUID 按 token 处理，含小写十六进制字母时按第 3 级保留大小写并记录 `INVALID_VALUE`。作者的 `extLst` 区分省略和空列表，未知条目保留独立节点。

### 3.10 `ModernCommentsPart`（`p188:cmLst`）

[现代批注](../../research/pptx/modern-comments.md)保留各自的锚点、位置、回复、正文、任务属性和扩展，不查找作者、选中对象或合并线程。批注和回复的正文由 DrawingML 读取，创建时间按 XML 日期时间校验并保留时区和精度。省略的回复列表、指派列表和扩展为 `undefined`，与显式空列表区分。省略状态不补 `active`。完成度按 XSD 百分比词法读取为千分之一百分点，不按正文上限截断。

`anchors` 依 XSD 选择组保留同类锚点及其顺序。定位列表按通配结构提取已建模的文档、页、母版、版式、绘图对象和文本范围条目，不推导目标有效性或校验整条 ABNF 路径。未识别的路径条目由 `xmlDocument()` 查看。

### 3.11 `LegacyCommentAuthorsPart` 与 `LegacyCommentsPart`

[传统批注](../../research/pptx/legacy-comments.md)按文件顺序保留作者和批注，允许空表。保留作者编号与批注索引，不据此去重、关联作者或合并现代批注。正文保留字符串，位置沿用 DrawingML 坐标，时间校验后保留时区与小数秒精度。作者与批注的扩展列表均区分省略和空列表，批注扩展的 `mod` 单独保留。

### 3.12 `ExtendedPropertiesPart` 与 `CustomPropertiesPart`

[文档属性](../../research/pptx/doc-props.md)由包根关系定位。扩展属性匹配 Transitional 的 `extended-properties` 和 Strict 的 `extendedProperties`，自定义属性匹配 `custom-properties` 和 `customProperties`。仅匹配各自完整的关系 URI，不猜文件路径。两个 Part 分别按根命名空间选择同版的 `vt` 命名空间。

- `ExtendedPropertiesPart` 保留 27 个原名字段，顺序不限，不接受重复项。省略为 `undefined`，显式空字符串为 `''`。按声明读取 `Slides`、`Notes` 等计数，不与实际页数核对。`HeadingPairs` 和 `HLinks` 保留 `variant` 向量，`TitlesOfParts` 保留 `lpstr` 向量，不解释本地化组名。`DigSig` 保留去除 XML 空白的 Base64 字符串。
- `CustomPropertiesPart.properties` 按文档顺序返回 `CustomProperty`，允许空列表。校验 `fmtid` 的 GUID 格式，按正文要求校验 `pid` 的范围（2–2147483647）并拒绝重复的 `(fmtid, pid)`。保留可选的 `name` 和 `linkTarget`，不解析链接。每项恰有一个变体值，不允许直接包装 `vt:variant`。
- 两者共用包内的 `DocPropVariant` 读取器。向量与数组校验基元类型、元素数量和边界，保留嵌套结构，递归深度限制为 32。`i8` 和 `ui8` 以十进制字符串返回，`decimal` 保留去掉首尾 XML 空白的十进制文本，`r4` 按单精度读取。日期时间保留原有时区和精度。

## 4. 错误边界（`PptxError` 与下层错误透出）

- **透出下层错误**：底层 ZIP/OPC 错误（`OpcError`）、XML 语法/UTF-8 错误（`XmlError`），以及 `tableStyles()` / `diagramData()` / `diagramDrawings()` / `diagramLayouts()` / `diagramColors()` / `diagramQuickStyles()` 关系/结构非法（`INVALID_DRAWING`）、`theme()` / `themeOverride()` / `slideLayoutThemeOverride()` / `notesSlideThemeOverride()` / `chartThemeOverride()` / `notesMasterTheme()` / `handoutMasterTheme()` 关系/结构非法（`INVALID_THEME`）与 `charts()` / `chartExs()` / `chartStyle()` / `chartColorStyle()` / `chartDrawing()` / `chartExternalData()` / `FGraphicFrame.chart()` / `chartEx()` 关系或结构非法（`INVALID_CHART`）触发的 `DrawingMlError` 均原样透出（`DrawingMlError` 由本包重导出）。
- **包装内部 DrawingML 错误**：嵌入字体属性、传统批注的位置、现代批注的位置与正文、动画值中的颜色、时间节点百分比与图形目标、图形动画构建、扩展参考线的颜色与位置、视图属性中的几何值、演示文稿属性中的颜色、各 Part 画布（`p:cSld`）与文本样式（`defaultTextStyle` / `txStyles` / `notesStyle`）内部遇到 `DrawingMlError` 时，统一包装为宿主 Part 对应的 `PptxError` 并保留 `cause`。
- **单 Part 领域错误**：各 PresentationML Part 的关系异常（缺失目标、外部目标、类型不符、多条单值关系）及 Part 内部结构/词法错误，统一抛出与该 Part 1:1 对应的 `PptxError('INVALID_<PART>')`（完整错误码定义见 [packages/pptx/src/errors.ts](../../../packages/pptx/src/errors.ts)；画布对象关系解引用错误见 [facade.md](./facade.md#4-关系解引用与错误边界)）。
- **批注作者引用**：传统批注缺少对应作者时，`slide.legacyComments()` 以批注 Part 路径抛出 `INVALID_COMMENTS`。现代批注与回复允许 `author` 为 `undefined`。作者表自身的关系或声明错误沿用 `INVALID_COMMENT_AUTHORS` 或 `INVALID_AUTHORS`。
- **文档属性**：扩展属性和自定义属性分别使用 `INVALID_EXTENDED_PROPERTIES` 与 `INVALID_CUSTOM_PROPERTIES`。同类包根关系重复（含两种 URI 并存）或指向外部时报告 `/_rels/.rels`。缺失目标时报告解析出的目标路径，无法取得时报告 `/_rels/.rels`。结构与词法错误报告所属 Part 路径。
- **非单 Part 1:1 的特例错误码**：

| `PptxError.code` | 触发条件 |
| --- | --- |
| `MISSING_PRESENTATION` | 包根关系中找不到 `officeDocument` 目标 Part，或该关系指向外部/缺失目标 |
| `MISSING_SLIDE_PART` | 访问幻灯片时关系缺失、指向外部、类型不符或目标 Part 缺失 |

## 5. 解析规则实测依据索引

1. [presentation.md](../../research/pptx/presentation.md)：主 Part 定位、Strict/Transitional 命名空间、0 页幻灯片合法性、`<p:sldIdLst>` 文档顺序决定页序、`sldSz` 宽屏与 4:3 的 `type` 写出差异、`firstSlideNum` 及默认文本样式。
2. [common-slide.md](../../research/pptx/common-slide.md)：公共画布、背景、形状树、非视觉属性与锁定、样式引用、占位符与原生扩展。
3. [slide.md](../../research/pptx/slide.md)：单页关系（含标准图表与扩展图表）、根级声明、颜色映射、隐藏幻灯片与页码编号。
4. [slide-layout.md](../../research/pptx/slide-layout.md)：版式类型、画布名称、页眉页脚与母版关系。
5. [slide-master.md](../../research/pptx/slide-master.md)：母版颜色映射、版式引用、文本样式（`txStyles`）与主题关系。
6. [notes-slide.md](../../research/pptx/notes-slide.md)：备注页关系、根级声明与演讲者备注占位符。
7. [notes-handout-master.md](../../research/pptx/notes-handout-master.md)：备注与讲义母版的关系、画布、颜色映射与备注文本样式。
8. [presentation-properties.md](../../research/pptx/presentation-properties.md)：属性 Part 的定位、打印设置和窗口放映范围。
9. [view-properties.md](../../research/pptx/view-properties.md)：窗格比例、视图缩放、原点与参考线。
10. [guides.md](../../research/pptx/guides.md)：演示文稿、版式和母版的扩展参考线。
11. [custom-shows.md](../../research/pptx/custom-shows.md)：自定义放映顺序、名称与标识。
12. [ole.md](../../research/pptx/ole.md)：嵌入对象关系、兼容分支与预览图。
13. [sections.md](../../research/pptx/sections.md)：节名、节标识与页列表。
14. [authors.md](../../research/pptx/authors.md)：现代批注作者与身份标识。
15. [modern-comments.md](../../research/pptx/modern-comments.md)：现代批注关系、锚点和回复。
16. [legacy-comments.md](../../research/pptx/legacy-comments.md)：传统批注、作者表与隐式关系。
17. [embedded-fonts.md](../../research/pptx/embedded-fonts.md)：嵌入字体与各字形引用。
18. [customer-data.md](../../research/pptx/customer-data.md)：自定义数据列表与标签引用。
19. [doc-props.md](../../research/pptx/doc-props.md)：包根关系、扩展属性原生写出与自定义属性重存。
20. [hyperlinks.md](../../research/drawingml/main/hyperlinks.md)：对象与字符超链接、指定页动作的关系类型及省略或置空关系 ID 的实测差异。
