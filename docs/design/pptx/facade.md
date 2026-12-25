# `@ooxml-inspector/pptx` Facade 专项设计

本文档定义 `@ooxml-inspector/pptx` 的 **Facade（高层只读语义门面，`src/facade/*`）** 的公开契约、MCE 展开清单与关系解引用边界。模块总览与 Part Model 见 [README.md](./README.md)，跨格式通用规则见 [Facade 设计通用规范](../architecture.md#facade-设计通用规范) 与 [MCE 建模约定](../architecture.md#mcemcalternatecontent建模约定)，规范术语见 [CONTEXT.md](../../../CONTEXT.md)。

## 1. 职责边界

Facade 运行在 Part Model 纯只读内存对象之上，不重新解析 XML，也不向 Part Model 回写派生状态。

- **只暴露规范与实测依据明确的语义**：补全 ECMA-376 定义的默认值（`FPresentation.firstSlideNum`、`FSlide.hidden`、版式类型和各画布的布尔属性、五类可视化对象的 `hidden`、`FShape.isTextBox` 与表格单元格的跨度和合并标志），提供形状与单元格的纯文本转换（`FShape.text()` 和 `FTableCell.text()` 均复用 `drawingTextBodyToPlainText`），并按需解引用画布对象上的超链接、图片、图表与内容部件关系。
- **保留组合层级**：各画布的 `objects()` 与 `FGroupShape.children()` 按 `<p:spTree>` / `<p:grpSp>` 声明顺序返回树形结构，不隐式拍平嵌套组合（组合内部坐标位于组合自身的 `chOff` / `chExt` 坐标系下）。`shapes()` 与 `pictures()` 是直接顶层对象的显式子集投影。
- **三层下钻入口**：Part 级下钻统一经 `.parts`，元素级下钻统一经 `.partModel`，XML Tree 与 OPC 容器经 `xmlDocument()`、`rawPart`、`rawPackage` 访问。

图形框引用的图表有两组读取入口。`SlideParts` 与 `SlideLayoutParts` 的文件级入口 `charts()` 和 `chartExs()` 收集所有分支，保留声明顺序和重复引用；对象级入口 `FGraphicFrame.chart(): ChartPart | undefined` 和 `FGraphicFrame.chartEx(): ChartExPart | undefined` 只读取当前框架中对应的引用。收集图表的文件级入口统一采用复数命名（与 XLSX 的 `ws.parts.charts()` / `ws.parts.chartExs()` 对齐），以与对象级单值方法区分。

## 2. MCE（`mc:AlternateContent`）支持的 `Requires` 命名空间清单

遵循[跨格式 MCE 建模约定](../architecture.md#mcemcalternatecontent建模约定)，各画布的 `objects()` 与 `FGroupShape.children()` 按 ECMA-376 Part 3 §10.2.1–3 递归展开对象位 `<mc:AlternateContent>`。按文档顺序选第一个所有 `requiresNamespaces` 均在下方支持清单内的 `Choice`，无匹配则用 `Fallback`（省略 `Fallback` 则展开为空）。

`@ooxml-inspector/pptx` 当前支持的 `Requires` 命名空间清单按当前画布 Part 的根命名空间对应匹配。幻灯片、版式、母版与备注页均在流式读取时记录自身变体，不依赖主 Part 或来源页的命名空间。

- **Transitional 画布**：
  - `http://schemas.openxmlformats.org/presentationml/2006/main`（PresentationML）
  - `http://schemas.openxmlformats.org/drawingml/2006/main`（DrawingML Main）
  - `http://schemas.openxmlformats.org/drawingml/2006/chart`（DrawingML Chart）
  - `http://schemas.openxmlformats.org/officeDocument/2006/relationships`（Office Relationships）
- **Strict 画布**：
  - `http://purl.oclc.org/ooxml/presentationml/main`
  - `http://purl.oclc.org/ooxml/drawingml/main`
  - `http://purl.oclc.org/ooxml/drawingml/chart`
  - `http://purl.oclc.org/ooxml/officeDocument/relationships`
- **ChartEx 扩展（Transitional 与 Strict 均匹配）**：
  - `http://schemas.microsoft.com/office/drawing/2014/chartex`（`cx:chart` 载荷命名空间）
  - `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex`（`cx1`）
  - `http://schemas.microsoft.com/office/drawing/2015/10/21/chartex`（`cx2`，漏斗图）
  - `http://schemas.microsoft.com/office/drawing/2016/5/10/chartex`
  - `http://schemas.microsoft.com/office/drawing/2016/5/13/chartex`

ChartEx 清单与 [XLSX 绘图对象门面](../xlsx/facade/drawing.md)一致。`Choice/@Requires` 按前缀绑定的 URI 匹配，前缀可重命名。2015 年和 2016 年的 URI 仅用于分支选择，`<cx:chart>` 载荷仍只按 MS-ODRAWXML §5.22 的 2014 年命名空间读取（见[Excel 绘图分支调研](../../research/xlsx/drawing-alternatives.md)）。

若 `Requires` 包含不支持的命名空间（如 `p14`、`a14`、`asvg`），继续检查后续分支。需要检查未命中分支时，经各容器 `.parts` 下的 `cSld.spTree` 或容器的 `xmlDocument()` 读取。`slide.parts.chartExs()` 仍按声明顺序收集全部分支的扩展图表。

## 3. 核心 API 契约

### 3.1 工具函数重导出

```ts
export { drawingTextBodyToPlainText } from '@ooxml-inspector/drawingml';
```

### 3.2 `FPresentation`、`FSection` 与 `openPresentation`

```ts
export type OpenPresentationOptions = OpenPackageOptions;
export function openPresentation(bytes: Uint8Array, options?: OpenPresentationOptions): FPresentation;

export interface PresentationSlideEntry {
    readonly index: number;
    readonly id: number;
    readonly rId: string;
}

export interface PresentationParts {
    readonly presentation: PresentationPart;
    embeddedFonts(): readonly Part[];
    slideMasters(): readonly SlideMasterPart[];
    slideLayouts(): readonly SlideLayoutPart[];
    notesMaster(): NotesMasterPart | undefined;
    notesMasterTheme(): ThemePart | undefined;
    handoutMaster(): HandoutMasterPart | undefined;
    handoutMasterTheme(): ThemePart | undefined;
    theme(): ThemePart | undefined;
    presentationProperties(): PresentationPropertiesPart | undefined;
    authors(): AuthorsPart | undefined;
    legacyCommentAuthors(): LegacyCommentAuthorsPart | undefined;
    tags(source: Part, rId: string): TagsPart;
    embeddedImage(source: Part, rId: string): Part;
    viewProperties(): ViewPropertiesPart | undefined;
    tableStyles(): TableStylesPart | undefined;
    chartDrawing(chart: ChartPart): ChartDrawingPart | undefined;
    chartExternalData(chart: ChartPart | ChartExPart): Part | undefined;
    chartStyle(chart: ChartPart | ChartExPart): ChartStylePart | undefined;
    chartColorStyle(chart: ChartPart | ChartExPart): ChartColorStylePart | undefined;
    chartThemeOverride(chart: ChartPart | ChartExPart): ThemeOverridePart | undefined;
    coreProperties(): CoreProperties | undefined;
    extendedProperties(): ExtendedPropertiesPart | undefined;
    customProperties(): CustomPropertiesPart | undefined;
}

export class FPresentation {
    readonly slideSize: SlideSize | undefined;
    readonly notesSize: NotesSize;
    readonly firstSlideNum: number;
    readonly slideCount: number;
    readonly slideEntries: readonly PresentationSlideEntry[];
    readonly parts: PresentationParts;
    readonly rawPackage: Package;
    readonly rawPart: Part;

    static open(bytes: Uint8Array, options?: OpenPresentationOptions): FPresentation;
    /** 先汇总 rawPackage.diagnostics()（全部 .rels，按归档顺序），再按首次加载顺序汇总已缓存业务 Part 的诊断，不触发额外解析。 */
    diagnostics(): readonly PartDiagnostic[];
    slideMasters(): readonly FSlideMaster[];
    slideLayouts(): readonly FSlideLayout[];
    sections(): readonly FSection[];
    author(id: string): PresentationAuthor | undefined;
    legacyCommentAuthor(id: number): LegacyCommentAuthor | undefined;
    slides(): readonly FSlide[];
    slideAt(index: number): FSlide | undefined;
    slideById(id: number): FSlide | undefined;
    xmlDocument(): XmlDocument;
}

export class FSection {
    readonly id: string;
    readonly name: string;
    readonly slideIds: readonly number[];
    readonly partModel: PresentationSection;

    slides(): readonly FSlide[];
}
```

- `FPresentation.firstSlideNum` 在 XML 省略 `firstSlideNum` 时补全规范默认值 `1`；原始声明可通过 `pres.parts.presentation.firstSlideNum` 检查（省略时为 `undefined`）。
- `pres.sections()` 按唯一的 `type: 'sectionLst'` 扩展中的声明顺序返回节。未声明时返回 `[]`。首次成功枚举后缓存数组，不读取幻灯片 Part。`FSection.partModel` 指向原始节声明，`id`、`name` 和 `slideIds` 分别取自其 `id`、`name` 和 `sldIdLst`，保留空名称、同名节和空节。
- [PowerPoint 实测](../../research/pptx/sections.md#多个根级节列表扩展)中，两个根级节列表扩展无论标识互不重叠还是完全重复，均提示修复。按[第 4 级](../architecture.md#part-model-校验宽严分级)处理，`pres.sections()` 遇到第二个节列表扩展时立即抛出 `PptxError('INVALID_PRESENTATION')`，错误路径指向演示文稿主 Part。`pres.parts.presentation.extLst` 仍逐项保留扩展，节 GUID 和页标识的唯一性校验仍限于各自的列表。
- `section.slides()` 按 `slideIds` 顺序逐项调用 `pres.slideById(id)`，只加载命中的页并复用 `FSlide` 实例。[PowerPoint 实测](../../research/pptx/sections.md#边界输入读取与重存)中，引用不存在的页标识时打开无提示，重存会改写页列表。`slideIds` 保留全部声明。门面跳过悬空标识，不推断未归属页的归属，因此各节 `section.slides()` 的并集不保证覆盖全部幻灯片。要枚举全部幻灯片，请使用 `pres.slides()`。已命中的页若关系损坏则立即抛出 `PptxError('MISSING_SLIDE_PART')`，解析错误原样透出。仅在全部命中页加载成功后缓存列表，失败可重试。
- `slideEntries` 按 `sldIdLst` 文档顺序暴露 0-based `index`、`id` 与 `rId`，不触发幻灯片 Part 读取。`slideAt(index)` 对非整数或越界位置返回 `undefined`，`slideById(id)` 未命中时同样返回 `undefined`。`slides()` 按文档顺序加载全部条目并缓存成功结果。
- `pres.parts.extendedProperties()` 和 `pres.parts.customProperties()` 按[包根文档属性关系](./README.md#312-extendedpropertiespart-与-custompropertiespart)独立加载，缓存成功结果和缺少关系的 `undefined`，失败可重试。
- `pres.parts.presentationProperties()` 按主 Part 的 `presProps` 关系读取。无关系返回 `undefined`。重复关系、外部目标、目标缺失或属性结构错误在访问时抛出 `PptxError('INVALID_PRESENTATION_PROPERTIES')`。
- `pres.parts.embeddedFonts()` 按 `embeddedFontLst` 中各字体的常规、粗体、斜体、粗斜体声明顺序定位内部 `font` 关系目标，省略的字形跳过，保留重复引用。无声明返回空数组，成功后缓存。缺失关系、错误类型、外部目标或目标不存在时抛出 `INVALID_PRESENTATION`，失败可重试。不解析字体数据。
- `pres.parts.authors()` 仅沿主 Part 的现代批注作者内部关系读取。无关系返回 `undefined`。多条关系、外部目标、缺失目标或作者结构错误在访问时抛出 `PptxError('INVALID_AUTHORS')`。
- `pres.parts.legacyCommentAuthors()` 仅读取主 Part 的传统 `commentAuthors` 内部关系。无关系返回 `undefined`，多条关系、外部目标、缺失目标或非法声明在访问时抛出 `PptxError('INVALID_COMMENT_AUTHORS')`。
- `pres.parts.tags(source, rId)` 使用声明所在部件的 `rawPart` 和 `custDataLst.tags.rId`，沿包内 `tags` 关系按需读取，按目标复用。不同包的来源、关系错误、缺失目标或非法标签声明抛出 `PptxError('INVALID_TAGS')`。不按名称去重或跨部件合并。
- `pres.parts.embeddedImage(source, rId)` 只检查来源属于本包、关系类型为 `image` 且目标为存在的内部部件，返回原始 OPC `Part`。由调用者提供声明所在部件的 `rawPart` 和嵌入关系 ID，不推断来源或验证图片内容。不同包、关系缺失、类型错误或外部目标以来源路径抛出 `PptxError('INVALID_IMAGE')`，缺失的包内目标报告目标路径。
- `pres.parts.viewProperties()` 按主 Part 的 `viewProps` 关系读取。无关系返回 `undefined`。重复关系、外部目标、目标缺失或视图结构错误在访问时抛出 `PptxError('INVALID_VIEW_PROPERTIES')`。
- `pres.parts.chartDrawing(chart)` 只接受本演示文稿已加载的普通图表实例。按 `userShapesRId` 解析图表自己的内部 `chartUserShapes` 关系，按目标路径缓存[图表绘图](../drawingml/charts.md#图表绘图)。没有声明时返回 `undefined`，不扫描其他关系，不并入幻灯片形状。实例不符、关系错误、外部或缺失目标、非法绘图结构均报 `INVALID_CHART`，XML 语法错误原样透出。
- `pres.parts.chartExternalData(chart)` 只接受本演示文稿实际加载的普通或扩展图表。按 [`externalData` 的显式引用](../../research/pptx/chart-relationships.md#嵌入工作簿关系)查找图表自身的 `package` 或 `oleObject` 关系，返回原始 OPC `Part`，不解析载荷。两份规范正文列出 Transitional 地址，读取器沿用演示文稿的关系匹配规则，兼容 Strict 地址。省略声明或关系合法但指向外部时返回 `undefined`。外来图表、关系缺失或类型错误按图表路径抛出 `DrawingMlError('INVALID_CHART')`，内部目标缺失时报告目标路径。
- `pres.parts.chartStyle(chart)` 和 `chartColorStyle(chart)` 只接受本演示文稿实际加载的普通或扩展图表实例。分别沿图表自身的[样式与配色关系](../../research/pptx/chart-relationships.md)查找目标。每类合计只允许一条内部关系，缺少时返回 `undefined`。外来图表、同类多条关系（含跨年份重复）、外部或缺失目标在访问时抛出 `DrawingMlError('INVALID_CHART')`。不同图表引用同一路径时共享同类实例，不应用样式。
- `pres.parts.chartThemeOverride(chart)` 兼容读取[图表自己的主题覆盖](../../research/pptx/chart-relationships.md#图表的主题覆盖)。只接受本演示文稿实际加载的普通或扩展图表实例，否则抛出 `INVALID_CHART`。无关系返回 `undefined`。多条关系、外部或缺失目标、非法覆盖声明触发 `INVALID_THEME`。按目标路径复用，不回退或合并。
- `pres.parts.tableStyles()` 仅读取主 Part 直接关联的表格样式。无关系返回 `undefined`，空列表保留默认 ID。重复、外部或目标缺失的关系在访问时抛出 `DrawingMlError('INVALID_DRAWING')`。
- `pres.parts.slideMasters()` 与 `slideLayouts()` 分别按 `sldMasterIds` 和各母版 `sldLayoutIds` 文档顺序查找内部关系，保留重复引用，无声明返回 `[]`；`notesMaster()` / `handoutMaster()` 仅沿主 Part 对应 `rId` 查找，引用省略时缓存 `undefined`，不扫描未引用关系；`theme()` 仅读取主 Part 直接关联的 `theme`。
- `pres.parts.notesMasterTheme()` 与 `handoutMasterTheme()` 分别沿主 Part 引用的[备注母版和讲义母版](../../research/pptx/notes-handout-master.md#跨部件关系)查找唯一的内部主题。缺少母版声明或主题关系返回 `undefined`，不回退到主 Part 主题。母版加载错误原样透出，主题关系重复、外部目标、缺失目标或主题结构错误按 `theme()` 的规则抛出 `DrawingMlError('INVALID_THEME')`。

### 3.3 `FSlide` 与 `SlideParts`

```ts
export interface SlideParts {
    readonly slide: SlidePart;
    charts(): readonly ChartPart[];
    chartExs(): readonly ChartExPart[];
    diagramData(): readonly DiagramDataPart[];
    diagramDrawings(): readonly DiagramDrawingPart[];
    diagramLayouts(): readonly DiagramLayoutPart[];
    diagramColors(): readonly DiagramColorsPart[];
    diagramQuickStyles(): readonly DiagramQuickStylePart[];
    embeddedObjects(): readonly Part[];
    embeddedPictures(): readonly Part[];
    embeddedSvgPictures(): readonly Part[];
    shapeMedia(): readonly Part[];
    modernComments(): readonly ModernCommentsPart[];
    legacyComments(): LegacyCommentsPart | undefined;
    notesSlide(): NotesSlidePart | undefined;
    notesMaster(): NotesMasterPart | undefined;
    notesMasterTheme(): ThemePart | undefined;
    slideLayout(): SlideLayoutPart | undefined;
    slideMaster(): SlideMasterPart | undefined;
    theme(): ThemePart | undefined;
    themeOverride(): ThemeOverridePart | undefined;
    slideLayoutThemeOverride(): ThemeOverridePart | undefined;
    notesSlideThemeOverride(): ThemeOverridePart | undefined;
}

export class FSlide {
    readonly index: number;              // sldIdLst 中从 0 开始的位置
    readonly slideId: number;            // sldId/@id
    readonly slideNumber: number;        // 展示页码：pres.firstSlideNum + index（隐藏页仍占号，见 slide.md 实测）
    readonly hidden: boolean;            // parts.slide.show === false（ECMA-376 §19.3.1.38 默认可见）
    readonly path: string;
    readonly rawPart: Part;
    readonly parts: SlideParts;

    layout(): FSlideLayout | undefined;
    notesSlide(): FNotesSlide | undefined;
    legacyComments(): readonly FLegacyComment[];
    modernComments(): readonly FModernComment[];

    /** 按 <p:spTree> 声明顺序返回顶层对象（已按第 2 节规则展开 MCE，保留组合层级）。 */
    objects(): readonly FSlideObject[];

    /** 直接顶层形状子集投影（等价于 objects().filter((o): o is FShape => o.kind === 'shape')）。 */
    shapes(): readonly FShape[];

    /** 直接顶层图片子集投影（等价于 objects().filter((o): o is FPicture => o.kind === 'picture')）。 */
    pictures(): readonly FPicture[];

    xmlDocument(): XmlDocument;
}
```

- `slideNumber` 实测依据见 [slide.md](../../research/pptx/slide.md#隐藏幻灯片与页码编号)；`FShape`、`FPicture`、`FConnector`、`FGroupShape`、`FGraphicFrame` 上的 `placeholder` 原样透出 Part Model 的 `Placeholder` 声明（按 ECMA-376 Part 1 §19.3.1.36，省略 `type` 时规范默认语义为 `'obj'`）。
- `slide.parts.notesSlide()` 仅沿当前页 `notesSlide` 关系加载（不依赖主 Part `notesMasterId`，不按页序推断路径）；`notesMaster()` 从 `notesSlide()` 查找唯一内部 `notesMaster` 关系，不回退到主 Part 的引用。`slide.parts.notesMasterTheme()` 仅经此备注母版查找主题，关系校验与 `pres.parts.notesMasterTheme()` 相同。两条路径独立查找，同一目标按规范路径共享实例。
- `slide.parts.slideLayout()` → `slideMaster()` → `theme()` 沿“单页 → 版式 → 母版 → 主题”逐级关系查找，`theme()` 不回退到主 Part 的主题，也不合并 `themeOverride`。
- `slide.parts.themeOverride()`、`slideLayoutThemeOverride()`、`notesSlideThemeOverride()` 分别沿幻灯片、版式、备注页的唯一内部关系读取[主题覆盖部件](../../research/drawingml/theme.md#主题覆盖部件)，不互相回退。缺少来源或关系时返回 `undefined`。版式、备注页沿用各自加载错误。重复、外部或目标缺失的覆盖关系以及非法覆盖声明触发 `INVALID_THEME`。按目标路径复用成功结果，失败可重试。
- `slide.parts.modernComments()` 按根扩展中 `commentRel` 的声明顺序读取内部 `http://schemas.microsoft.com/office/2018/10/relationships/comments` 关系，保留重复引用，未声明时返回空数组。关系错误或批注结构非法在访问时抛出 `PptxError('INVALID_MODERN_COMMENTS')`，不加载作者列表。
- `slide.parts.legacyComments()` 仅读取当前幻灯片的传统 `comments` 内部关系。无关系返回 `undefined`，多条关系、外部目标、缺失目标或非法声明在访问时抛出 `PptxError('INVALID_COMMENTS')`。
- `slide.parts.embeddedSvgPictures()` 按与主图片相同的遍历范围收集 `p:pic` 下各 [SVG 扩展](../../research/drawingml/main/svg.md)的 `r:embed`，保留扩展顺序和重复引用。仅链接的条目跳过，不回退到主图片，不检查 MIME 或载荷。显式嵌入引用缺失关系、类型错误或目标为外部时，以幻灯片路径抛出 `PptxError('INVALID_SLIDE')`，包内目标缺失时报告目标路径。两个入口独立加载并缓存成功结果。
- `slide.parts.embeddedPictures()` 按声明顺序遍历全部兼容分支、组合和 [OLE 预览图](../../research/pptx/ole.md)，保留重复引用。只读取 `p:pic/p:blipFill/a:blip` 自身的 `r:embed`，不收集 `r:link`、图片扩展、形状或背景填充。单条引用沿用 `FPicture.imagePart()` 的关系类型、内部目标与报错规则。返回原始 OPC `Part`，不读取图片字节，全部成功后缓存数组。
- `slide.parts.shapeMedia()` 收集本页形状树中 `p:nvPr` 的包内音视频目标。按声明顺序遍历根组合、嵌套组合、全部兼容分支与 OLE 预览图，不包括超链接、切换和计时节点的声音。每个对象先取标准媒体，再按扩展顺序取 `p14:media`，同一扩展先取 `embed` 再取 `link`，保留重复引用，不按播放优先级筛选。
  - [标准关系与扩展关系](../../research/pptx/common-slide.md#媒体扩展)分别校验。WAV 和普通音频要求 `audio`，普通视频要求 `video`，QuickTime 接受两者，媒体扩展要求 Microsoft 2007 的 `media`。跳过 CD 音轨、同时省略两个关系属性的扩展和外部目标。显式空串仍按声明查找，找不到对应关系时报错。`link` 指向包内时仍收录。
  - 返回原始 OPC `Part`，不读取载荷，全部成功后缓存数组。关系缺失或类型不符时以本页路径抛出 `PptxError('INVALID_SLIDE')`，内部目标缺失时报告目标路径。
- `slide.parts.embeddedObjects()` 按形状树、组合及图形数据中的声明顺序遍历所有兼容分支，收集 `p:oleObj` 中声明 `p:embed` 且有 `r:id` 的内部目标，保留重复引用。跳过链接对象、外部目标及允许省略关系属性的无引用声明。关系缺失或类型并非 Strict / Transitional 的 `oleObject` 或 `package` 时以本页路径抛出 `PptxError('INVALID_SLIDE')`，内部目标不存在时报告目标路径。返回原始 OPC `Part`，不读取载荷或检查其格式，全部成功后缓存数组。
- `slide.parts.diagramData()` 遍历形状树中的组合及全部 MCE 分支，按各图形框 `a:graphicData` 直接包含的 [SmartArt 关系声明](../../research/pptx/diagram.md)顺序读取 `r:dm` 指向的内部 `diagramData` 目标。不扫描未引用关系，不加载布局、样式或颜色。无声明返回空数组，重复引用保留，成功后缓存数组并按解析器和路径复用 Part。缺关系、外部关系、类型不符、目标缺失或图示结构非法时抛出 `DrawingMlError('INVALID_DRAWING')`，XML 语法错误透传 `XmlError`。
- `slide.parts.diagramLayouts()`、`diagramColors()` 与 `diagramQuickStyles()` 分别沿 `r:lo` 的 `diagramLayout`、`r:cs` 的 `diagramColors` 和 `r:qs` 的 `diagramQuickStyle` 内部关系读取[布局、颜色定义与快速样式](../drawingml/diagrams.md)。遍历、缓存和错误边界与 `diagramData()` 相同。四个入口独立加载。属性省略时跳过该项，不补占位，因此不能按数组下标跨列表配对。
- `slide.parts.diagramDrawings()` 先读取 `diagramData()`，按数据及根扩展声明顺序，使用**本页**的 `http://schemas.microsoft.com/office/2007/relationships/diagramDrawing` 内部关系定位[绘图缓存](../../research/drawingml/diagram-drawing.md)。无该扩展时跳过，不枚举孤立关系。重复目标按路径复用，全部成功后缓存数组。数据读取错误原样透出，缓存关系或目标的错误边界同其他图示入口。
- `slide.parts.charts()` 与 `chartExs()` 按声明顺序递归遍历形状树、组合和全部 MCE Choice 与 Fallback（保留重复引用，仅全部成功后缓存数组；与 `FGraphicFrame.chart()` / `chartEx()` 跨页共享规范路径缓存）。

### 3.4 版式、幻灯片母版和备注页

`FSlideLayout`、`FSlideMaster` 与 `FNotesSlide` 均提供与 `FSlide` 相同的只读 `path`、`rawPart`、`xmlDocument()`、`objects()`、`shapes()` 和 `pictures()`。仅包装各自 `cSld.spTree` 中的对象。容器通过只读 `parts` 下钻，原始模型保留所有属性的省略态。

| 容器 | 特有的只读字段与导航 | `.parts` 入口 |
| --- | --- | --- |
| `FSlideLayout` | `name`、`type`、`showMasterSp`、`preserve`、`userDrawn`、`master(): FSlideMaster \| undefined` | `SlideLayoutParts` 提供 `slideLayout`、`slideMaster()`、`themeOverride()`、`charts()`、`chartExs()` |
| `FSlideMaster` | `name`、`preserve`、`layouts(): readonly FSlideLayout[]` | `SlideMasterParts` 提供 `slideMaster`、`slideLayouts()`、`theme()` |
| `FNotesSlide` | `showMasterSp` | `NotesSlideParts` 提供 `notesSlide`、`notesMaster()`、`notesMasterTheme()`、`themeOverride()` |

- `pres.slideMasters()` 按主 Part 的 `sldMasterIds` 顺序读取。`master.layouts()` 按当前母版的 `sldLayoutIds` 顺序读取，`pres.slideLayouts()` 依次拼接各母版的结果。列表保留重复项，无声明返回空数组，全部成功后才缓存数组。
- `slide.layout()`、`layout.master()` 和 `slide.notesSlide()` 仅沿各自宿主的单条内部关系读取，无关系返回 `undefined`。不要求目标出现在全局列表中，也不从列表反推回指关系。同一演示文稿内按容器类型和规范化 OPC 路径共享门面与 Part Model。构造时只绑定关联入口，避免顺着版式和母版的双向关系递归加载。
- [版式](../../research/pptx/slide-layout.md)的 `type` 省略时为 `'cust'`，`userDrawn` 省略时为 `false`。版式与[母版](../../research/pptx/slide-master.md)均取原始 `cSld.name`，区分省略与空串，`preserve` 省略时为 `false`。版式和[备注页](../../research/pptx/notes-slide.md)的 `showMasterSp` 省略时为 `true`，不据此合并母版图形。
- 主题及覆盖沿各自来源的关系查找，沿用 §3.3 的单值、无回退与错误规则。版式的图表列表按 §3.3 遍历全部分支。备注母版和讲义母版仅提供 Part Model。

### 3.5 画布对象门面 `FSlideObject`

```ts
export type FSlideObject =
    | FShape
    | FPicture
    | FConnector
    | FGroupShape
    | FGraphicFrame
    | FContentPart;

export class FShape {
    readonly kind = 'shape' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;            // cNvPr.hidden === true
    readonly isTextBox: boolean;         // partModel.cNvSpPr.txBox === true
    readonly placeholder: Placeholder | undefined;
    readonly transform: DrawingTransform2D | undefined;
    readonly partModel: ShapeObject;

    hlinkClick(): FHyperlink | undefined;
    hlinkHover(): FHyperlink | undefined;

    /** 有 txBody 时经 drawingTextBodyToPlainText 返回纯文本；无 txBody 时返回 undefined。 */
    text(): string | undefined;
    textHyperlinks(): readonly FTextHyperlink[];
}

export class FPicture {
    readonly kind = 'picture' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly placeholder: Placeholder | undefined;
    readonly transform: DrawingTransform2D | undefined;
    readonly partModel: PictureObject;

    hlinkClick(): FHyperlink | undefined;
    hlinkHover(): FHyperlink | undefined;

    /** 经 blipFill.blip.embed 解引用内部图片 Part；未声明 embed 时返回 undefined。 */
    imagePart(): Part | undefined;

    /** 经 blipFill.blip.link 读取关系目标（外链返回原始 target，内链返回规范路径）；未声明 link 时返回 undefined。 */
    imageLink(): string | undefined;
}

export class FConnector {
    readonly kind = 'connector' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly placeholder: Placeholder | undefined;
    readonly transform: DrawingTransform2D | undefined;
    readonly partModel: ConnectorObject;

    hlinkClick(): FHyperlink | undefined;
    hlinkHover(): FHyperlink | undefined;
}

export class FGroupShape {
    readonly kind = 'group' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly placeholder: Placeholder | undefined;
    readonly transform: DrawingGroupTransform2D | undefined;
    readonly partModel: GroupShapeObject;

    hlinkClick(): FHyperlink | undefined;
    hlinkHover(): FHyperlink | undefined;

    /** 按声明顺序返回直接子对象（同样按第 2 节规则展开 MCE，保留嵌套组合层级）。 */
    children(): readonly FSlideObject[];
}

export class FGraphicFrame {
    readonly kind = 'graphicFrame' as const;
    readonly id: number;
    readonly name: string;
    readonly hidden: boolean;
    readonly placeholder: Placeholder | undefined;
    readonly transform: DrawingTransform2D;
    readonly graphicUri: string;
    readonly partModel: GraphicFrameObject;

    hlinkClick(): FHyperlink | undefined;
    hlinkHover(): FHyperlink | undefined;

    /** 有 graphic.chartRId 时复用演示文稿规范路径缓存返回 ChartPart；无 chartRId 时返回 undefined。 */
    chart(): ChartPart | undefined;

    /** 仅解引用扩展图表，标准图表与表格返回 undefined。 */
    chartEx(): ChartExPart | undefined;

    /** 按需包装并缓存当前框架内的表格。 */
    table(): FTable | undefined;
}

export class FContentPart {
    readonly kind = 'contentPart' as const;
    readonly rId: string;
    readonly partModel: ContentPartObject;

    /** 按 rId 解引用内部目标 Part。 */
    targetPart(): Part;
}
```

### 3.6 图形框内的表格

仅通过 `FGraphicFrame.table()` 读取当前框架的 `partModel.graphic.table`，未声明表格时返回 `undefined`。组合内的图形框经 `FGroupShape.children()` 访问。表格、直属行数组与各行的直属单元格数组分别在首次访问时创建并缓存，不读取其他 Part。

```ts
export class FTable {
    readonly rowCount: number;
    readonly colCount: number;
    readonly tableStyleId: string | undefined;
    readonly partModel: DrawingTable;

    rows(): readonly FTableRow[];
    cell(rowIndex: number, colIndex: number): FTableCell | undefined;
}

export class FTableRow {
    readonly index: number;
    readonly height: DrawingCoordinate;
    readonly partModel: DrawingTableRow;

    cells(): readonly FTableCell[];
}

export class FTableCell {
    readonly rowIndex: number;
    readonly colIndex: number;
    readonly gridSpan: number;
    readonly rowSpan: number;
    readonly hMerge: boolean;
    readonly vMerge: boolean;
    readonly partModel: DrawingTableCell;

    text(): string | undefined;
    textHyperlinks(): readonly FTextHyperlink[];
}
```

- `rowCount` 取 `tr.length`，`colCount` 取 `tblGrid.length`，均可为零。行高原样保留 `tr.h` 的 EMU 数值或带单位的量值。`tableStyleId` 只取 `tblPr?.tableStyleId`，不解析样式。首行、条带等开关经 `partModel.tblPr` 读取。
- `rows()` 和 `cells()` 按文档顺序保留每个 `tr` 和 `tc`，包括合并区域的延续格。行列索引从 0 开始。`cell(r, c)` 返回与 `rows()[r]?.cells()[c]` 相同的实例，非整数、负数、超出行数或网格列数、行内缺格时返回 `undefined`。不按跨度拆分单元格或回溯到合并起点。
- 依据 [DrawingML 表格规范与重存实测](../../research/drawingml/main/table.md)，`gridSpan`、`rowSpan` 仅在省略时补 1，保留显式零值。`hMerge`、`vMerge` 仅在声明为真时为 `true`。原始省略状态保留在 `partModel`。`text()` 仅读取当前格的 `txBody`，未声明时返回 `undefined`，单个空段落返回空字符串。

### 3.7 批注与作者

`pres.author(id)` 按 GUID 查找[现代批注作者](../../research/pptx/authors.md)，裁剪查询值的首尾空白并忽略大小写。`pres.legacyCommentAuthor(id)` 按数字编号查找传统批注作者，非整数直接返回 `undefined`。两者分别按需建立索引，重复标识取文档中的首项，返回原始作者对象。无作者关系或未命中时均返回 `undefined`。作者 Part 解析失败不缓存索引。

`slide.legacyComments()` 和 `slide.modernComments()` 独立读取，首次完整构建后缓存数组，失败可重试。未关联批注 Part 或列表为空时返回 `[]`，不读取对应作者表。两类批注均保留原始标识、日期时间字符串和位置坐标，`partModel` 指向对应的原始声明。

| 门面 | 读取顺序与字段映射 | 作者表缺失或标识未命中 |
| --- | --- | --- |
| `FLegacyComment` | 按当前页的批注文档顺序读取，`createdAt`、`position`、`text` 分别取自 `dt`、`pos`、`text` | [PowerPoint 16.118.1 提示修复](../../research/pptx/legacy-comments.md#边界输入读取与重存)。抛出 `PptxError('INVALID_COMMENTS')`，路径指向传统批注 Part |
| `FModernComment`、`FModernCommentReply` | 依次按 `slide.parts.modernComments()` 和各 Part 内的文档顺序汇总，保留重复引用。批注的 `title`、`position` 取自 `title`、`pos`，`replies` 按 `replyLst` 顺序读取，省略时为 `[]` | [PowerPoint 16.115.3 在清空作者列表后仍保留批注和回复](../../research/pptx/modern-comments.md#边界输入读取与重存)。各自按 `authorId` 查询，未命中的 `author` 为 `undefined` |

[现代批注与回复](../../research/pptx/modern-comments.md#规范)的 `createdAt` 取自 `created`，`status` 省略时补为 `'active'`。`text` 经 `drawingTextBodyToPlainText` 转换，省略 `txBody` 时为 `undefined`。任务属性与锚点通过 `partModel` 读取，不反查锚点目标。

作者关系损坏或作者声明非法时，直接查询和批注门面都透出对应的 `INVALID_COMMENT_AUTHORS`（传统）或 `INVALID_AUTHORS`（现代）。可单独通过 `slide.parts.legacyComments()` 和 `slide.parts.modernComments()` 检查原始批注，两个入口均不读取作者表。

### 3.8 超链接与动作

```ts
export interface FHyperlink {
    readonly target: string | undefined;
    readonly isExternal: boolean;
    readonly action: string | undefined;
    readonly tooltip: string | undefined;
    readonly invalidUrl: string | undefined;
    readonly tgtFrame: string | undefined;
    readonly partModel: DrawingHyperlink;

    targetSlide(): FSlide | undefined;
}

export interface FTextHyperlink {
    readonly trigger: 'click' | 'mouseOver';
    readonly text: string;
    readonly hyperlink: FHyperlink;
}
```

- 幻灯片、版式、幻灯片母版和备注页上的形状、图片、连接符、组合和图形框通过 `hlinkClick()` 与 `hlinkHover()` 分别读取 `cNvPr.hlinkClick` 和 `cNvPr.hlinkHover`。两个入口独立缓存成功结果。未声明时返回 `undefined`。组合内对象和表格单元格始终使用声明所在画布的关系表。
- `FShape.textHyperlinks()` 与 `FTableCell.textHyperlinks()` 按 `txBody.paragraphs` 和段内 `runs` 顺序读取 `a:r`、`a:fld` 的直接 `rPr`。同一片段先取 `hlinkClick`（`click`），再取 `hlinkMouseOver`（`mouseOver`）。保留重复项和 `t` 原文，域省略文本时取 `''`。跳过换行和无链接片段，不推导样式继承。无文本框或无链接时返回 `[]`。仅在全部解引用成功后缓存数组。
- `action`、`tooltip`、`invalidUrl` 和 `tgtFrame` 保留原始字符串及省略态。其余声明通过 `partModel` 读取。只检查声明，不执行动作或访问外部目标。

依据[超链接规范与 PowerPoint for Mac 16.118.1 实测](../../research/drawingml/main/hyperlinks.md)，按以下规则处理引用。

1. `r:id` 省略或为空串时不查关系表，`target` 与 `targetSlide()` 均为 `undefined`，`isExternal` 为 `false`。这也适用于下一页、`ppaction://noaction` 和指定页动作。实测指定页动作在仅有一条 `slide` 关系时会补出引用，没有候选时提示修复。多条候选时的选择规则未实测，门面不猜测或补写关系。
2. 非空 ID 必须命中宿主关系。动作字符串在首个 `?` 之前的部分精确等于 `ppaction://hlinksldjump` 时，要求关系为 Strict 或 Transitional 的内部 `slide`，且目标 Part 存在。非空悬空 ID 和误用 `hyperlink` 类型均实测触发修复。外部关系和缺失 Part 的拒绝属于指定页动作的内部目标约束。
3. 外部关系保留原始 `rel.target`，`isExternal` 为 `true`。内部关系取 `rawPart.resolveRelTarget(rId) ?? rel.target`，`isExternal` 为 `false`。普通内部链接不要求目标 Part 存在。
4. 构造链接不解析目标页。仅在内部 `slide` 关系有规范路径且调用 `targetSlide()` 时，才通过主文稿 `sldIds` 对应的内部幻灯片关系定位页面。按 OPC Part 实例匹配路径，仅读取命中的页，与 `pres.slideAt(index)` 共用实例。若 `sldIdLst` 中多个条目指向同一幻灯片 Part，`targetSlide()` 返回文档顺序中首个匹配条目的 `FSlide`，即使链接来自后续条目并指回该 Part。未命中、外部或其他类型的关系返回 `undefined`。目标页解析错误原样透出。

## 4. 关系解引用与错误边界

关系解引用只在调用对应方法时按需执行，**不缓存失败结果**；`objects()` / `shapes()` / `pictures()` / `children()` 仅在内存包装对象并缓存结果数组，不触发 OPC 关系校验或 `xmlDocument()` 解析。底层 `OpcError` 与 XML 语法错误 `XmlError` 在各入口均原样透出。

导航关系或目标结构错误按目标类型报告 `INVALID_SLIDE_LAYOUT`、`INVALID_SLIDE_MASTER` 或 `INVALID_NOTES_SLIDE`。超链接、图片与内容部件引用则按声明所在画布的 `rawPart` 解引用，嵌套组合沿用同一宿主。下表中的宿主错误分别为幻灯片的 `INVALID_SLIDE`、版式的 `INVALID_SLIDE_LAYOUT`、母版的 `INVALID_SLIDE_MASTER` 和备注页的 `INVALID_NOTES_SLIDE`，均为 `PptxError`。图表也从各自宿主定位，并在演示文稿内按规范路径共享同类实例。

| 方法 | 省略声明时的返回值 | 正常解析结果 | 异常时的错误 |
| --- | --- | --- | --- |
| `hlinkClick()` / `hlinkHover()` / `textHyperlinks()` | 对象返回 `undefined`，文本返回 `[]` | 按 §3.8 读取链接与动作 | 非空 ID 未命中关系，或指定页动作的非空 ID 未指向有效内部幻灯片关系 → 宿主错误。缺失内部目标报告目标路径，其余报告宿主路径 |
| `FPicture.imagePart()` | `blipFill.blip?.embed === undefined` → `undefined` | 经宿主内部 `image` 关系（Transitional / Strict）解析得到的目标 `Part`（不校验图片二进制内容） | 关系缺失、指向外部、类型非 `image` 或目标 Part 缺失 → 宿主错误 |
| `FPicture.imageLink()` | `blipFill.blip?.link === undefined` → `undefined` | 外部关系（`TargetMode="External"`）返回原始 `rel.target`；内部关系返回 `rawPart.resolveRelTarget(rId) ?? rel.target` | 关系缺失或类型非 `image` → 宿主错误 |
| `FGraphicFrame.chart()` | `graphic.chartRId === undefined` → `undefined` | 经宿主内部 `chart` 关系并复用演示文稿规范路径缓存返回 `ChartPart` | 关系缺失、指向外部、类型非 `chart`、目标 Part 缺失或目标图表结构非法 → `DrawingMlError('INVALID_CHART')` |
| `FGraphicFrame.chartEx()` | `graphic.chartExRId === undefined` → `undefined` | 经宿主内部 `chartEx` 关系（`http://schemas.microsoft.com/office/2014/relationships/chartEx`）并与 `slide.parts.chartExs()` 共享演示文稿规范路径缓存返回 `ChartExPart` | 关系缺失、指向外部、类型非 `chartEx`、目标 Part 缺失或目标图表结构非法 → `DrawingMlError('INVALID_CHART')` |
| `FContentPart.targetPart()` | `rId` 必填 | 经宿主内部关系解析得到的目标 `Part`（不限定关系类型，匹配 `CT_Rel` 开放语义） | 关系缺失、指向外部或目标 Part 缺失 → 宿主错误 |

## 5. 候选建议（未纳入当前契约）

以下扩展能力留作候选，按后续真实使用反馈交维护者决定是否纳入：

- **按占位符提取标题或备注正文**：需要约定多同类型占位符的取舍规则；调用方可显式选择首个正文占位符，如 `slide.notesSlide()?.shapes().find((s) => s.placeholder?.type === 'body')?.text()`。
- **跨层继承与主题色推导**：占位符位置/文本样式沿 Slide → Layout → Master 继承、`clrMapOvr` → `clrMap` → `Theme` 颜色槽位解析需先针对 PowerPoint 边界做专项实测后再另立设计。
