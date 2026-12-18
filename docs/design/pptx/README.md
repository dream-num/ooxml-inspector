# `@ooxml-inspector/pptx` 模块总体设计

`@ooxml-inspector/pptx` 是面向程序化读取、单元测试、评测系统与导出检查的 PowerPoint（`.pptx` / `.pptm` / `.potx`）只读检查单入口包。当前依托 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml` 流式解析演示文稿、幻灯片、备注页、版式与母版，提供 `FPresentation`、`FSlide` 和画布对象门面，并在公共画布读取器中复用 `@ooxml-inspector/drawingml` 的图形、填充和文本模型，整体沿用与 `@ooxml-inspector/xlsx` 一致的三层架构。

- 整体架构：[../architecture.md](../architecture.md)
- Facade 专项设计：[./facade.md](./facade.md)
- XML 底座设计：[../xml.md](../xml.md)
- OPC 容器设计：[../opc.md](../opc.md)
- DrawingML 共享层设计：[../drawingml.md](../drawingml.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范考证与真 PowerPoint 实测档案：`docs/research/pptx/`

## 1. 三层检查视图与职责边界

```mermaid
flowchart TB
    entry["src/index.ts (最小 @public 导出面)"]
    facade["src/facade/* (Facade: FPresentation、FSlide 与 FSlideObject)"]
    parts["src/parts/* (Part Model: 按 OOXML Part 1:1 流式解析的纯只读内存模型 + Part 级按需 XML Tree)"]
    common["src/common/* & src/errors.ts (命名空间、词法解析、XmlPartModel、PptxError)"]

    entry --> facade
    entry --> parts
    facade --> parts
    parts --> common
```

- **Part Model（`src/parts/*`）**：单遍流式读取单个 PresentationML Part，1:1 忠实保留声明与省略态（`undefined`）；常规子元素保持纯只读数据不持有 `XmlNode`，未建模 `<p:extLst>` 条目以独立 `XmlNode`（`UnknownExtension`）无损保留；每个 Part 级模型实现 `XmlPartModel`，提供懒解析缓存的 `xmlDocument()`。
- **Facade（`src/facade/*`）**：由 `FPresentation` 经 `officeDocument` 定位主 Part，补全起始页码并提供条目元信息。访问具体幻灯片时才解析关系并创建 `FSlide`。画布对象门面按幻灯片根的 Strict / Transitional 变体展开兼容分支，保留组合层级，提供形状文本和按需关系解引用。通过 `.parts` 下钻所属 Part、备注页、版式、母版、主题与关联图表。
- **XML Tree 与 OPC**：经 `xmlDocument()`、`rawPart`、`rawPackage` 无损下钻未建模区块（如 `transition`、`timing` 与对象位之外的 `<mc:AlternateContent>`）。

## 2. 目录布局

```text
packages/pptx/
├── src/
│   ├── index.ts                      # 最小 @public 导出面
│   ├── errors.ts                     # PptxError 与错误码
│   ├── common/
│   │   ├── namespace.ts              # Strict/Transitional PresentationML 与关系 URI 匹配
│   │   ├── xml-attr.ts               # 严格 xsd:* 与 ST_Percentage 词法解析
│   │   └── part-base.ts              # XmlPartModel 与私有字节快照懒解析 xmlDocument()
│   ├── parts/
│   │   ├── shared/                   # 扩展列表、颜色映射、页眉页脚与版式/母版/备注页根节点读取器
│   │   ├── common-slide/             # 共享 p:cSld 子树读取器与只读类型
│   │   ├── slide/                    # SlidePart
│   │   ├── notes-slide/              # NotesSlidePart
│   │   ├── notes-master/             # NotesMasterPart
│   │   ├── handout-master/           # HandoutMasterPart
│   │   ├── slide-layout/             # SlideLayoutPart
│   │   ├── slide-master/             # SlideMasterPart
│   │   └── presentation/             # ppt/presentation.xml (PresentationPart)
│   └── facade/
│       ├── slide/
│       │   ├── index.ts              # FSlide 与 SlideParts
│       │   └── objects.ts            # FSlideObject、MCE 展开与对象关系解引用
│       └── presentation/             # openPresentation 与 FPresentation
└── tests/
    ├── unit/                         # 自构造最小 XML / 合成 ZIP 单测
    ├── integration/                  # 基于真 PowerPoint 样张的集成回归测试与清单校验
    └── fixtures/                     # 按来源分类的样张与清单 README.md
```

## 3. 已落地 Part Model 与 Facade 契约

### 3.1 `PresentationPart`（`ppt/presentation.xml`）

按 `pml.xsd` `CT_Presentation` 严格校验子元素顺序、基数、属性词法与值域，省略的可选标量保留 `undefined`，省略的列表容器（`sldMasterIdLst`、`sldIdLst`、`extLst`）返回空数组 `[]`：

- 列表与引用：`sldMasterIds`（`id: number | undefined`、`rId: string`、`extLst`）、`notesMasterId`（`rId`、`extLst`）、`handoutMasterId`（`rId`、`extLst`）、`sldIds`（`id: number`、`rId: string`、`extLst`，保持文档顺序）；
- 尺寸：`sldSz`（元素可选；出现时 `cx`/`cy` EMU 必填，`type: SlideSizeType | undefined` 可选）、`notesSz`（必填，`cx`/`cy` EMU 必填）；
- 文本样式：`defaultTextStyle`（省略时为 `undefined`，显式空元素保留为 `DrawingTextListStyle`，不计算继承）；
- 顶层属性：`serverZoom`（折算为千分之一百分点，Strict 须带 `%`，Transitional 兼容整数与 `%`）、`firstSlideNum`、`showSpecialPlsOnTitleSld`、`rtl`、`removePersonalInfoOnSave`、`compatMode`、`strictFirstAndLastChars`、`embedTrueTypeFonts`、`saveSubsetFonts`、`autoCompressPictures`、`bookmarkIdSeed`、`conformance`；
- 扩展：`extLst: readonly PresentationExtension[]`（未建模扩展保留为 `UnknownExtension`）；
- 未建模可选区块（`smartTags`、`embeddedFontLst`、`custShowLst`、`photoAlbum`、`custDataLst`、`kinsoku`、`modifyVerifier`）：解析时校验顺序与单次出现约束后跳过，调用方可通过 `xmlDocument()` 无损读取。

### 3.2 `FPresentation` 与 `openPresentation`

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
    slideMasters(): readonly SlideMasterPart[];
    slideLayouts(): readonly SlideLayoutPart[];
    notesMaster(): NotesMasterPart | undefined;
    handoutMaster(): HandoutMasterPart | undefined;
    theme(): ThemePart | undefined;
    coreProperties(): CoreProperties | undefined;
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
    slides(): readonly FSlide[];
    slideAt(index: number): FSlide | undefined;
    slideById(id: number): FSlide | undefined;
    xmlDocument(): XmlDocument;
}
```

- `FPresentation.firstSlideNum` 在 XML 省略 `firstSlideNum` 时补全规范默认值 `1`；原始声明可通过 `pres.parts.presentation.firstSlideNum` 检查（省略时为 `undefined`）。
- `slideEntries` 按 `sldIdLst` 文档顺序暴露 0-based `index`、`id` 与 `rId`，不触发幻灯片 Part 读取。`slideAt(index)` 对非整数或越界位置返回 `undefined`，`slideById(id)` 未命中时同样返回 `undefined`。`slides()` 按文档顺序加载全部条目并缓存成功结果。
- `pres.parts.slideMasters()` 按 `sldMasterIds` 文档顺序，经主 Part 的 `r:id` 查找内部 `slideMaster` 关系。`slideLayouts()` 再按各母版的 `sldLayoutIds` 文档顺序查找内部 `slideLayout` 关系。两者均保留重复引用，没有声明时返回空数组，全部成功后缓存数组。
- `pres.parts.notesMaster()` 和 `pres.parts.handoutMaster()` 分别按 `notesMasterId` 和 `handoutMasterId` 的 `rId` 查找同名母版类型的内部关系。引用省略时缓存并返回 `undefined`，不扫描未引用的关系。成功时按类型与规范路径缓存，失败可重试。
- `pres.parts.theme()` 仅读取主 Part 直接关联的 `theme`，委托 DrawingML 的 `parseThemePart` 解析。主 Part 与各母版可以分别关联不同主题。

### 3.3 公共画布 `CommonSlideData`（`p:cSld`）

`src/parts/common-slide/` 提供包内流式读取器 `readCommonSlideData(r, tag, expectedNs, errorCode, partPath)`，供幻灯片、版式、母版和备注页共享（内部按职责拆分为 `index.ts`、`types.ts`、`context.ts`、`background.ts`、`non-visual.ts`、`shape-tree.ts`、`graphic.ts`）。

- **模型结构与省略语义**：
  - `CommonSlideData` 区分省略的 `name`（`undefined`）与显式空串 `""`，保留可选背景 `bg`、必填形状树 `spTree` 和扩展列表 `extLst`。
  - `SlideBackground` 以 `type` 区分直接背景 `bgPr`（必填 `fill`、可选 `shadeToTitle` 和 `extLst`）与主题引用 `bgRef`（必填 `idx` 与可选 `color`），保留 `bwMode` 省略态，不解析主题样式矩阵。
  - 根 `<p:spTree>` 与嵌套 `<p:grpSp>` 统一读为 `GroupShapeObject`，`children` 按文档顺序保留六类对象（`sp`、`pic`、`cxnSp`、`grpSp`、`graphicFrame`、`contentPart`）及对象位 `<mc:AlternateContent>`。`Placeholder` 保留 `type`、`orient`、`sz`、`idx` 与 `hasCustomPrompt` 省略态。`SlideGraphic` 保留 `graphicData/@uri` 及直接图表引用 `chartRId`、`chartExRId`。
  - 在 `cNvPr` 与 `nvPr` 之间，形状、图片、连接线、图形框架和组合分别保留必填的 `cNvSpPr`、`cNvPicPr`、`cNvCxnSpPr`、`cNvGraphicFramePr` 和 `cNvGrpSpPr`。这些字段保留各自的锁定声明和扩展。省略的 `cNvSpPr.txBox`、`cNvPicPr.preferRelativeResize` 和锁定属性均为 `undefined`。连接线的 `cNvCxnSpPr.stCxn` 和 `endCxn` 只记录目标 `id` 与连接点 `idx`，不校验目标是否存在。
  - `sp`、`pic` 和 `cxnSp` 的 `style`（`DrawingShapeStyle`）保留线条、填充、效果和字体引用的索引、可选颜色及颜色变换，不解析主题。省略 `<p:style>` 时返回 `undefined`。
  - 各层未知 `<p:ext>` 沿用 `UnknownExtension` 保留独立 `XmlNode`；所有带 `CT_ExtensionListModify` 的对象（`sp`、`pic`、`cxnSp`、`grpSp`、`graphicFrame` 与 `ph`）均暴露 `extLstMod: boolean | undefined`，区分省略与显式布尔值。
- **命名空间、未知命名空间与错误包装**：
  - 按宿主传入的 PresentationML 命名空间自动切换对应的 Strict / Transitional DrawingML、Chart 与 Relationship 命名空间；唯一例外是 `[MS-ODRAWXML]` 扩展图表 `<cx:chart>`（`http://schemas.microsoft.com/office/drawing/2014/chartex`），其 `r:id` 始终按 Transitional `OFFICE_REL_NS` 读取（与 XLSX 绘图保持一致）。
  - 顺序容器（如 `<p:cSld>`、`<p:sp>`、`<p:nvPr>`）内仅严格校验宿主 PML 与 DML 命名空间元素的顺序与基数，非宿主命名空间子元素静默跳过；形状树对象位与 `<mc:Choice>` / `<mc:Fallback>` 内同样只采集宿主 PML 对象与 `<mc:AlternateContent>`，其余命名空间子元素静默跳过（与 XLSX 绘图一致）。
  - 下层抛出的 `DrawingMlError` 统一包装为宿主传入错误码的 `PptxError`，原始错误保留在 `cause` 中。
- **MCE 与递归深度保护**：
  - 对象位 `<mc:AlternateContent>` 遵循[MCE 建模约定](../architecture.md#mcemcalternatecontent建模约定)，保留每个 Choice 的原始 `requires`、按作用域解析的 `requiresNamespaces` 和对象列表，缺失 Fallback 与空 Fallback 分别为 `undefined` 和 `{ objects: [] }`；组合与兼容分支共用递归深度上限 32（对齐 XLSX 绘图）。
- **已校验位置后跳过的未建模载荷**（均可通过所属 Part 的 `xmlDocument()` 无损查看）：
  - `<p:cSld>` 内的 `custDataLst` 与 `controls`；
  - `<p:bgPr>` 填充后的效果组（`a:effectLst` / `a:effectDag`）；
  - `<p:nvPr>` 内的 `a:EG_Media` 与 `custDataLst`；
  - `<p:graphicFrame>` 中除 `<c:chart>` / `<cx:chart>` 外的载荷（如 `<a:tbl>`）。

### 3.4 `SlidePart`（`p:sld`）

按 Strict / Transitional 根命名空间选择对应的 DrawingML 命名空间。保留 `showMasterSp`、`showMasterPhAnim`、`show` 的省略态。根下按序读取必填 `cSld` 和可选 `clrMapOvr`、`transition`、`timing`、`extLst`，各至多一次，只校验当前 PresentationML 命名空间的子元素。切换与时间线校验位置后跳过，可通过 `xmlDocument()` 检查。根级扩展保留 `extLst: readonly SlideExtension[]` 和可选布尔值 `extLstMod`。

`clrMapOvr` 省略时为 `undefined`。出现时 `ColorMappingOverride` 区分 `{ type: 'master' }` 与 `{ type: 'override', mapping: ColorMapping }`，对应唯一的 `a:masterClrMapping` 或 `a:overrideClrMapping`。前者必须没有 DrawingML 子元素，后者校验全部 12 个必填槽位的 `ColorSchemeIndex`，允许一个可选 `a:extLst`，其内容留给 XML Tree。不推导母版颜色。因 `@ooxml-inspector/drawingml` 尚未公开导出 `a:CT_ColorMapping` 读取器且本阶段保持 `drawingml` 稳定，PPTX 在 `src/parts/shared/color-map.ts` 复用 `ColorMapping` 类型并维护独立读取器（同时供母版 `p:clrMap` 复用）。

### 3.5 `FSlide` 与 `SlideParts`

`FSlide` 提供从 0 开始的 `index`、`slideId`（`sldId/@id`）、`path`、`rawPart`、`parts: SlideParts` 与 `xmlDocument()`。后者复用 `parts.slide` 的按需 XML 树。

`slideNumber` 从 `firstSlideNum` 开始连续编号，`hidden` 为真的页仍占号。`objects()` 按声明顺序返回展开 MCE 后的顶层对象，`shapes()` 和 `pictures()` 只筛选该层形状与图片。分支选择使用流式解析时保留的幻灯片根命名空间变体。对象契约、支持清单与错误边界见 [Facade 专项设计](./facade.md)。

- `parts.slide: SlidePart` 经主 Part 的内部 `slide` 关系定位。每个位置独立缓存门面，同一演示文稿内按 OPC 返回的规范路径分别复用幻灯片与图表模型。
- `parts.charts(): readonly ChartPart[]` 按声明顺序递归遍历形状树、组合和全部 MCE Choice 与 Fallback（遵循 [MCE 建模约定](../architecture.md#mcemcalternatecontent建模约定) 中 `.parts.*` 收集规则，与 XLSX `ws.parts.charts()` 一致）。每个 `chartRId` 经本页内部 `chart` 关系定位，保留重复引用，排除 `chartExRId`。仅在全部成功后缓存数组，任何失败均可重试。
- `slide.parts.chartExs(): readonly ChartExPart[]` 按同样的顺序只收集 `chartExRId`，保留重复引用。Strict 与 Transitional 均按 `http://schemas.microsoft.com/office/2014/relationships/chartEx` 匹配内部关系。与 `FGraphicFrame.chartEx()` 跨页共享规范路径相同的实例，全部成功后才缓存数组，失败可重试。
- `slide.parts.notesSlide(): NotesSlidePart | undefined` 经当前幻灯片的 `notesSlide` 关系按需读取备注页，不依赖主 Part 的 `notesMasterId`，也不按页序推断路径。
- `slide.parts.notesMaster(): NotesMasterPart | undefined` 从 `notesSlide()` 查找唯一内部 `notesMaster` 关系。缺少备注页或该关系时返回 `undefined`，不回退到主 Part 的引用。
- `slide.parts.slideLayout(): SlideLayoutPart | undefined` 从当前幻灯片查找 `slideLayout` 关系。`slideMaster(): SlideMasterPart | undefined` 从该版式查找 `slideMaster` 关系。`theme(): ThemePart | undefined` 从该母版查找 `theme` 关系，不回退到主 Part 的主题，不合并 `themeOverride`。
- 单条关系按 Strict / Transitional 类型匹配。缺少匹配关系或前置 Part 时缓存并返回 `undefined`，多条匹配或外部目标报错。演示文稿与所有单页入口按 Part 类型与 OPC 规范路径共享成功解析的实例。前置加载、关系解析或目标解析失败均不缓存失败结果。

### 3.6 `SlideLayoutPart`、`SlideMasterPart` 与 `SlideHeaderFooter`

两类 Part 均按 Strict / Transitional 宿主命名空间严格检查根及其直接 PML 子元素的顺序和基数，非宿主子元素（含包裹切换动画的 MCE）跳过。`transition`、`timing` 仅校验位置和单次出现约束，内容可经 `xmlDocument()` 检查。可选标量不补默认值，画布共用 `CommonSlideData`。不计算占位符继承或主题颜色。

- `SlideLayoutPart`（`p:sldLayout`）依次读取必填 `cSld` 和可选 `clrMapOvr`、`transition`、`timing`、`hf`、`extLst`。`matchingName` 原样保留空串和首尾空白，`type` 仅裁剪 XML 空白并校验 `SlideLayoutType` 的 36 个枚举值。`showMasterSp`、`showMasterPhAnim`、`preserve`、`userDrawn` 按 XML 布尔值读取。
- `SlideMasterPart`（`p:sldMaster`）保留可选布尔属性 `preserve`，依次读取必填 `cSld`、`clrMap`（`ColorMapping` 的 12 个槽位）和可选 `sldLayoutIdLst`、`transition`、`timing`、`hf`、`txStyles`、`extLst`。`sldLayoutIds` 仅记录版式引用，容器省略或为空时均没有引用，返回 `[]`。每个 `SlideLayoutIdEntry` 的可选 `id` 在 2147483648–4294967295 内且同列表不得重复，必填 `r:id` 按宿主关系命名空间读取，裁剪 XML 空白后不得为空。条目的 `extLst` 为 `CT_ExtensionList`，不接受 `mod`。
- `SlideMasterPart.txStyles` 省略时为 `undefined`。出现时按序读取宿主 PML 命名空间下的 `titleStyle`、`bodyStyle`、`otherStyle` 和 `extLst`，各至多一次（非宿主子元素静默跳过），不计算继承。空的 `<p:txStyles/>` 保留为 `SlideMasterTextStyles` 对象，三项 `DrawingTextListStyle` 均为 `undefined`，扩展列表为 `[]`。这里的 `p:extLst` 不接受 `mod`。
- `SlideHeaderFooter`（`p:hf`）保留 `sldNum`、`hdr`、`ftr`、`dt` 四个可选布尔值。页眉页脚和两个 Part 根节点的 `extLst` 均为 `CT_ExtensionListModify`，保留 `extLstMod` 省略态。`HeaderFooterExtension`、`SlideLayoutExtension`、`SlideMasterExtension` 均以 `UnknownExtension` 保留扩展节点。

### 3.7 `NotesSlidePart`（`p:notes`）

按 Strict / Transitional 的 `CT_NotesSlide` 读取备注页。根上仅允许两个无命名空间的布尔属性 `showMasterSp` 和 `showMasterPhAnim`，省略时保留 `undefined`。按序读取必填的 `cSld`（`CommonSlideData`）、可选的 `clrMapOvr`（`ColorMappingOverride`）与 `extLst`（`CT_ExtensionListModify`），各至多一次。拒绝 `transition`、`timing`、`hf` 等未允许的宿主 PML 子元素，跳过非宿主子元素。

根级 `extLst` 省略时返回空数组，`NotesSlideExtension` 以 `UnknownExtension` 保留扩展节点，`extLstMod` 保留布尔值或省略态。备注正文与页码字段保留在各自形状的 `txBody` 中，不合并文本或计算备注母版继承。

### 3.8 `NotesMasterPart` 与 `HandoutMasterPart`

两类母版按 Strict / Transitional 宿主命名空间依次读取必填的 `cSld`（`CommonSlideData`）、`clrMap`（`ColorMapping`）与可选的 `hf`（`SlideHeaderFooter`）。仅备注母版在此后允许可选的 `notesStyle`（`DrawingTextListStyle`）。省略的页眉页脚与备注样式保留 `undefined`，显式空样式保留对象，不计算继承。

末尾可选的 `extLst` 保留 `extLstMod` 布尔值或省略态，省略列表返回 `[]`。`NotesMasterExtension` 与 `HandoutMasterExtension` 均为 `UnknownExtension`。各子元素至多一次，跳过非宿主子元素，拒绝 `transition`、`timing` 等非法 PML 子元素。

## 4. 错误边界

- 底层 ZIP/OPC 错误（`OpcError`）与 XML 语法/UTF-8 错误（`XmlError`）原样透出。
- 主题关系多条、外部、目标缺失或主题 XML 非法时抛出 `DrawingMlError('INVALID_THEME')`。画布与文本样式内的 `DrawingMlError` 包装为宿主 Part 的 `PptxError` 并保留 `cause`。
- 标准图表（`chart`）与扩展图表（`chartEx`）的关系缺失、外部、类型不符、目标缺失或目标图表结构非法时，对应的图表查询抛出 `DrawingMlError('INVALID_CHART')`。
- PresentationML 领域错误抛出 `PptxError`：

| `PptxError.code` | 触发条件 |
| --- | --- |
| `MISSING_PRESENTATION` | 包根关系中找不到 `officeDocument` 目标 Part，或该关系指向外部/缺失目标 |
| `INVALID_PRESENTATION` | `presentation.xml` 根节点不是 `<presentation>`，子元素乱序或重复，缺少必填 `<notesSz>`，必填属性缺失，同列表内 `sldId/@id` 或 `sldMasterId/@id` 重复，或默认文本样式/枚举/数值/百分比/扩展结构非法 |
| `MISSING_SLIDE_PART` | 访问幻灯片时关系缺失、指向外部、类型不符或目标 Part 缺失 |
| `INVALID_SLIDE` | 幻灯片根、子元素顺序或基数、布尔值、画布、颜色映射或扩展结构非法，或按需读取的图片或内容部件引用无效 |
| `INVALID_SLIDE_LAYOUT` | 版式根、子元素顺序或基数、属性、画布、颜色映射、页眉页脚或扩展结构非法，或版式关系缺失、类型不符、多条、外部目标或目标 Part 缺失 |
| `INVALID_SLIDE_MASTER` | 母版根、子元素顺序或基数、属性、画布、颜色映射、版式引用列表、页眉页脚、文本样式（`txStyles`）或扩展结构非法，或母版关系缺失、类型不符、多条、外部目标或目标 Part 缺失 |
| `INVALID_NOTES_SLIDE` | 备注页根、子元素顺序或基数、属性、画布、颜色映射或扩展结构非法，或单页备注关系多条、指向外部或目标 Part 缺失 |
| `INVALID_NOTES_MASTER` | 备注母版根、子元素顺序或基数、画布、颜色映射、页眉页脚、备注样式或扩展非法，主 Part 引用缺失对应关系或类型不符，备注页有多条母版关系，或目标为外部或缺失 |
| `INVALID_HANDOUT_MASTER` | 讲义母版根、子元素顺序或基数、画布、颜色映射、页眉页脚或扩展非法，主 Part 引用缺失对应关系、类型不符、目标为外部或缺失 |

## 5. 解析规则实测依据索引

1. [presentation.md](../../research/pptx/presentation.md)：主 Part 定位、Strict/Transitional 命名空间、0 页幻灯片合法性、`<p:sldIdLst>` 文档顺序决定页序、`sldSz` 宽屏与 4:3 的 `type` 写出差异、`firstSlideNum` 及默认文本样式。
2. [common-slide.md](../../research/pptx/common-slide.md)：公共画布、背景、形状树、非视觉属性与锁定、样式引用、占位符与原生扩展。
3. [slide.md](../../research/pptx/slide.md)：单页关系（含标准图表与扩展图表）、根级声明、颜色映射、隐藏幻灯片与页码编号。
4. [slide-layout.md](../../research/pptx/slide-layout.md)：版式类型、画布名称、页眉页脚与母版关系。
5. [slide-master.md](../../research/pptx/slide-master.md)：母版颜色映射、版式引用、文本样式（`txStyles`）与主题关系。
6. [notes-slide.md](../../research/pptx/notes-slide.md)：备注页关系、根级声明与演讲者备注占位符。
7. [notes-handout-master.md](../../research/pptx/notes-handout-master.md)：备注与讲义母版的关系、画布、颜色映射与备注文本样式。
