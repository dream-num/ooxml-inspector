# `@ooxml-inspector/pptx` 模块总体设计

`@ooxml-inspector/pptx` 是面向程序化读取、单元测试、评测系统与导出检查的 PowerPoint（`.pptx` / `.pptm` / `.potx`）只读检查单入口包。当前依托 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml` 实现 `ppt/presentation.xml` 的流式忠实解析与 `FPresentation` 门面，并在公共画布读取器中复用 `@ooxml-inspector/drawingml` 的图形、填充和文本模型，整体沿用与 `@ooxml-inspector/xlsx` 一致的三层架构。

- 整体架构：[../architecture.md](../architecture.md)
- XML 底座设计：[../xml.md](../xml.md)
- OPC 容器设计：[../opc.md](../opc.md)
- DrawingML 共享层设计：[../drawingml.md](../drawingml.md)
- 规范术语：[CONTEXT.md](../../../CONTEXT.md)
- 规范考证与真 PowerPoint 实测档案：`docs/research/pptx/`

## 1. 三层检查视图与职责边界

```mermaid
flowchart TB
    entry["src/index.ts (最小 @public 导出面)"]
    facade["src/facade/* (Facade: FPresentation 等高层只读语义门面)"]
    parts["src/parts/* (Part Model: 按 OOXML Part 1:1 流式解析的纯只读内存模型 + Part 级按需 XML Tree)"]
    common["src/common/* & src/errors.ts (命名空间、词法解析、XmlPartModel、PptxError)"]

    entry --> facade
    entry --> parts
    facade --> parts
    parts --> common
```

- **Part Model（`src/parts/*`）**：单遍流式读取单个 PresentationML Part，1:1 忠实保留声明与省略态（`undefined`）；常规子元素保持纯只读数据不持有 `XmlNode`，未建模 `<p:extLst>` 条目以独立 `XmlNode`（`UnknownExtension`）无损保留；每个 Part 级模型实现 `XmlPartModel`，提供懒解析缓存的 `xmlDocument()`。
- **Facade（`src/facade/*`）**：统一使用 `F*` 前缀（当前落地 `FPresentation`），负责经 `officeDocument` 关系定位入口、补全 `firstSlideNum` 规范默认值、投影幻灯片条目元信息，并通过 `.parts` 暴露已解析的 `presentation` 与按需读取的 `coreProperties()`；当前尚未加载 `slide*.xml` 等下级 Part，也不校验 `slideEntries[].rId` 是否指向有效目标（留待后续落地 `SlidePart` / `FSlide` 时按需校验）。
- **XML Tree 与 OPC**：经 `xmlDocument()`、`rawPart`、`rawPackage` 无损下钻未建模区块（如 `defaultTextStyle`、后续待建模的 `slide*.xml`、`slideLayouts`、`slideMasters` 与 `<mc:AlternateContent>`）。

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
│   │   ├── shared/                   # UnknownExtension & readExtLst
│   │   ├── common-slide/             # 共享 p:cSld 子树读取器与只读类型
│   │   └── presentation/             # ppt/presentation.xml (PresentationPart)
│   └── facade/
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
- 顶层属性：`serverZoom`（折算为千分之一百分点，Strict 须带 `%`，Transitional 兼容整数与 `%`）、`firstSlideNum`、`showSpecialPlsOnTitleSld`、`rtl`、`removePersonalInfoOnSave`、`compatMode`、`strictFirstAndLastChars`、`embedTrueTypeFonts`、`saveSubsetFonts`、`autoCompressPictures`、`bookmarkIdSeed`、`conformance`；
- 扩展：`extLst: readonly PresentationExtension[]`（未建模扩展保留为 `UnknownExtension`）；
- 未建模可选区块（`smartTags`、`embeddedFontLst`、`custShowLst`、`photoAlbum`、`custDataLst`、`kinsoku`、`defaultTextStyle`、`modifyVerifier`）：解析时校验顺序与单次出现约束后跳过，调用方可通过 `xmlDocument()` 无损读取（`defaultTextStyle` 待 `@ooxml-inspector/drawingml` 暴露 `CT_TextListStyle` 读取器后直接接入）。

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
    xmlDocument(): XmlDocument;
}
```

- `FPresentation.firstSlideNum` 在 XML 省略 `firstSlideNum` 时补全规范默认值 `1`；原始声明可通过 `pres.parts.presentation.firstSlideNum` 检查（省略时为 `undefined`）。
- `slideEntries` 按 `sldIdLst` 文档顺序暴露 0-based `index`、`id` 与 `rId`，不触发幻灯片 Part 读取；待后续阶段落地 `SlidePart` / `FSlide` 后再补充 `slides()`、`slideAt(index)`、`slideById(id)` 等按需加载入口。

### 3.3 公共画布 `CommonSlideData`（`p:cSld`）

`src/parts/common-slide/` 提供包内流式读取器 `readCommonSlideData(r, tag, expectedNs, errorCode, partPath)`，供幻灯片、版式、母版和备注页共享（内部按职责拆分为 `index.ts`、`types.ts`、`context.ts`、`background.ts`、`non-visual.ts`、`shape-tree.ts`、`graphic.ts`）。

- **模型结构与省略语义**：
  - `CommonSlideData` 区分省略的 `name`（`undefined`）与显式空串 `""`，保留可选背景 `bg`、必填形状树 `spTree` 和扩展列表 `extLst`。
  - `SlideBackground` 以 `type` 区分直接背景 `bgPr`（必填 `fill`、可选 `shadeToTitle` 和 `extLst`）与主题引用 `bgRef`（必填 `idx` 与可选 `color`），保留 `bwMode` 省略态，不解析主题样式矩阵。
  - 根 `<p:spTree>` 与嵌套 `<p:grpSp>` 统一读为 `GroupShapeObject`，`children` 按文档顺序保留六类对象（`sp`、`pic`、`cxnSp`、`grpSp`、`graphicFrame`、`contentPart`）及对象位 `<mc:AlternateContent>`。`Placeholder` 保留 `type`、`orient`、`sz`、`idx` 与 `hasCustomPrompt` 省略态；形状的 `txBox` 取自 `<p:cNvSpPr/@txBox>`；`SlideGraphic` 保留 `graphicData/@uri` 及直接图表引用 `chartRId`、`chartExRId`。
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
  - `<p:sp>` / `<p:pic>` / `<p:cxnSp>` 内的 `<p:style>`；
  - `<p:graphicFrame>` 中除 `<c:chart>` / `<cx:chart>` 外的载荷（如 `<a:tbl>`）。

## 4. 错误边界（`PptxError`）

- 底层 ZIP/OPC 错误（`OpcError`）与 XML 语法/UTF-8 错误（`XmlError`）原样透出。
- PresentationML 领域错误抛出 `PptxError`：

| `PptxError.code` | 触发条件 |
| --- | --- |
| `MISSING_PRESENTATION` | 包根关系中找不到 `officeDocument` 目标 Part，或该关系指向外部/缺失目标 |
| `INVALID_PRESENTATION` | `presentation.xml` 根节点不是 `<presentation>`，子元素乱序或重复，缺少必填 `<notesSz>`，必填属性缺失，同列表内 `sldId/@id` 或 `sldMasterId/@id` 重复，或枚举/数值/百分比/扩展结构非法 |

## 5. 解析规则实测依据索引

1. [presentation.md](../../research/pptx/presentation.md)：主 Part 定位、Strict/Transitional 命名空间、0 页幻灯片合法性、`<p:sldIdLst>` 文档顺序决定页序、`sldSz` 宽屏与 4:3 的 `type` 写出差异及 `firstSlideNum`。
2. [common-slide.md](../../research/pptx/common-slide.md)：公共画布、背景、形状树、非视觉属性、占位符与原生扩展。
