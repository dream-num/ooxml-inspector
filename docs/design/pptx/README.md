# `@ooxml-inspector/pptx` 模块总体设计

`@ooxml-inspector/pptx` 是面向程序化读取、单元测试、评测系统与导出检查的 PowerPoint（`.pptx` / `.pptm` / `.potx`）只读检查单入口包。当前依托 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml` 实现 `ppt/presentation.xml` 的流式忠实解析与 `FPresentation` 门面，并声明 `@ooxml-inspector/drawingml` 依赖供后续 `defaultTextStyle`、幻灯片图形/文本与主题复用，整体沿用与 `@ooxml-inspector/xlsx` 一致的三层架构。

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

## 4. 错误边界（`PptxError`）

- 底层 ZIP/OPC 错误（`OpcError`）与 XML 语法/UTF-8 错误（`XmlError`）原样透出。
- PresentationML 领域错误抛出 `PptxError`：

| `PptxError.code` | 触发条件 |
| --- | --- |
| `MISSING_PRESENTATION` | 包根关系中找不到 `officeDocument` 目标 Part，或该关系指向外部/缺失目标 |
| `INVALID_PRESENTATION` | `presentation.xml` 根节点不是 `<presentation>`，子元素乱序或重复，缺少必填 `<notesSz>`，必填属性缺失，同列表内 `sldId/@id` 或 `sldMasterId/@id` 重复，或枚举/数值/百分比/扩展结构非法 |

## 5. 解析规则实测依据索引

1. [presentation.md](../../research/pptx/presentation.md)：主 Part 定位、Strict/Transitional 命名空间、0 页幻灯片合法性、`<p:sldIdLst>` 文档顺序决定页序、`sldSz` 宽屏与 4:3 的 `type` 写出差异及 `firstSlideNum`。
