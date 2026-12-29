# @ooxml-inspector/pptx

[English](./README.md) | 中文

面向测试、评测与导出检查的纯 TypeScript 只读 PowerPoint（`.pptx` / `.pptm` / `.potx`）检查库，既提供高层语义查询，又无损保留底层 OOXML 细节，按需检查演示文稿、幻灯片、备注页、版式、母版、主题与图表。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（纯 ESM，无原生编译依赖）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/pptx
```

若同时需要检查 `.xlsx` 或 `.docx`，可直接安装总入口包 `ooxml-inspector`。

## 快速开始

```ts
import { readFileSync } from 'node:fs';
import { openPresentation } from '@ooxml-inspector/pptx';

const pres = openPresentation(readFileSync('slides.pptx'));
console.log(pres.slideSize, pres.firstSlideNum, pres.slideCount);

for (const slide of pres.slides()) {
    console.log(slide.slideNumber, slide.hidden, slide.objects().map((o) => o.kind));
    for (const shape of slide.shapes()) {
        console.log(shape.name, shape.isTextBox, shape.text());
    }
}
```

## 三层检查视图

按检查粒度逐层下钻，未访问的幻灯片与关联 Part 不会提前解析：

| 视图 | 适用场景 | 入口 |
| --- | --- | --- |
| **Facade**（`F*` 高层语义） | 查演示文稿元信息、幻灯片页码与隐藏态、展开 MCE 后的画布对象、形状文本、表格及单元格文本、超链接与动作、图片和图表解引用 | `openPresentation()` 返回的 `FPresentation`、`FSlide`、`FSlideLayout`、`FSlideMaster`、`FNotesSlide`、`FSlideObject` |
| **Part Model**（1:1 OOXML） | 核对原始 `presentation.xml`、形状树、表格、锁定、样式引用、备注页、版式、母版、主题与图表声明 | `pres.parts.*`、`slide.parts.*` 与元素级 `.partModel` |
| **XML Tree & OPC** | 检查未建模区块、原始 MCE 分支或包内任意 Part | `xmlDocument()`（Part 级按需缓存）、`pres.rawPackage` |

## 常见检查任务

### 1. 幻灯片画布对象、图片与图表

```ts
const pres = openPresentation(bytes);
const slide = pres.slideAt(0); // 或 pres.slideById(256)

if (slide) {
    // objects() 自动展开受支持的 MCE 分支并保留组合层级（group.children()）
    for (const obj of slide.objects()) {
        if (obj.kind !== 'contentPart') {
            const click = obj.hlinkClick();
            console.log(click?.action, click?.target, obj.hlinkHover()?.target);
        }
        if (obj.kind === 'shape') {
            console.log(obj.name, obj.text(), obj.placeholder?.type);
            for (const { trigger, text, hyperlink } of obj.textHyperlinks()) {
                console.log(trigger, text, hyperlink.target, hyperlink.targetSlide()?.slideNumber);
            }
        }
        if (obj.kind === 'picture') console.log(obj.name, obj.imagePart()?.path, obj.imageLink());
        if (obj.kind === 'graphicFrame') {
            const cell = obj.table()?.cell(0, 0);
            console.log(cell?.text(), cell?.textHyperlinks());
            console.log(obj.chart()?.path, obj.chartEx()?.path);
        }
        if (obj.kind === 'contentPart') console.log(obj.targetPart().path);
    }

    // 顶层子集投影（不拍平组合）
    console.log(slide.shapes().length, slide.pictures().length);
}
```

### 2. 备注页、版式、母版与主题

```ts
// 演示文稿级母版、版式与主题
for (const master of pres.slideMasters()) {
    console.log(master.name, master.layouts().length, master.parts.slideMaster.clrMap);
}
console.log(pres.slideLayouts().map((l) => [l.type, l.name]));
console.log(pres.parts.notesMaster()?.notesStyle, pres.parts.handoutMaster()?.clrMap);
console.log(pres.parts.presentationProperties()?.showPr?.slideList);
console.log(pres.parts.tableStyles()?.tblStyle.length);
console.log(pres.parts.theme()?.name, pres.parts.coreProperties()?.title);
console.log(pres.parts.extendedProperties()?.Slides);
console.log(pres.parts.customProperties()?.properties);

// 单页级关联（按需沿 slide -> layout -> master -> theme 或 slide -> notesSlide -> notesMaster -> theme 解析）
const slide = pres.slideAt(0);
if (slide) {
    const layout = slide.layout();
    console.log(layout?.name, layout?.master()?.path, layout?.objects().length);
    const notes = slide.notesSlide();
    console.log(notes?.shapes().find((s) => s.placeholder?.type === 'body')?.text());
    console.log(slide.parts.notesMaster()?.cSld.bg, slide.parts.notesMasterTheme()?.name);
    console.log(layout?.parts.slideLayout.type, slide.parts.theme()?.name);
    console.log(slide.parts.themeOverride()?.clrScheme?.name);
}
```

### 3. 批注与作者

`pres.legacyCommentAuthor(id)` 按数字编号查询，`pres.author(id)` 按 GUID 忽略大小写查询，未命中均返回 `undefined`。作者缺失时，`slide.legacyComments()` 抛出 `INVALID_COMMENTS`，现代批注与回复仍可读取，`author` 为 `undefined`。可通过 `slide.parts.legacyComments()` 检查原始引用。

```ts
for (const slide of pres.slides()) {
    for (const comment of slide.modernComments()) {
        console.log(comment.author?.name, comment.status, comment.text);
        for (const reply of comment.replies) console.log(reply.author?.name, reply.text);
    }
    for (const comment of slide.legacyComments()) {
        console.log(comment.author.name, comment.text);
    }
}
```

### 4. 下钻 Part Model、XML Tree 与 OPC

```ts
import { drawingTextBodyToPlainText, openPresentation } from '@ooxml-inspector/pptx';

const pres = openPresentation(bytes);
const slide = pres.slideAt(0);

if (slide) {
    // 按原始声明读取所有分支的 SmartArt 点和连接
    for (const data of slide.parts.diagramData()) {
        console.log(data.ptLst.length, data.cxnLst?.length);
    }

    // 收集该页全部分支的标准图表与扩展图表（保留重复引用）
    console.log(slide.parts.charts().length, slide.parts.chartExs().length);
    console.log(slide.parts.embeddedPictures().map((part) => part.path));
    console.log(slide.parts.shapeMedia().map((part) => part.path));
    console.log(slide.parts.embeddedObjects().map((part) => part.path));

    // 任意 DrawingTextBody 均可经纯函数转纯文本
    for (const obj of slide.parts.notesSlide()?.cSld.spTree.children ?? []) {
        if (obj.type === 'sp' && obj.txBody) console.log(drawingTextBodyToPlainText(obj.txBody));
    }

    console.log(slide.parts.legacyComments()?.comments.length);
    for (const part of slide.parts.modernComments()) {
        for (const comment of part.comments) {
            console.log(comment.authorId, comment.replyLst?.length);
        }
    }
    console.log(slide.parts.slide.transition);
    console.log(slide.parts.slide.timing?.bldLst);
    console.log(slide.parts.slide.timing?.tnLst);
    // 读取画布上的标签引用
    const ref = slide.parts.slide.cSld.custDataLst?.tags;
    if (ref) console.log(pres.parts.tags(slide.parts.slide.rawPart, ref.rId).tags);
}
// 仅读取现代批注作者。传统批注作者使用单独的 commentAuthors 关系。
console.log(pres.parts.authors()?.authors.length);
console.log(pres.parts.legacyCommentAuthors()?.authors.length);
console.log(pres.parts.embeddedFonts().map((font) => font.path));
console.log(pres.parts.viewProperties()?.slideViewPr?.cSldViewPr.guideLst);
```

## 支持的 Part 一览

所有读取均经 `openPresentation(bytes, options?)`（`maxUncompressedBytes` 默认 `200 MiB`）进入；完整方法签名与字段定义见随包发布的 TypeScript 类型声明（`.d.ts`）。除 OPC 的 `CoreProperties` 外，每个 Part 模型均实现 `XmlPartModel`（`path`、`rawPart`、`diagnostics`、`xmlDocument()`），未建模 `<p:extLst>` 条目保留为 `UnknownExtension`。

| OOXML Part | 访问入口 | 模型类型 |
| --- | --- | --- |
| `ppt/presentation.xml` | `pres.parts.presentation` | `PresentationPart` |
| `ppt/fonts/*` | `pres.parts.embeddedFonts()` | OPC `Part` |
| `ppt/slides/slide*.xml` | `slide.parts.slide` | `SlidePart` |
| `ppt/notesSlides/notesSlide*.xml` | `slide.parts.notesSlide()` | `NotesSlidePart` |
| `ppt/slideLayouts/slideLayout*.xml` | `pres.parts.slideLayouts()` / `slide.parts.slideLayout()` | `SlideLayoutPart` |
| `ppt/slideMasters/slideMaster*.xml` | `pres.parts.slideMasters()` / `slide.parts.slideMaster()` | `SlideMasterPart` |
| `ppt/notesMasters/notesMaster*.xml` | `pres.parts.notesMaster()` / `slide.parts.notesMaster()` | `NotesMasterPart` |
| `ppt/handoutMasters/handoutMaster*.xml` | `pres.parts.handoutMaster()` | `HandoutMasterPart` |
| `ppt/presProps.xml` | `pres.parts.presentationProperties()` | `PresentationPropertiesPart` |
| `ppt/comments/comment*.xml` | `slide.parts.legacyComments()` | `LegacyCommentsPart` |
| `ppt/commentAuthors.xml` | `pres.parts.legacyCommentAuthors()` | `LegacyCommentAuthorsPart` |
| `ppt/tags/tag*.xml` | `pres.parts.tags(source, rId)` | `TagsPart` |
| `ppt/comments/modernComment*.xml` | `slide.parts.modernComments()` | `ModernCommentsPart` |
| `ppt/authors.xml` | `pres.parts.authors()` | `AuthorsPart` |
| `ppt/viewProps.xml` | `pres.parts.viewProperties()` | `ViewPropertiesPart` |
| `ppt/tableStyles.xml` | `pres.parts.tableStyles()` | `TableStylesPart` |
| `ppt/theme/theme*.xml` | `pres.parts.theme()` / `slide.parts.theme()` | `ThemePart` |
| `ppt/theme/themeOverride*.xml` | `slide.parts.themeOverride()` / `slide.parts.slideLayoutThemeOverride()` / `slide.parts.notesSlideThemeOverride()` / `pres.parts.chartThemeOverride(chart)` | `ThemeOverridePart` |
| `ppt/theme/theme*.xml` | `pres.parts.notesMasterTheme()` / `slide.parts.notesMasterTheme()` / `pres.parts.handoutMasterTheme()` | `ThemePart` |
| `ppt/diagrams/layout*.xml` | `slide.parts.diagramLayouts()` | `DiagramLayoutPart` |
| `ppt/diagrams/colors*.xml` | `slide.parts.diagramColors()` | `DiagramColorsPart` |
| `ppt/diagrams/quickStyle*.xml` | `slide.parts.diagramQuickStyles()` | `DiagramQuickStylePart` |
| `ppt/diagrams/drawing*.xml` | `slide.parts.diagramDrawings()` | `DiagramDrawingPart` |
| `ppt/diagrams/data*.xml` | `slide.parts.diagramData()` | `DiagramDataPart` |
| `ppt/charts/chart*.xml` | `slide.parts.charts()` | `ChartPart` |
| `ppt/charts/chartEx*.xml` | `slide.parts.chartExs()` | `ChartExPart` |
| `ppt/drawings/drawing*.xml` | `pres.parts.chartDrawing(chart)` | `ChartDrawingPart` |
| `ppt/embeddings/*`（图表数据） | `pres.parts.chartExternalData(chart)` | OPC `Part` |
| `ppt/charts/style*.xml` | `pres.parts.chartStyle(chart)` | `ChartStylePart` |
| `ppt/charts/colors*.xml` | `pres.parts.chartColorStyle(chart)` | `ChartColorStylePart` |
| 嵌入图片（按单条关系） | `pres.parts.embeddedImage(source, rId)` | OPC `Part` |
| `ppt/media/*`（嵌入图片） | `slide.parts.embeddedPictures()` | OPC `Part` |
| `ppt/media/*`（嵌入 SVG） | `slide.parts.embeddedSvgPictures()` | OPC `Part` |
| `ppt/media/*`（形状音视频） | `slide.parts.shapeMedia()` | OPC `Part` |
| `ppt/embeddings/*` | `slide.parts.embeddedObjects()` | OPC `Part` |
| `docProps/core.xml` | `pres.parts.coreProperties()` | `CoreProperties` |
| `docProps/app.xml` | `pres.parts.extendedProperties()` | `ExtendedPropertiesPart` |
| `docProps/custom.xml` | `pres.parts.customProperties()` | `CustomPropertiesPart` |

另重导出纯文本辅助函数 `drawingTextBodyToPlainText`。

## 使用边界

- **页码与隐藏页**：`slide.slideNumber` 从 `pres.firstSlideNum`（XML 省略时默认 `1`）起连续编号，隐藏页仍占号；`pres.slideEntries` 仅读取条目元信息，不触发加载幻灯片 Part。
- **超链接与动作**通过 `hlinkClick()`、`hlinkHover()` 和 `textHyperlinks()` 读取。动作可以没有目标。省略或置空 `r:id` 时，`target` 和 `targetSlide()` 均为 `undefined`。指定页动作带非空 ID 时必须指向存在的内部 `slide` 目标。仅调用 `targetSlide()` 时才加载本演示文稿中的匹配页。不会执行动作或打开外部链接。
- **嵌入图片**：`slide.parts.embeddedPictures()` 收集全部兼容分支、组合和 OLE 预览图中 `p:pic` 主图片的 `r:embed` 目标，保留重复引用。链接、仅在扩展中引用的 SVG、形状和背景填充不计入。引用必须是有效的内部图片关系，否则抛出 `PptxError('INVALID_SLIDE')`。
- **SVG 原图** 通过 `slide.parts.embeddedSvgPictures()` 单独读取同一范围内 SVG 扩展的嵌入目标。仅含链接的扩展不计入。两份列表可能长度不同，请按原始关系核对。
- **形状媒体**：`slide.parts.shapeMedia()` 返回所有分支中 `p:nvPr` 引用的包内音视频。同一文件可由标准声明和媒体扩展各引用一次。`r:link` 也可指向包内。列表跳过外部目标，不选择播放来源。关系缺失、类型错误或内部目标缺失会抛出 `PptxError('INVALID_SLIDE')`。
- **嵌入字体**：`pres.parts.presentation.embeddedFontLst` 保留字体和各字形的关系 ID。`pres.parts.embeddedFonts()` 按声明顺序返回包内目标，保留重复引用，不读取字体数据。
- **嵌入对象**：`slide.parts.embeddedObjects()` 按声明顺序返回所有分支中 `p:oleObj` 的包内嵌入目标（原始 OPC `Part`），保留重复引用。同一工作簿可能出现两次。跳过链接对象和外部目标，不读取或激活载荷。关系缺失、类型错误或内部目标缺失会抛出 `PptxError('INVALID_SLIDE')`。
- **图表样式与配色** 接受同一演示文稿读取的普通或扩展图表实例。两种关系独立，缺少时分别返回 `undefined`，不会计算最终样式。
- **图表数据** 只按本演示文稿图表的 `externalData` 声明定位内部目标。未声明或链接到外部时返回 `undefined`。返回的 OPC 部件不会自动打开为工作簿。
- **SmartArt** 通过 `r:dm`、`r:lo`、`r:cs`、`r:qs` 分别读取数据、布局、配色和快速样式。缺少 `r:dm` 时幻灯片解析失败。每缺少一个布局、配色或样式属性，就记录一条 `MISSING_REQUIRED_ATTRIBUTE` 诊断，对应列表跳过该项。请通过 `GraphicFrameObject.graphic.diagramRelIds` 或 `FGraphicFrame.partModel.graphic.diagramRelIds` 核对关系，避免按下标配对。
- **图示绘图缓存** 通过 `slide.parts.diagramDrawings()` 读取。关系 ID 来自图示数据的根扩展，目标由幻灯片关系表定位。缓存反映上次布局，可能与当前数据不同。
- **画布导航**中，`slide.layout()`、`layout.master()` 和 `slide.notesSlide()` 在缺少关系时返回 `undefined`。同一演示文稿内，各入口按规范路径复用同类门面。每个画布只列出自身对象，备注正文可按占位符选择。
- **MCE 分支展开**以各画布自身的 Transitional / Strict 根命名空间和受支持的 ChartEx 命名空间为准。`objects()` 只展开生效分支，`shapes()` 和 `pictures()` 只筛选顶层对象。幻灯片和版式的 `.parts.charts()` 与 `.parts.chartExs()` 遍历全部分支。查看未命中的非图表分支可访问各画布 `.parts` 下的 `cSld.spTree` 或调用画布的 `xmlDocument()`。
- **主题不回退也不合并覆盖**：`slide.parts.theme()` 仅沿 `slide → slideLayout → slideMaster → theme` 读取，不回退到 `pres.parts.theme()`，也不合并 `themeOverride`；同理 `slide.parts.notesMaster()` 仅沿本页备注页查找，不回退到主 Part 的 `notesMasterId`。
- **区分省略与默认值**：Part Model 中未声明的属性保留 `undefined`（例如核对文本框是否显式声明 `txBox="0"` 请读 `shape.partModel.cNvSpPr.txBox`）；不计算占位符跨层继承或主题色推导。
- **用户定义标签**：将声明所在部件的 `rawPart` 和 `tags.rId` 传给 `pres.parts.tags`。标签保留原顺序和同名项。`custData` 仍只保留关系 ID。
- **单张嵌入图片**：将声明所在部件的 `rawPart` 和图片的 `embed` 传给 `pres.parts.embeddedImage`，可用于母版和版式填充。来源或内部图片引用无效时抛出 `PptxError('INVALID_IMAGE')`。返回原始 OPC 部件，不解码。
- **扩展与自定义文档属性**：`pres.parts.extendedProperties()` 与 `pres.parts.customProperties()` 按包根关系读取，缺少关系时返回 `undefined`。扩展属性保留原始元素名和文件声明的统计值（显式空 `<Company/>` 返回 `''`，省略返回 `undefined`）。与 `docProps/core.xml`（`OpcError`）不同，`app.xml` 与 `custom.xml` 的关系和结构错误抛出 `PptxError`。

## 错误处理

遇到结构非法、损坏关系或缺失目标时立即抛出类型化错误（不静默修复）：

- **`PptxError`**（`code: PptxErrorCode`、`path?`、`cause?`）：PresentationML 领域错误（演示文稿、演示文稿属性、视图属性、幻灯片、版式、母版、备注页、传统和现代批注及其作者、扩展与自定义文档属性、画布对象关系解引用）；嵌入字体属性、传统批注位置、现代批注位置与正文、动画值中的颜色、时间节点百分比与图形目标、图形动画构建、视图几何值、演示文稿属性颜色、画布与文本样式内部触发的 `DrawingMlError` 会包装为宿主 Part 的 `PptxError` 并保留 `cause`。
- **`DrawingMlError`**（从本包重导出，`code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`、`path?`）：由主题、表格样式、图示与图表入口（`theme()`、`themeOverride()`、`slideLayoutThemeOverride()`、`notesSlideThemeOverride()`、`chartDrawing()`、`chartThemeOverride()`、`notesMasterTheme()`、`handoutMasterTheme()`、`tableStyles()`、`diagramData()`、`diagramDrawings()`、`diagramLayouts()`、`diagramColors()`、`diagramQuickStyles()`、`charts()`、`chartExs()`、`chartStyle()`、`chartColorStyle()`、`chartExternalData()`、`frame.chart()`、`frame.chartEx()`）直接抛出。
- **`OpcError`**（来自 `@ooxml-inspector/opc`）：ZIP 损坏、超出 `maxUncompressedBytes`、路径穿越或 `docProps/core.xml` 非法。
- **`XmlError`**（来自 `@ooxml-inspector/xml`）：XML 语法错误或非法 UTF-8。

每个 Part 的 `diagnostics` 数组以 `PartDiagnostic` 记录放行的非标准声明。`pres.diagnostics()` 先按归档顺序返回 `pres.rawPackage.diagnostics()` 中的全部 OPC 关系诊断（包括因 `Id` 或 `Target` 缺失或为空而跳过的声明），再按首次加载顺序汇总已缓存的业务 Part 诊断，不触发额外解析。

```ts
import { DrawingMlError, openPresentation, PptxError } from '@ooxml-inspector/pptx';

try {
    const pres = openPresentation(bytes, { maxUncompressedBytes: 50 * 1024 * 1024 });
    console.log(pres.slideAt(0)?.shapes().length);
} catch (err) {
    if (err instanceof PptxError || err instanceof DrawingMlError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## 许可

MIT
