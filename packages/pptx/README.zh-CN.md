# `@ooxml-inspector/pptx`

[English](./README.md) | 中文

纯 TypeScript 实现的 PresentationML（`.pptx` / `.pptm` / `.potx`）只读检查包，提供 **Facade · Part Model · XML Tree** 三层渐进检查视图。

按需检查演示文稿、幻灯片、备注页、版式、幻灯片/备注/讲义母版、主题、形状树、标准图表、扩展图表与 OPC 核心属性。批注、演示属性与视图属性可通过 `pres.rawPackage` 检查。

## 运行环境与依赖

- **运行环境**：Node.js 20+、Bun 与现代浏览器（ESM，纯 TypeScript/JavaScript，无原生绑定）。
- **Peer Dependencies**：无。

## 安装

```bash
pnpm add @ooxml-inspector/pptx
```

也可直接安装顶层聚合包 `ooxml-inspector`，并导入 `openPresentation` 或 `ooxml-inspector/pptx`。

## 快速上手

```ts
import { DrawingMlError, openPresentation, PptxError } from '@ooxml-inspector/pptx';

try {
    const pres = openPresentation(bytes);

    // 1. Facade：画布尺寸、备注尺寸、起始页码与按文档顺序排列的幻灯片条目
    console.log(pres.slideSize, pres.notesSize, pres.firstSlideNum, pres.slideCount);
    console.log(pres.slideEntries);

    // 2. Part Model：1:1 忠实的 presentation.xml、母版、版式、主题与 OPC 核心属性
    console.log(pres.parts.presentation.sldMasterIds);
    console.log(pres.parts.notesMaster()?.notesStyle, pres.parts.handoutMaster()?.clrMap);
    console.log(pres.parts.presentation.defaultTextStyle?.lvl1pPr?.defRPr?.sz);
    console.log(pres.parts.slideMasters()[0]?.txStyles?.bodyStyle?.lvl1pPr?.bullet);
    console.log(pres.parts.slideMasters(), pres.parts.slideLayouts(), pres.parts.theme());
    console.log(pres.parts.presentation.firstSlideNum); // XML 省略时保持 undefined
    console.log(pres.parts.coreProperties()?.title);

    // 3. 幻灯片与关联 Part：按需加载 FSlide 及其备注页、版式、母版、主题与图表
    const slide = pres.slideAt(0);
    if (slide) {
        console.log(slide.slideNumber, slide.hidden, slide.objects().map(o => o.kind));
        for (const shape of slide.shapes()) console.log(shape.name, shape.text());
        console.log(slide.parts.notesSlide()?.cSld.spTree.children);
        console.log(slide.parts.notesMaster()?.cSld.bg);
        console.log(slide.parts.slideLayout()?.cSld.name, slide.parts.slideMaster()?.clrMap, slide.parts.theme());
        console.log(slide.slideId, slide.path, slide.parts.slide.cSld.spTree.children);
        console.log(slide.parts.slide.clrMapOvr, slide.parts.charts(), slide.parts.chartExs());
        for (const object of slide.objects()) {
            if (object.kind === 'graphicFrame') {
                console.log(object.chart()?.path, object.chartEx()?.path);
            }
        }
        console.log(slide.xmlDocument().findFirst('transition')?.rawStr());
    }

    // 4. XML Tree 与 OPC：Part 级按需 XmlDocument 与底层 OPC 包
    console.log(pres.xmlDocument().findFirst('modifyVerifier')?.rawStr());
    console.log(pres.parts.slideMasters()[0]?.xmlDocument().findFirst('timing')?.rawStr());
    console.log(pres.rawPackage.part('/ppt/presProps.xml')?.text());
} catch (err) {
    if (err instanceof PptxError || err instanceof DrawingMlError) {
        console.error(err.code, err.path, err.message);
    } else {
        throw err;
    }
}
```

`slideEntries` 仅读取条目元信息。`slideAt(index)` 从 0 开始计数，`slideById(id)` 按幻灯片 ID 查找，未命中时均返回 `undefined`。`slides()` 按文档顺序加载所有页面。无效关系抛出 `MISSING_SLIDE_PART`，幻灯片声明非法抛出 `INVALID_SLIDE`。

`slide.slideNumber` 从 `firstSlideNum` 开始，隐藏页仍占号。`objects()` 按声明顺序展开 `<mc:AlternateContent>`，选择首个所有 `Requires` 命名空间均受支持的 `Choice`，否则使用 `Fallback`。核心 PresentationML、DrawingML、Chart 和关系命名空间按当前页的 Transitional / Strict 变体匹配。两种变体还支持 `http://schemas.microsoft.com/office/drawing/2014/chartex`（`cx`）与 `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex`（`cx1`）；要求其他 ChartEx 命名空间（如 `cx2`）的 `Choice` 与其他不支持的命名空间一样被跳过，而 `slide.parts.chartExs()` 会收集全部分支。全部原始分支保留在 `slide.parts.slide.cSld.spTree`。组合通过 `children()` 逐层读取。`shapes()` 和 `pictures()` 仅返回顶层对象。`shape.text()` 在没有文本体时返回 `undefined`，空段落返回空串。其他文本体可用 `drawingTextBodyToPlainText` 转换。

用 `shape.isTextBox` 判断是否为文本框；若要区分省略与显式 `false`，读取 `shape.partModel.cNvSpPr.txBox`。五类画布对象的锁定（及连接线端点）保留在各自的 `partModel.cNv*Pr`，形状、图片和连接线的可选样式引用保留在 `partModel.style`。

`imagePart()` 读取内嵌图片，`imageLink()` 返回外链原始目标或内链规范路径，`targetPart()` 读取内容部件。无效引用在调用时抛出 `INVALID_SLIDE`。`graphicFrame.chart()` 和 `graphicFrame.chartEx()` 分别读取当前框架的标准图表和扩展图表。没有对应引用时返回 `undefined`，表格框架的两个方法均返回 `undefined`。

`pres.parts.slideMasters()` 和 `slideLayouts()` 按母版及其版式引用的文档顺序返回模型，保留重复引用。`pres.parts.theme()` 读取主 Part 直接关联的主题。`slide.parts.theme()` 经本页版式和母版读取主题，不回退到主 Part 的主题，也不合并 `themeOverride`。单条关系缺失时返回 `undefined`。同一演示文稿内的入口按规范路径共享实例。版式和母版错误分别抛出 `INVALID_SLIDE_LAYOUT` 和 `INVALID_SLIDE_MASTER`，主题错误抛出 `DrawingMlError('INVALID_THEME')`。

`pres.parts.notesMaster()` 和 `pres.parts.handoutMaster()` 按主 Part 的引用读取备注母版与讲义母版。引用省略时返回 `undefined`。`slide.parts.notesMaster()` 仅沿本页的备注页关系查找母版，缺少备注页或其母版关系时返回 `undefined`。相同路径的备注母版共享实例。无效的母版引用或声明分别触发 `INVALID_NOTES_MASTER` 或 `INVALID_HANDOUT_MASTER`。

`slide.parts.notesSlide()` 返回关联的 `NotesSlidePart`，没有备注关系时返回 `undefined`。通过 `cSld.spTree.children` 中的形状检查占位符声明与文本。单页备注关系多条、目标为外部或缺失、备注页声明非法时抛出 `INVALID_NOTES_SLIDE`。

`slide.parts.charts()` 和 `slide.parts.chartExs()` 分别收集标准图表（`ChartPart`）与扩展图表（`ChartExPart`）。两者按声明顺序遍历组合及全部兼容分支，保留重复引用，与框架方法按规范路径共享实例。若关系或目标图表结构无效，查询对应图表时抛出 `DrawingMlError('INVALID_CHART')`。底层 `OpcError` 与 `XmlError` 原样透出。

## 公开导出

- **入口与 Facade**：`openPresentation`、`FPresentation`、`OpenPresentationOptions`、`PresentationParts`、`PresentationSlideEntry`、`FSlide`、`SlideParts`
- **画布对象与文本**：`FSlideObject`、`FShape`、`FPicture`、`FConnector`、`FGroupShape`、`FGraphicFrame`、`FContentPart`、`drawingTextBodyToPlainText`
- **Part Model**：`PresentationPart`、`SlidePart`、`SlideExtension`、`NotesSlidePart`、`NotesSlideExtension`、`ColorMappingOverride`、`ColorMapping`、`CommonSlideData`、`ShapeTreeObject`、`SlideGraphic`、`ChartPart`、`ChartExPart`、`SlideMasterIdEntry`、`NotesMasterIdEntry`、`HandoutMasterIdEntry`、`SlideIdEntry`、`SlideSize`、`SlideSizeType`、`NotesSize`、`PresentationConformance`、`PresentationExtension`、`UnknownExtension`、`XmlPartModel`，以及相关画布与 DrawingML 数据类型（见 `.d.ts`）
- **版式与母版**：`SlideLayoutPart`、`SlideLayoutType`、`SlideLayoutExtension`、`SlideMasterPart`、`SlideMasterTextStyles`、`SlideMasterExtension`、`SlideLayoutIdEntry`、`SlideHeaderFooter`、`HeaderFooterExtension`、`NotesMasterPart`、`NotesMasterExtension`、`HandoutMasterPart`、`HandoutMasterExtension`
- **主题**：`ThemePart`、`ThemeElements`、`ThemeFont`、`ThemeFontScheme`、`ThemeFormatScheme`、`FontCollection`、`SupplementalFont`、`ColorScheme`、`CustomColor`、`ExtraColorScheme`
- **错误类型**：`PptxError`、`PptxErrorCode`、`PptxErrorOptions`、`DrawingMlError`、`DrawingMlErrorCode`、`DrawingMlErrorOptions`

## 许可证

[MIT](../../LICENSE)
