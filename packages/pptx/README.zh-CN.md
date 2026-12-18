# `@ooxml-inspector/pptx`

[English](./README.md) | 中文

纯 TypeScript 实现的 PresentationML（`.pptx` / `.pptm` / `.potx`）只读检查包，提供 **Facade · Part Model · XML Tree** 三层渐进检查视图。

当前起步范围覆盖演示文稿主 Part（`ppt/presentation.xml`）、`FPresentation` 门面、OPC 核心属性（`docProps/core.xml`）及 Part 级按需 `xmlDocument()` / `rawPackage` 下钻；单页幻灯片（`slide*.xml`）、版式、母版与备注尚未建立 Part Model，可通过 `pres.rawPackage` 直接检查。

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
import { openPresentation, PptxError } from '@ooxml-inspector/pptx';

try {
    const pres = openPresentation(bytes);

    // 1. Facade：画布尺寸、备注尺寸、起始页码与按播放顺序排列的幻灯片条目
    console.log(pres.slideSize, pres.notesSize, pres.firstSlideNum, pres.slideCount);
    console.log(pres.slideEntries);

    // 2. Part Model：1:1 忠实的 ppt/presentation.xml 声明与 OPC 核心属性
    console.log(pres.parts.presentation.sldMasterIds);
    console.log(pres.parts.presentation.firstSlideNum); // XML 省略时保持 undefined
    console.log(pres.parts.coreProperties()?.title);

    // 3. XML Tree 与 OPC：Part 级按需 XmlDocument 与底层 OPC 包
    console.log(pres.xmlDocument().findFirst('defaultTextStyle')?.rawStr());
    console.log(pres.rawPackage.part('/ppt/slides/slide1.xml')?.contentType);
} catch (err) {
    if (err instanceof PptxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## 公开导出

- **入口与 Facade**：`openPresentation`、`FPresentation`、`OpenPresentationOptions`、`PresentationParts`、`PresentationSlideEntry`
- **Part Model**：`PresentationPart`、`SlideMasterIdEntry`、`NotesMasterIdEntry`、`HandoutMasterIdEntry`、`SlideIdEntry`、`SlideSize`、`SlideSizeType`、`NotesSize`、`PresentationConformance`、`PresentationExtension`、`UnknownExtension`、`XmlPartModel`
- **错误类型**：`PptxError`、`PptxErrorCode`、`PptxErrorOptions`

## 许可证

[MIT](../../LICENSE)
