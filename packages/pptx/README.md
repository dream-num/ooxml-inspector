# `@ooxml-inspector/pptx`

English | [中文](./README.zh-CN.md)

Read-only PresentationML (`.pptx` / `.pptm` / `.potx`) inspector in pure TypeScript with three progressive inspection levels: **Facade · Part Model · XML Tree**.

Current scope covers the presentation root part (`ppt/presentation.xml`), `FPresentation`, OPC core properties (`docProps/core.xml`), and Part-level lazy `xmlDocument()` / `rawPackage` access; individual slide parts (`slide*.xml`), layouts, masters, and notes are not yet modeled as Part Models and can be inspected via `pres.rawPackage`.

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, no native bindings).
- **Peer dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/pptx
```

Or install the top-level aggregate package `ooxml-inspector` and import `openPresentation` or `ooxml-inspector/pptx`.

## Quick Start

```ts
import { openPresentation, PptxError } from '@ooxml-inspector/pptx';

try {
    const pres = openPresentation(bytes);

    // 1. Facade: slide size, notes size, first slide number, and ordered slide entries
    console.log(pres.slideSize, pres.notesSize, pres.firstSlideNum, pres.slideCount);
    console.log(pres.slideEntries);

    // 2. Part Model: 1:1 faithful ppt/presentation.xml declaration & OPC core properties
    console.log(pres.parts.presentation.sldMasterIds);
    console.log(pres.parts.presentation.firstSlideNum); // undefined when omitted in XML
    console.log(pres.parts.coreProperties()?.title);

    // 3. XML Tree & OPC: on-demand Part-level XmlDocument and raw OPC package
    console.log(pres.xmlDocument().findFirst('defaultTextStyle')?.rawStr());
    console.log(pres.rawPackage.part('/ppt/slides/slide1.xml')?.contentType);
} catch (err) {
    if (err instanceof PptxError) {
        console.error(err.code, err.path, err.message);
    }
}
```

## Public API

- **Entry & Facade**: `openPresentation`, `FPresentation`, `OpenPresentationOptions`, `PresentationParts`, `PresentationSlideEntry`
- **Part Model**: `PresentationPart`, `SlideMasterIdEntry`, `NotesMasterIdEntry`, `HandoutMasterIdEntry`, `SlideIdEntry`, `SlideSize`, `SlideSizeType`, `NotesSize`, `PresentationConformance`, `PresentationExtension`, `UnknownExtension`, `XmlPartModel`
- **Errors**: `PptxError`, `PptxErrorCode`, `PptxErrorOptions`

## License

[MIT](../../LICENSE)
