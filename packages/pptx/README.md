# `@ooxml-inspector/pptx`

English | [中文](./README.zh-CN.md)

Read-only PresentationML (`.pptx` / `.pptm` / `.potx`) inspector in pure TypeScript with three progressive inspection levels: **Facade · Part Model · XML Tree**.

Inspect presentations, slides, shape trees, standard charts, and OPC core properties on demand. Use `pres.rawPackage` to inspect layouts, masters, and notes.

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
import { DrawingMlError, openPresentation, PptxError } from '@ooxml-inspector/pptx';

try {
    const pres = openPresentation(bytes);

    // 1. Facade: slide size, notes size, first slide number, and ordered slide entries
    console.log(pres.slideSize, pres.notesSize, pres.firstSlideNum, pres.slideCount);
    console.log(pres.slideEntries);

    // 2. Part Model: 1:1 faithful ppt/presentation.xml declaration & OPC core properties
    console.log(pres.parts.presentation.sldMasterIds);
    console.log(pres.parts.presentation.firstSlideNum); // undefined when omitted in XML
    console.log(pres.parts.coreProperties()?.title);

    // 3. Slides & Charts: lazy FSlide, SlidePart, and standard charts
    const slide = pres.slideAt(0);
    if (slide) {
        console.log(slide.slideId, slide.path, slide.parts.slide.cSld.spTree.children);
        console.log(slide.parts.slide.clrMapOvr, slide.parts.charts());
        console.log(slide.xmlDocument().findFirst('transition')?.rawStr());
    }

    // 4. XML Tree & OPC: on-demand Part-level XmlDocument and raw OPC package
    console.log(pres.xmlDocument().findFirst('defaultTextStyle')?.rawStr());
    console.log(pres.rawPackage.part('/ppt/slideLayouts/slideLayout1.xml')?.text());
} catch (err) {
    if (err instanceof PptxError || err instanceof DrawingMlError) {
        console.error(err.code, err.path, err.message);
    } else {
        throw err;
    }
}
```

`slideEntries` reads metadata only. Look up a slide by zero-based position with `slideAt(index)` or by slide ID with `slideById(id)`. Both return `undefined` for a missing entry. Call `slides()` to load all slides in document order. Invalid slide relationships raise `MISSING_SLIDE_PART` and invalid slide declarations raise `INVALID_SLIDE`.

`slide.parts.charts()` traverses groups and all compatibility branches, preserving declaration order and duplicate standard chart references. Inspect extended chart references separately through `SlideGraphic.chartExRId`. Invalid standard chart relationships raise `DrawingMlError('INVALID_CHART')`.

## Public API

- **Entry & Facade**: `openPresentation`, `FPresentation`, `OpenPresentationOptions`, `PresentationParts`, `PresentationSlideEntry`, `FSlide`, `SlideParts`
- **Part Model**: `PresentationPart`, `SlidePart`, `SlideExtension`, `ColorMappingOverride`, `ColorMapping`, `CommonSlideData`, `ShapeTreeObject`, `SlideGraphic`, `ChartPart`, `SlideMasterIdEntry`, `NotesMasterIdEntry`, `HandoutMasterIdEntry`, `SlideIdEntry`, `SlideSize`, `SlideSizeType`, `NotesSize`, `PresentationConformance`, `PresentationExtension`, `UnknownExtension`, `XmlPartModel`, plus related canvas and DrawingML data types (see `.d.ts`)
- **Errors**: `PptxError`, `PptxErrorCode`, `PptxErrorOptions`, `DrawingMlError`, `DrawingMlErrorCode`, `DrawingMlErrorOptions`

## License

[MIT](../../LICENSE)
