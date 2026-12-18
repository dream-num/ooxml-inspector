# `@ooxml-inspector/pptx`

English | [中文](./README.zh-CN.md)

Read-only PresentationML (`.pptx` / `.pptm` / `.potx`) inspector in pure TypeScript with three progressive inspection levels: **Facade · Part Model · XML Tree**.

Inspect presentations, slides, notes slides, layouts, slide/notes/handout masters, themes, shape trees, standard and extended charts, and OPC core properties on demand. Use `pres.rawPackage` to inspect comments, presentation properties, and view properties.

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

    // 2. Part Model: 1:1 faithful presentation.xml, masters, layouts, theme & OPC core properties
    console.log(pres.parts.presentation.sldMasterIds);
    console.log(pres.parts.notesMaster()?.notesStyle, pres.parts.handoutMaster()?.clrMap);
    console.log(pres.parts.presentation.defaultTextStyle?.lvl1pPr?.defRPr?.sz);
    console.log(pres.parts.slideMasters()[0]?.txStyles?.bodyStyle?.lvl1pPr?.bullet);
    console.log(pres.parts.slideMasters(), pres.parts.slideLayouts(), pres.parts.theme());
    console.log(pres.parts.presentation.firstSlideNum); // undefined when omitted in XML
    console.log(pres.parts.coreProperties()?.title);

    // 3. Slides & Related Parts: lazy FSlide, notes slide, layout, master, theme, and charts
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

    // 4. XML Tree & OPC: on-demand Part-level XmlDocument and raw OPC package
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

`slideEntries` reads metadata only. Look up a slide by zero-based position with `slideAt(index)` or by slide ID with `slideById(id)`. Both return `undefined` for a missing entry. Call `slides()` to load all slides in document order. Invalid slide relationships raise `MISSING_SLIDE_PART` and invalid slide declarations raise `INVALID_SLIDE`.

`slide.slideNumber` starts at `firstSlideNum` and counts hidden slides. `objects()` expands `<mc:AlternateContent>` in declaration order, picking the first `Choice` whose `Requires` namespaces are all supported, or falling back to `Fallback`. Core PresentationML, DrawingML, Chart, and Relationships namespaces must match the slide’s Transitional or Strict variant. Both variants also support `http://schemas.microsoft.com/office/drawing/2014/chartex` (`cx`) and `http://schemas.microsoft.com/office/drawing/2015/9/8/chartex` (`cx1`); choices requiring other ChartEx namespaces (such as `cx2`) are skipped like any unsupported namespace, while `slide.parts.chartExs()` collects every branch. All original branches remain available through `slide.parts.slide.cSld.spTree`. Use `children()` to explore each group. `shapes()` and `pictures()` select only top-level objects. `shape.text()` returns `undefined` for an absent text body and an empty string for an empty paragraph. Use `drawingTextBodyToPlainText` for other text bodies.

Use `shape.isTextBox` for a boolean or `shape.partModel.cNvSpPr.txBox` to distinguish omission from explicit `false`. Canvas object locks (and connector endpoints) live on each object's `partModel.cNv*Pr`, and shapes, pictures, and connectors expose optional style references on `partModel.style`.

`imagePart()` reads the embedded image, `imageLink()` returns the original external target or canonical internal path, and `targetPart()` reads a content part. Invalid references raise `INVALID_SLIDE` on access. `graphicFrame.chart()` reads a standard chart and `graphicFrame.chartEx()` reads an extended chart. Each returns `undefined` if the corresponding reference is absent. Both return `undefined` for tables.

`pres.parts.slideMasters()` and `slideLayouts()` follow master and layout references in document order, preserving duplicates. `pres.parts.theme()` reads the presentation's direct theme. `slide.parts.theme()` follows the slide's layout and master without falling back to the presentation theme or merging `themeOverride`. Missing optional relationships return `undefined`. All accessors in one presentation share instances by canonical path. Layout and master errors raise `INVALID_SLIDE_LAYOUT` and `INVALID_SLIDE_MASTER` respectively. Theme errors raise `DrawingMlError('INVALID_THEME')`.

`pres.parts.notesMaster()` and `pres.parts.handoutMaster()` follow the presentation’s master references and return `undefined` for omitted references. `slide.parts.notesMaster()` follows the slide’s notes page and returns `undefined` if that page or its master relationship is absent. Both entry points share the same notes master instance for a given path. Invalid master references or declarations raise `INVALID_NOTES_MASTER` or `INVALID_HANDOUT_MASTER` respectively.

`slide.parts.notesSlide()` returns the associated `NotesSlidePart` or `undefined` if the slide has no notes relationship. Inspect the shapes in `cSld.spTree.children` for placeholder declarations and text. Multiple notes relationships, external or missing targets, and invalid notes slide declarations raise `INVALID_NOTES_SLIDE`.

`slide.parts.charts()` collects standard charts (`ChartPart`) and `slide.parts.chartExs()` collects extended charts (`ChartExPart`). Both traverse groups and all compatibility branches in declaration order, preserve duplicates, and share instances with frame methods by canonical path. Invalid relationships and invalid chart structures raise `DrawingMlError('INVALID_CHART')` on chart access. Underlying `OpcError` and `XmlError` propagate unchanged.

## Public API

- **Entry & Facade**: `openPresentation`, `FPresentation`, `OpenPresentationOptions`, `PresentationParts`, `PresentationSlideEntry`, `FSlide`, `SlideParts`
- **Canvas objects and text**: `FSlideObject`, `FShape`, `FPicture`, `FConnector`, `FGroupShape`, `FGraphicFrame`, `FContentPart`, `drawingTextBodyToPlainText`
- **Part Model**: `PresentationPart`, `SlidePart`, `SlideExtension`, `NotesSlidePart`, `NotesSlideExtension`, `ColorMappingOverride`, `ColorMapping`, `CommonSlideData`, `ShapeTreeObject`, `SlideGraphic`, `ChartPart`, `ChartExPart`, `SlideMasterIdEntry`, `NotesMasterIdEntry`, `HandoutMasterIdEntry`, `SlideIdEntry`, `SlideSize`, `SlideSizeType`, `NotesSize`, `PresentationConformance`, `PresentationExtension`, `UnknownExtension`, `XmlPartModel`, plus related canvas and DrawingML data types (see `.d.ts`)
- **Layouts and masters**: `SlideLayoutPart`, `SlideLayoutType`, `SlideLayoutExtension`, `SlideMasterPart`, `SlideMasterTextStyles`, `SlideMasterExtension`, `SlideLayoutIdEntry`, `SlideHeaderFooter`, `HeaderFooterExtension`, `NotesMasterPart`, `NotesMasterExtension`, `HandoutMasterPart`, `HandoutMasterExtension`
- **Themes**: `ThemePart`, `ThemeElements`, `ThemeFont`, `ThemeFontScheme`, `ThemeFormatScheme`, `FontCollection`, `SupplementalFont`, `ColorScheme`, `CustomColor`, `ExtraColorScheme`
- **Errors**: `PptxError`, `PptxErrorCode`, `PptxErrorOptions`, `DrawingMlError`, `DrawingMlErrorCode`, `DrawingMlErrorOptions`

## License

[MIT](../../LICENSE)
