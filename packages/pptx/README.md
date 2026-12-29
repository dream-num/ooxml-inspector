# @ooxml-inspector/pptx

English | [中文](./README.zh-CN.md)

Pure TypeScript read-only PowerPoint (`.pptx` / `.pptm` / `.potx`) inspection library for tests, evaluations, and export verification, providing both high-level semantic queries and lossless low-level OOXML details across presentations, slides, notes, layouts, masters, themes, and charts.

## Runtime & Dependencies

- **Runtime**: Node.js 20+, Bun, and modern browsers (ESM, pure JS/TS, no native bindings).
- **Peer Dependencies**: None.

## Installation

```bash
pnpm add @ooxml-inspector/pptx
```

If you also inspect `.xlsx` or `.docx` files, install the umbrella package `ooxml-inspector`.

## Quick Start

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

## Three Inspection Levels

Drop down only as far as your check requires; unaccessed slides and related parts are never parsed:

| Level | When to Use | Entry Point |
| --- | --- | --- |
| **Facade** (`F*` Semantics) | Inspect presentation metadata, slide numbering and visibility, MCE-folded canvas objects, shape text, tables and cell text, hyperlinks and actions, and image/chart dereferencing | `FPresentation`, `FSlide`, `FSlideLayout`, `FSlideMaster`, `FNotesSlide`, and `FSlideObject` from `openPresentation()` |
| **Part Model** (1:1 OOXML) | Verify raw `presentation.xml`, shape trees, tables, locks, style references, notes slides, layouts, masters, themes, and charts | `pres.parts.*`, `slide.parts.*`, and element `.partModel` |
| **XML Tree & OPC** | Inspect unmodeled sections, raw MCE branches, or arbitrary package parts | `xmlDocument()` (lazy cached per part), `pres.rawPackage` |

## Common Inspection Tasks

### 1. Slide Canvas Objects, Pictures, and Charts

```ts
const pres = openPresentation(bytes);
const slide = pres.slideAt(0); // or pres.slideById(256)

if (slide) {
    // objects() folds supported MCE branches while preserving group hierarchy (group.children())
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

    // Direct top-level projections (does not flatten groups)
    console.log(slide.shapes().length, slide.pictures().length);
}
```

### 2. Notes Slides, Layouts, Masters, and Themes

```ts
// Presentation-level masters, layouts, and theme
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

// Per-slide lookups (follows slide -> layout -> master -> theme or slide -> notesSlide -> notesMaster -> theme)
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

### 3. Comments and Authors

Use `pres.legacyCommentAuthor(id)` for numeric IDs and `pres.author(id)` for case-insensitive GUIDs. Both return `undefined` on a miss. If an author is missing, `slide.legacyComments()` throws `INVALID_COMMENTS`, while modern comments and replies retain their text with `author` set to `undefined`. Use `slide.parts.legacyComments()` to inspect unresolved references.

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

### 4. Part Model, XML Tree, and OPC Escape Hatches

```ts
import { drawingTextBodyToPlainText, openPresentation } from '@ooxml-inspector/pptx';

const pres = openPresentation(bytes);
const slide = pres.slideAt(0);

if (slide) {
    // Read SmartArt points and connections across all declared branches
    for (const data of slide.parts.diagramData()) {
        console.log(data.ptLst.length, data.cxnLst?.length);
    }

    // Collect standard and extended charts across all branches (preserving duplicates)
    console.log(slide.parts.charts().length, slide.parts.chartExs().length);
    console.log(slide.parts.embeddedPictures().map((part) => part.path));
    console.log(slide.parts.shapeMedia().map((part) => part.path));
    console.log(slide.parts.embeddedObjects().map((part) => part.path));

    // Extract plain text from any DrawingTextBody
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
    // Inspect the tag reference on this canvas
    const ref = slide.parts.slide.cSld.custDataLst?.tags;
    if (ref) console.log(pres.parts.tags(slide.parts.slide.rawPart, ref.rId).tags);
}
// Modern comment authors only. Legacy commentAuthors is a separate relationship.
console.log(pres.parts.authors()?.authors.length);
console.log(pres.parts.legacyCommentAuthors()?.authors.length);
console.log(pres.parts.embeddedFonts().map((font) => font.path));
console.log(pres.parts.viewProperties()?.slideViewPr?.cSldViewPr.guideLst);
```

## Supported Parts

All reads enter through `openPresentation(bytes, options?)` (`maxUncompressedBytes` defaults to `200 MiB`); see the bundled TypeScript declarations (`.d.ts`) for exact method signatures and fields. Every Part Model (except OPC `CoreProperties`) implements `XmlPartModel` (`path`, `rawPart`, `diagnostics`, `xmlDocument()`), and unmodeled `<p:extLst>` entries are preserved as `UnknownExtension`.

| OOXML Part | Accessor | Model Type |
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
| `ppt/embeddings/*` (chart data) | `pres.parts.chartExternalData(chart)` | OPC `Part` |
| `ppt/charts/style*.xml` | `pres.parts.chartStyle(chart)` | `ChartStylePart` |
| `ppt/charts/colors*.xml` | `pres.parts.chartColorStyle(chart)` | `ChartColorStylePart` |
| Embedded image by relationship | `pres.parts.embeddedImage(source, rId)` | OPC `Part` |
| `ppt/media/*` (embedded pictures) | `slide.parts.embeddedPictures()` | OPC `Part` |
| `ppt/media/*` (embedded SVGs) | `slide.parts.embeddedSvgPictures()` | OPC `Part` |
| `ppt/media/*` (shape audio and video) | `slide.parts.shapeMedia()` | OPC `Part` |
| `ppt/embeddings/*` | `slide.parts.embeddedObjects()` | OPC `Part` |
| `docProps/core.xml` | `pres.parts.coreProperties()` | `CoreProperties` |
| `docProps/app.xml` | `pres.parts.extendedProperties()` | `ExtendedPropertiesPart` |
| `docProps/custom.xml` | `pres.parts.customProperties()` | `CustomPropertiesPart` |

Also re-exports `drawingTextBodyToPlainText`.

## Caveats & Boundaries

- **Slide numbering and hidden slides**: `slide.slideNumber` counts continuously from `pres.firstSlideNum` (default `1` when omitted in XML), including hidden slides. `pres.slideEntries` reads entry metadata only without loading slide parts.
- **Hyperlinks and actions** are available through `hlinkClick()`, `hlinkHover()`, and `textHyperlinks()`. An action can have no target. If `r:id` is omitted or empty, both `target` and `targetSlide()` are `undefined`. A specific-slide jump with a nonempty ID requires an internal `slide` relationship to an existing part. Only calling `targetSlide()` loads the matching slide in this presentation. The library never executes actions or opens external links.
- **Embedded pictures**: `slide.parts.embeddedPictures()` collects direct `r:embed` targets of the main blip in each `p:pic` across all branches, groups, and OLE previews. It preserves duplicates and excludes links, SVGs referenced only in extensions, and shape and background fills. Invalid or external image references throw `PptxError('INVALID_SLIDE')`.
- **SVG originals** are available via `slide.parts.embeddedSvgPictures()` for the same set of pictures. It skips link-only extensions. The two lists can differ in length, so use the original relationships to associate images.
- **Shape media**: `slide.parts.shapeMedia()` returns internal audio and video targets referenced by `p:nvPr` across all branches. A standard declaration and a media extension can reference the same file twice. Even `r:link` can resolve inside the package. The list skips external targets and makes no playback selection. Missing relationships, incorrect relationship types, and missing internal targets throw `PptxError('INVALID_SLIDE')`.
- **Embedded fonts**: Inspect font declarations and face IDs in `pres.parts.presentation.embeddedFontLst`. `pres.parts.embeddedFonts()` returns internal targets in declaration order, including repeated references, without reading font data.
- **Embedded objects**: `slide.parts.embeddedObjects()` returns raw OPC `Part` instances for internal targets of embedded `p:oleObj` declarations across all branches in declaration order. The same workbook can appear twice. It skips linked objects and external targets without reading or activating payloads. Missing relationships, incorrect relationship types, and missing internal targets throw `PptxError('INVALID_SLIDE')`.
- **Chart styles and colors** accept a chart or ChartEx instance from the same presentation. Each missing relationship returns `undefined` independently. These methods do not compute effective formatting.
- **Chart data** follows the explicit `externalData` reference of a chart from this presentation. An absent declaration or an external link returns `undefined`. The returned OPC part is not opened as a workbook.
- **SmartArt** data, layouts, colors, and quick styles load independently via `r:dm`, `r:lo`, `r:cs`, and `r:qs`. Missing `r:dm` fails slide parsing. Each missing layout, color, or style attribute produces a `MISSING_REQUIRED_ATTRIBUTE` diagnostic and leaves no placeholder in its list. Check `GraphicFrameObject.graphic.diagramRelIds` or `FGraphicFrame.partModel.graphic.diagramRelIds` before associating parts across lists.
- **Cached SmartArt drawings** are available through `slide.parts.diagramDrawings()`. The data extension declares the ID and the slide owns the relationship. The saved layout may differ from the current data.
- **Canvas navigation** returns `undefined` for absent relationships in `slide.layout()`, `layout.master()`, and `slide.notesSlide()`. Within a presentation, each path reuses the same facade of its kind. Each canvas lists its own objects. Select a notes placeholder explicitly to read its text.
- **MCE branch folding** uses each canvas’s own Transitional or Strict root namespace plus supported ChartEx namespaces. `objects()` selects the effective branch. `shapes()` and `pictures()` filter top-level objects. On slides and layouts, `.parts.charts()` and `.parts.chartExs()` inspect all branches. To inspect non-chart branches that were skipped, use `cSld.spTree` under each canvas’s `.parts` or call `xmlDocument()` on the canvas.
- **No fallback or override merging for themes and masters**: `slide.parts.theme()` follows `slide → slideLayout → slideMaster → theme` without falling back to `pres.parts.theme()` or merging `themeOverride`. Likewise, `slide.parts.notesMaster()` follows only the slide's notes slide without falling back to the presentation's `notesMasterId`.
- **Omitted vs. default values**: Omitted optional attributes remain `undefined` in Part Models (for example, check `shape.partModel.cNvSpPr.txBox` to distinguish omitted vs. explicit `false`). Placeholder inheritance and theme-color resolution are not computed.
- **User-defined tags**: Pass the declaring part’s `rawPart` and `tags.rId` to `pres.parts.tags`. The list preserves order and duplicate names. For `custData`, only the relationship ID is modeled.
- **Single embedded image**: Pass the declaring part’s `rawPart` and the blip’s `embed` ID to `pres.parts.embeddedImage`, including for master and layout fills. An invalid source or internal image reference raises `PptxError('INVALID_IMAGE')`. The returned OPC part is not decoded.
- **Extended and custom document properties**: `pres.parts.extendedProperties()` and `pres.parts.customProperties()` load through package root relationships and return `undefined` when absent. Extended properties preserve stored counts and original element names (`''` for an explicit empty `<Company/>`, `undefined` when omitted). Unlike `docProps/core.xml` (`OpcError`), relationship and schema errors on `app.xml` and `custom.xml` throw `PptxError`.

## Error Handling

Malformed structures, broken relationships, and missing targets fail fast with typed errors:

- **`PptxError`** (`code: PptxErrorCode`, `path?`, `cause?`): PresentationML domain errors (presentation, presentation properties, view properties, slides, layouts, masters, notes slides, legacy and modern comments and their authors, extended and custom document properties, and canvas object dereferencing). `DrawingMlError` raised while parsing embedded font attributes, legacy comment positions, modern comment positions and text, animation colors, timing percentages, graphical animation targets and builds, view geometry, presentation property colors, canvas objects, or text styles is wrapped into the host Part's `PptxError` with `cause`.
- **`DrawingMlError`** (re-exported here, `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'`, `path?`): Thrown directly by theme, table style, diagram, and chart entry points (`theme()`, `themeOverride()`, `slideLayoutThemeOverride()`, `notesSlideThemeOverride()`, `chartDrawing()`, `chartThemeOverride()`, `notesMasterTheme()`, `handoutMasterTheme()`, `tableStyles()`, `diagramData()`, `diagramDrawings()`, `diagramLayouts()`, `diagramColors()`, `diagramQuickStyles()`, `charts()`, `chartExs()`, `chartStyle()`, `chartColorStyle()`, `chartExternalData()`, `frame.chart()`, `frame.chartEx()`).
- **`OpcError`** (from `@ooxml-inspector/opc`): Corrupt ZIP archives, `maxUncompressedBytes` exceeded, path traversal, or invalid `docProps/core.xml`.
- **`XmlError`** (from `@ooxml-inspector/xml`): Malformed XML syntax or invalid UTF-8.

Each Part records tolerated non-standard declarations as `PartDiagnostic` entries in its `diagnostics` array. `pres.diagnostics()` returns all OPC relationship diagnostics from `pres.rawPackage.diagnostics()` in archive order, including declarations skipped for a missing or empty `Id` or `Target`. Diagnostics from cached Parts follow in first-load order. This call does not load additional Parts.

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

## License

MIT
