# @ooxml-inspector/docx

English | [中文](./README.zh-CN.md)

Read-only WordprocessingML (`.docx`) inspection in pure TypeScript. Open a Transitional or Strict document, inspect its main Part, background colors, paragraphs, runs, tables, content controls, section properties, and drawings, and read images, charts, styles, numbering, settings, footnotes, endnotes, comments, headers, footers, themes, font tables, custom XML data, and document properties on demand.

## Installation

```bash
pnpm add @ooxml-inspector/docx
```

ESM for Node.js 20+, Bun, and modern browsers. No native bindings or peer dependencies. The `ooxml-inspector` umbrella package also exports `openDocument`.

## Quick start

```ts
import { readFileSync } from 'node:fs';
import { openDocument } from '@ooxml-inspector/docx';

const doc = openDocument(readFileSync('report.docx'));
console.log(doc.text());
for (const block of doc.blocks()) {
    if (block.kind === 'paragraph') {
        console.log(block.styleId, block.text());
    } else {
        for (const row of block.rows()) {
            for (const cell of row.cells()) console.log(cell.gridSpan, cell.text());
        }
    }
}
for (const section of doc.sections()) {
    console.log(section.header()?.blocks, section.footer('first')?.blocks);
}

const main = doc.parts.document;
console.log(main.path, main.conformance, main.background, main.body?.blocks);
console.log(doc.parts.coreProperties()?.title);
console.log(doc.parts.appProperties()?.Words);
console.log(doc.parts.customProperties()?.properties);
console.log(doc.parts.fontTable()?.fonts);
for (const item of doc.parts.customXml()) {
    console.log(item.properties?.itemId, item.xmlDocument().root.name);
}
console.log(doc.parts.styles()?.styles);
const numbering = doc.parts.numbering();
console.log(numbering?.abstractNums, numbering?.instances);
console.log(doc.parts.settings()?.evenAndOddHeaders);
console.log(doc.parts.footnotes()?.footnotes);
console.log(doc.parts.endnotes()?.endnotes);
console.log(doc.parts.theme()?.themeElements.clrScheme.name);
for (const image of doc.parts.embeddedPictures()) console.log(image.path);
for (const chart of [...doc.parts.charts(), ...doc.parts.chartExs()]) {
    console.log(chart.path, doc.parts.chartStyle(chart)?.id, doc.parts.chartColorStyle(chart)?.meth);
}
console.log(doc.diagnostics());

const tree = doc.xmlDocument();
console.log(tree.root.child('body', tree.root.namespace)?.rawStr());
```

## Inspection boundaries

- `openDocument(bytes, options?)` and `FDocument.open(bytes, options?)` follow the package root `officeDocument` relationship. `maxUncompressedBytes` defaults to 200 MiB.
- `doc.blocks()` returns direct body paragraphs and tables in order. `doc.paragraphs()` and `doc.tables()` reuse those objects. Follow `cell.blocks()` to inspect nested tables. `cell.gridSpan` defaults to `1` and preserves large integers as strings. Check `cell.partModel.tcPr?.gridSpan` for the original declaration.
- `doc.text()` and `cell.text()` join direct paragraphs with `'\n'`, keeping empty paragraphs and skipping tables. `paragraph.text()` includes hyperlink text and stored field results, selects run compatibility branches by supported namespace, and skips drawings, symbols, and field instructions. `paragraph.styleId` reports only the declared style.
- `doc.sections()` lists explicit section properties from top-level paragraphs followed by the final body declaration. `section.header(type?)` and `section.footer(type?)` read the first matching reference in that section. Choose `'default'` (the default), `'first'`, or `'even'`. Missing references return `undefined`. Page switches and section inheritance do not affect lookup. A broken matching relationship throws on access.
- A missing body yields `undefined`. An empty body yields `{ blocks: [], sectPr: undefined }`. In the Part Model, `body.blocks` and `cell.partModel.blocks` retain direct paragraphs, tables, revision containers, and comment and move range markers in document order. Check `block.type` before accessing `block.paragraph` or `block.table`.
- Inspect tracked changes in `body.blocks` and `paragraph.partModel.content` via `type` and `content`. The Part Model also preserves deleted text, structural revisions, and previous properties and grids. Block and text views skip revision containers, including insertions. They do not accept or reject changes.
- Inspect content controls via `type === 'sdt'` in block and inline content. Read `sdtPr`, `sdtEndPr`, and `sdtContent` for properties, end formatting, and cached content. Tables and rows with controls expose `sdtRows` and `sdtCells`. Each control’s zero-based `index` counts both controls and direct rows or cells. Block, row, cell, and text views skip controls. All four positions share a limit of 32 nested controls per path.
- `doc.parts.customXml()` lists data items and their optional `properties` in main document relationship order. It returns an empty array if none are declared. The reader does not evaluate XPath or update bindings. `fontTable()` retains embedded font references without loading font data. `appProperties()` and `customProperties()` read extended and custom document properties from package root relationships. These three methods return `undefined` for absent relationships.
- `doc.parts.footnotes()?.footnotes` and `doc.parts.endnotes()?.endnotes` preserve note order, duplicate IDs, empty notes, and special entries. Each method returns `undefined` when its relationship is absent. Inspect `footnotePr` and `endnotePr` separately in settings and section properties. Paragraph text skips note markers and keeps any following custom mark text. References remain unresolved.
- `doc.parts.comments()?.comments` keeps empty comments, duplicate IDs, and content blocks in order. Use `Comment.author` for attribution. `doc.parts.people()?.people` provides optional identity and presence metadata and may omit some authors.
- Inspect replies and completion flags via `doc.parts.commentsExtended()?.entries`, durable IDs via `doc.parts.commentsIds()?.entries`, and additional metadata via `doc.parts.commentsExtensible()?.entries`. Each method returns `undefined` for a missing relationship. The Facade skips comment markers and does not assemble threads.
- Paragraphs retain runs, bookmarks, hyperlinks, and simple fields. Tables retain their declared grid, rows, cells, `gridSpan`, and `vMerge` properties (Transitional `hMerge` is skipped and remains available in the XML tree). A missing grid stays `undefined`. Nested tables and inline containers (hyperlinks and simple fields combined) have independent limits of 32 levels. Exceeding either throws the error for the containing Part.
- Inspect `body.sectPr` for the final section and `paragraph.pPr?.sectPr` for earlier sections. Pass each reference’s `rId` to `doc.parts.header(rId)` or `doc.parts.footer(rId)` to read its direct paragraphs and tables. References to the same Part share one instance across sections. The reader does not select a header or footer for a page, apply section inheritance, evaluate fields, or compute layout.
- In a run, `drawing.items` retains inline drawings, floating anchors, and compatibility branches in order. Runs and drawings share a limit of 32 nested `mc:AlternateContent` levels. Both retain all choices and the optional fallback.
- Inspect `graphic.shape` and `graphic.group.items` on inline drawings and anchors. A first text box stores its blocks in `shape.txbx.blocks`. Later boxes retain `shape.linkedTxbx.id` and `seq`. The Part Model preserves group order and nesting without distributing text across boxes.
- `embeddedPictures()`, `charts()`, and `chartExs()` scan the main body only, including nested tables, hyperlinks, simple fields, and every compatibility branch. They read only direct `graphicData` payloads and skip groups, text boxes, content controls, and revisions. Each list preserves duplicate references in document order and is cached after a successful scan. The picture list includes only embedded references and does not read image bytes. For other sources, use `doc.parts.embeddedImage(header.rawPart, rId)` with the declaring Part.
- `chartStyle(chart)` and `chartColorStyle(chart)` accept only chart instances loaded by this document. They return `undefined` when the chart has no corresponding relationship.
- `doc.parts.settings()` and `doc.parts.theme()` return `undefined` when the corresponding relationship is absent. Settings preserve zoom, default tab stops, revision tracking, document protection, the odd/even header switch, and compatibility entries. The theme exposes DrawingML color, font, and format schemes. Use the XML tree for skipped settings, graphic payloads, and wrappers.
- `doc.parts.styles()` and `doc.parts.numbering()` follow separate main document relationships. Each returns `undefined` if its relationship is absent and caches the Part after a successful read. Styles retain duplicate IDs and multiple defaults in document order. Numbering retains abstract definitions, levels, and instance overrides. The reader does not compute inherited styles or list labels.
- If a numbering instance lacks the required `w:numId`, its `numId` stays `undefined` and the numbering Part reports `MISSING_REQUIRED_ATTRIBUTE`. An unresolved `abstractNumId` reference is preserved as declared.
- `doc.xmlDocument()` and `main.xmlDocument()` build and share one tree on first use. `doc.rawPart` and `doc.rawPackage` expose the underlying OPC data. `diagnostics()` only covers loaded Parts.

## Errors

`DocxError` reports `MISSING_DOCUMENT` for a missing, external, or unresolved main relationship and `INVALID_DOCUMENT` for invalid main document structure or modeled attributes. Invalid relationships or Part structure raise `INVALID_STYLES`, `INVALID_NUMBERING`, `INVALID_SETTINGS`, `INVALID_HEADER`, or `INVALID_FOOTER` when the corresponding Part is requested. A missing header or footer ID also raises the corresponding error.

Metadata accessors throw for external or dangling relationships, duplicate single-valued relationships, or invalid modeled declarations. `fontTable()` raises `INVALID_FONT_TABLE`, `customXml()` (including item properties) raises `INVALID_CUSTOM_XML`, `appProperties()` raises `INVALID_APP_PROPERTIES`, and `customProperties()` raises `INVALID_CUSTOM_PROPERTIES`. OPC skips incomplete relationship entries with a missing or empty `Target` and reports them in `doc.rawPackage.diagnostics()`. Content control errors use the containing Part’s code. XML syntax errors propagate as `XmlError`.

For invalid note relationships or declarations, `footnotes()` raises `INVALID_FOOTNOTES` and `endnotes()` raises `INVALID_ENDNOTES`. Invalid run references and note properties use the containing Part’s error code.

Invalid comment relationships or declarations raise `INVALID_COMMENTS` (`comments()`), `INVALID_COMMENTS_EXTENDED` (`commentsExtended()`), `INVALID_COMMENTS_IDS` (`commentsIds()`), `INVALID_COMMENTS_EXTENSIBLE` (`commentsExtensible()`), or `INVALID_PEOPLE` (`people()`). Invalid anchors and paragraph IDs use the containing Part’s error code.

Theme relationship and parsing failures raise `DrawingMlError` with `INVALID_THEME`. OPC errors and WordprocessingML XML errors propagate unchanged. Failed loads can be retried.

DrawingML errors inside a drawing become a `DocxError` for the containing Part with the original `cause`. Invalid image sources or relationships raise `DocxError` with `INVALID_IMAGE`. Invalid chart instances, relationships, or fatal chart, style, and color style structure errors raise `DrawingMlError` with `INVALID_CHART` (non-fatal tolerated deviations are recorded in `doc.diagnostics()`). Malformed chart XML raises `XmlError`.
