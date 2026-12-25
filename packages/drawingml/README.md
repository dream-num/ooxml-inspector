# @ooxml-inspector/drawingml

English | [中文](./README.zh-CN.md)

Internal shared DrawingML (ECMA-376 Part 1 §20.1 `a:` Main, §21.4 `dgm:` Diagram, §21.2 `c:` Chart and MS-ODRAWXML §2.10 `dsp:` diagram drawings, §§2.28 and 2.32 diagram layout extensions, §5.15 `cs:` chart styles and colors and §5.22 `cx:` ChartEx) streaming parser in pure TypeScript, built for format packages such as `@ooxml-inspector/xlsx` and `@ooxml-inspector/pptx` (and future `docx` packages).

End users inspecting Office documents should install `ooxml-inspector`, `@ooxml-inspector/xlsx`, or `@ooxml-inspector/pptx` rather than depending on this package directly.

## Runtime & Dependencies

- **Runtimes**: Node.js 20+, Bun, and modern browsers (ESM, pure TypeScript/JavaScript, no native bindings).
- **Peer dependencies**: None.
- **Dependencies**: `@ooxml-inspector/xml`, `@ooxml-inspector/opc`.

## Scope

- **Standalone DrawingML Parts**:
  - `parseThemePart(part)` → `ThemePart` (`a:theme`, Transitional & Strict) with color and font schemes, fill, line, effect, and background fill styles, and a lazy, cached `xmlDocument()`. In the root `extLst`, `themeFamily` provides the theme name, theme ID, and variant ID. Unknown extensions retain their XML nodes.
  - `parseThemeOverridePart(part)` → `ThemeOverridePart` (`a:themeOverride`, Transitional and Strict). Read the declared color, font and format schemes independently. Omitted schemes remain `undefined`.
  - `parseTableStylesPart(part)` → `TableStylesPart` (`a:tblStyleLst`) with the default ID, regional formatting, and theme references.
  - `parseDiagramDataPart(part)` → `DiagramDataPart` (`dgm:dataModel`) with SmartArt points, connections, text, formatting, and layout variables.
  - `parseDiagramDrawingPart(part)` → `DiagramDrawingPart` (`dsp:drawing`) preserves the last layout's cached shape tree, text, and transforms.
  - `parseDiagramLayoutPart(part)` → `DiagramLayoutPart` (`dgm:layoutDef`) preserves sample data, nodes, conditions, loops, and constraints without executing the layout. Check each layout or shape extension’s `type` before reading `node`, which is only available on unknown entries.
  - `parseDiagramColorsPart(part)` → `DiagramColorsPart` (`dgm:colorsDef`) with six color lists per style label.
  - `parseDiagramQuickStylePart(part)` → `DiagramQuickStylePart` (`dgm:styleDef`) with scenes, 3D shape and text properties, and style references.
  - `parseChartDrawingPart(part)` → `ChartDrawingPart` reads chart-owned anchors, shape properties and text. Other objects expose only their kind.
  - `parseChartPart(part)` → `ChartPart` (`c:chartSpace`, including style alternatives and chart extensions, Transitional & Strict) covering all 16 ECMA-376 chart plot types, 4 axis types, display unit labels, series caches/formulas, titles, legends, 3D walls and floors, picture options, data labels, PivotChart formats, drop lines, high-low lines, up/down bars, trendlines, error bars, surface chart band formats, print settings, and `extLst`, with lazy cached `xmlDocument()`.
  - `parseChartExPart(part)` → `ChartExPart` (`cx:chartSpace`) with data dimensions, series layout, data labels, axis scaling, chart and data point formatting, and dashboard declarations.
  - `parseChartStylePart(part)` → `ChartStylePart` (`cs:chartStyle`) with style references, formatting properties and marker layout for chart elements.
  - `parseChartColorStylePart(part)` → `ChartColorStylePart` (`cs:colorStyle`) with the mapping method, colors, variations and extensions.
- **Host-agnostic `a:` subtree streaming readers**:
  - Colors: `readDrawingColor`, `readDrawingColorElement`, `isDrawingColorTag`.
  - Geometry & transforms: `parseDrawingCoordinate`, `parsePositiveCoordinate`, `readDrawingPoint2D`, `readDrawingSize2D`, `readDrawingTransform2D`, `readDrawingGroupTransform2D`, `readDrawingRelativeRect`.
  - Non-visual properties: shared metadata (`readNonVisualDrawingProps`, including hyperlinks and creation IDs), object locks and connector endpoints (`readDrawingNonVisual*Props`).
  - Shape & picture properties: `isDrawingFillTag`, `readDrawingFill` (including linear and path gradients), `readDrawingBlipFill` (tile, stretch, picture effects, and compression settings), `readDrawingLineProperties` (dashes, joins, and line ends), `readDrawingShapeProperties` (preset adjustments, custom geometry, and 3D shape properties), `readDrawingShapeStyle`, `readDrawingGroupShapeProperties`. Both shape readers expose glow, outer shadow, soft edges, and 3D scene properties.
  - Tables: `readDrawingTable` reads grid columns, rows, cells, merge declarations, and direct formatting.
  - Font attributes: `readDrawingTextFontAttributes` reads `CT_TextFont` attributes. The host validates child elements.
  - Text bodies: `readDrawingTextBody` (including insets, overflow, columns, autofit, list styles, paragraph layout, default character properties, bullets and numbering, fonts, spacing, highlights, and underlines), `readDrawingTextListStyle` (`a:CT_TextListStyle` under any host element), `drawingTextBodyToPlainText`.
- **Out of scope**: Format-specific anchors and hosts (`xdr:` SpreadsheetML Drawing, `wp:` WordprocessingML Drawing, `p:` PresentationML shapes) and format-specific theme index mapping remain in each format package.

## Usage (Format Packages)

```ts
import { openPackage } from '@ooxml-inspector/opc';
import { drawingTextBodyToPlainText, parseChartPart, parseThemePart } from '@ooxml-inspector/drawingml';

const pkg = openPackage(bytes);
const themePart = pkg.part('/xl/theme/theme1.xml');
if (themePart) {
    const theme = parseThemePart(themePart);
    console.log(theme.name, theme.themeElements.clrScheme.name);
}

const chartPart = pkg.part('/xl/charts/chart1.xml');
if (chartPart) {
    const chart = parseChartPart(chartPart);
    const tx = chart.chart.title?.tx;
    if (tx?.type === 'rich') {
        console.log(drawingTextBodyToPlainText(tx.rich));
    }
}
```

## Error Handling

- `DrawingMlError` (with `code: 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART'` and optional `path`): Thrown on DrawingML structure/schema validation errors, missing required elements/attributes, sequence or mutually exclusive choice violations, or out-of-range values. (`parseThemePart` and `parseThemeOverridePart` also wrap malformed XML `XmlError` into `DrawingMlError('INVALID_THEME', ..., { cause })`.)
- `XmlError` (from `@ooxml-inspector/xml`): Propagated directly when `parseDiagramDataPart`, `parseDiagramDrawingPart`, `parseDiagramLayoutPart`, `parseDiagramColorsPart`, `parseDiagramQuickStylePart`, `parseChartDrawingPart`, `parseChartPart`, `parseChartExPart`, `parseChartStylePart`, `parseChartColorStylePart` or shared `a:` readers encounter syntactically malformed XML or invalid UTF-8.

## License

MIT
