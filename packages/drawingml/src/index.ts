export {
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
} from './common/namespace.js';
export type { DrawingMlPartModel } from './common/namespace.js';
export { DrawingMlError } from './errors.js';
export type { DrawingMlErrorCode, DrawingMlErrorOptions } from './errors.js';
export { isDrawingColorTag, readDrawingColor, readDrawingColorElement } from './main/color.js';
export type {
    DrawingColor,
    DrawingColorTransform,
    SchemeColorVal,
    SystemColorVal,
} from './main/color.js';
export {
    parseDrawingCoordinate,
    parsePositiveCoordinate,
    readDrawingGroupTransform2D,
    readDrawingPoint2D,
    readDrawingRelativeRect,
    readDrawingSize2D,
    readDrawingTransform2D,
} from './main/geometry.js';
export type {
    DrawingCoordinate,
    DrawingGroupTransform2D,
    DrawingPoint2D,
    DrawingRelativeRect,
    DrawingSize2D,
    DrawingTransform2D,
} from './main/geometry.js';
export {
    isDrawingFillTag,
    readDrawingBlipFill,
    readDrawingFill,
    readDrawingGroupShapeProperties,
    readDrawingLineProperties,
    readDrawingShapeProperties,
    readNonVisualDrawingProps,
} from './main/shape-props.js';
export type {
    DrawingBlip,
    DrawingBlipFill,
    DrawingFill,
    DrawingGradientStop,
    DrawingGroupShapeProperties,
    DrawingLineProperties,
    DrawingNonVisualProps,
    DrawingPresetGeometry,
    DrawingShapeProperties,
    DrawingStretchInfo,
} from './main/shape-props.js';
export { drawingTextBodyToPlainText, readDrawingTextBody } from './main/text-body.js';
export type {
    DrawingTextBody,
    DrawingTextBodyPr,
    DrawingTextParagraph,
    DrawingTextParagraphPr,
    DrawingTextRun,
    DrawingTextRunPr,
} from './main/text-body.js';
export { parseThemePart } from './main/theme.js';
export type {
    ColorMapping,
    ColorScheme,
    ColorSchemeIndex,
    CustomColor,
    ExtraColorScheme,
    FontCollection,
    SupplementalFont,
    ThemeElements,
    ThemeFont,
    ThemeFontScheme,
    ThemeFormatScheme,
    ThemePart,
} from './main/theme.js';
