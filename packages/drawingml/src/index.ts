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
