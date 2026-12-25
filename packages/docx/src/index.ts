export { DrawingMlError } from '@ooxml-inspector/drawingml';
export type {
    ColorMapping,
    ColorScheme,
    ColorSchemeIndex,
    CustomColor,
    DrawingColor,
    ExtraColorScheme,
    FontCollection,
    PartDiagnostic,
    PartDiagnosticCode,
    SupplementalFont,
    ThemeDefaultShapeDefinition,
    ThemeEffectStyle,
    ThemeElements,
    ThemeExtension,
    ThemeFamilyExtension,
    ThemeFont,
    ThemeFontScheme,
    ThemeFormatScheme,
    ThemeObjectDefaults,
    ThemePart,
} from '@ooxml-inspector/drawingml';
export { DocxError } from './errors.js';
export type { DocxErrorCode, DocxErrorOptions } from './errors.js';
export type { XmlPartModel } from './common/namespace.js';
export { FDocument, openDocument } from './facade/document/index.js';
export type { DocumentParts, OpenDocumentOptions } from './facade/document/index.js';
export type {
    DocumentBody,
    DocumentBackground,
    DocumentConformance,
    DocumentPart,
} from './parts/document/model.js';
export type { ThemeColor } from './parts/shared/color.js';
export type { Paragraph, ParagraphContent } from './parts/shared/paragraph.js';
export type { ParagraphProperties } from './parts/shared/paragraph-props.js';
export type { Run, RunContent } from './parts/shared/run.js';
export type { RunProperties } from './parts/shared/run-props.js';
export type { BodyBlock, ParagraphBlock, TableBlock } from './parts/shared/block.js';
export type { SectionProperties } from './parts/shared/section-props.js';
export type {
    Table,
    TableRow,
    TableCell,
    TableGrid,
    TableGridColumn,
} from './parts/shared/table.js';
export type {
    TableProperties,
    TableRowProperties,
    TableCellProperties,
} from './parts/shared/table-props.js';
export type {
    StylesPart,
    DocumentDefaults,
    LatentStyles,
    StyleDefinition,
    TableStyleProperties,
} from './parts/styles/model.js';
export type {
    NumberingPart,
    AbstractNum,
    NumberingLevel,
    NumberingInstance,
    LevelOverride,
} from './parts/numbering/model.js';
export type { FooterPart, HeaderPart } from './parts/header-footer/model.js';
export type { CompatSetting, DocumentProtection, SettingsPart } from './parts/settings/model.js';
