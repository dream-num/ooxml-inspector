export { DrawingMlError } from '@ooxml-inspector/drawingml';
export type { PartDiagnostic, PartDiagnosticCode } from '@ooxml-inspector/drawingml';
export { DocxError } from './errors.js';
export type { DocxErrorCode, DocxErrorOptions } from './errors.js';
export type { XmlPartModel } from './common/namespace.js';
export { FDocument, openDocument } from './facade/document/index.js';
export type { DocumentParts, OpenDocumentOptions } from './facade/document/index.js';
export type {
    BodyBlock,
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
