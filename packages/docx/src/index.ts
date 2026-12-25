export { DrawingMlError } from '@ooxml-inspector/drawingml';
export type { PartDiagnostic, PartDiagnosticCode } from '@ooxml-inspector/drawingml';
export { DocxError } from './errors.js';
export type { DocxErrorCode, DocxErrorOptions } from './errors.js';
export type { XmlPartModel } from './common/namespace.js';
export { FDocument, openDocument } from './facade/document/index.js';
export type { DocumentParts, OpenDocumentOptions } from './facade/document/index.js';
export type {
    DocumentBackground,
    DocumentConformance,
    DocumentPart,
    ThemeColor,
} from './parts/document/model.js';
