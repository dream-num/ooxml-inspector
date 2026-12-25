/**
 * SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`）只读检查命名空间。
 * @public
 */
export * as xlsx from '@ooxml-inspector/xlsx';
export { DrawingMlError, XlsxError, openWorkbook } from '@ooxml-inspector/xlsx';
export type { OpenWorkbookOptions } from '@ooxml-inspector/xlsx';

/**
 * PresentationML（`.pptx` / `.pptm` / `.potx`）只读检查命名空间。
 * @public
 */
export * as pptx from '@ooxml-inspector/pptx';
export { PptxError, openPresentation } from '@ooxml-inspector/pptx';
export type {
    OpenPresentationOptions,
    PartDiagnostic,
    PartDiagnosticCode,
} from '@ooxml-inspector/pptx';

/**
 * WordprocessingML（`.docx`）只读检查命名空间。
 * @public
 */
export * as docx from '@ooxml-inspector/docx';
export { DocxError, openDocument } from '@ooxml-inspector/docx';
export type { OpenDocumentOptions } from '@ooxml-inspector/docx';

/**
 * ECMA-376 Part 2 OPC 容器只读检查命名空间。
 * @public
 */
export * as opc from '@ooxml-inspector/opc';
export { OpcError, openPackage } from '@ooxml-inspector/opc';
export type { OpenPackageOptions } from '@ooxml-inspector/opc';

/**
 * W3C XML 1.0 + Namespaces 流式游标与按需树只读检查命名空间。
 * @public
 */
export * as xml from '@ooxml-inspector/xml';
export { XmlError } from '@ooxml-inspector/xml';

/**
 * SpreadsheetML 公式词法、只读 AST 与无损引用偏移命名空间。
 * @public
 */
export * as formula from '@ooxml-inspector/formula';
export { FormulaError } from '@ooxml-inspector/formula';
