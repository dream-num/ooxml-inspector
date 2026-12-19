/**
 * SpreadsheetML（`.xlsx` / `.xlsm` / `.xltx`）只读检查命名空间。
 * @public
 */
export * as xlsx from '@ooxml-inspector/xlsx';
export { openWorkbook } from '@ooxml-inspector/xlsx';
export type { OpenWorkbookOptions } from '@ooxml-inspector/xlsx';

/**
 * PresentationML（`.pptx` / `.pptm` / `.potx`）只读检查命名空间。
 * @public
 */
export * as pptx from '@ooxml-inspector/pptx';
export { openPresentation } from '@ooxml-inspector/pptx';
export type {
    OpenPresentationOptions,
    PartDiagnostic,
    PartDiagnosticCode,
} from '@ooxml-inspector/pptx';
