/**
 * SpreadsheetML 解析错误码。
 * @public
 */
export type XlsxErrorCode =
    | 'MISSING_WORKBOOK'
    | 'INVALID_WORKBOOK'
    | 'MISSING_SHEET_PART'
    | 'INVALID_SHARED_STRINGS'
    | 'INVALID_SHARED_STRING_INDEX'
    | 'INVALID_NAMED_SHEET_VIEWS'
    | 'INVALID_WORKSHEET'
    | 'INVALID_CELL_REF'
    | 'INVALID_CELL_VALUE'
    | 'INVALID_FORMULA'
    | 'INVALID_STYLES'
    | 'INVALID_FORM_CONTROL_PROPERTIES'
    | 'INVALID_TIMELINES'
    | 'INVALID_TIMELINE_CACHE'
    | 'INVALID_SLICERS'
    | 'INVALID_SLICER_CACHE'
    | 'INVALID_TABLE'
    | 'INVALID_PIVOT_TABLE'
    | 'INVALID_QUERY_TABLE'
    | 'INVALID_COMMENTS'
    | 'INVALID_METADATA'
    | 'INVALID_RICH_VALUE'
    | 'INVALID_RICH_VALUE_DATA'
    | 'INVALID_RICH_VALUE_STRUCTURE'
    | 'INVALID_RICH_VALUE_TYPES'
    | 'INVALID_RICH_VALUE_RELS'
    | 'INVALID_CALC_CHAIN'
    | 'INVALID_VOLATILE_DEPENDENCIES'
    | 'INVALID_CONNECTIONS'
    | 'INVALID_XML_MAPS'
    | 'INVALID_SINGLE_XML_CELLS'
    | 'INVALID_FEATURE_PROPERTY_BAGS'
    | 'INVALID_EXTENDED_PROPERTIES'
    | 'INVALID_CUSTOM_PROPERTIES'
    | 'INVALID_EXTERNAL_LINK'
    | 'INVALID_PIVOT_CACHE_DEFINITION'
    | 'INVALID_PIVOT_CACHE_RECORDS'
    | 'INVALID_CHARTSHEET'
    | 'INVALID_THREADED_COMMENTS'
    | 'INVALID_PERSONS'
    | 'INVALID_VML_DRAWING'
    | 'INVALID_DRAWING';

/**
 * {@link XlsxError} 构造选项。
 * @public
 */
export interface XlsxErrorOptions {
    readonly path?: string;
    readonly cellRef?: string;
    readonly cause?: unknown;
}

/**
 * SpreadsheetML 领域解析失败时抛出的类型化错误。
 * @public
 */
export class XlsxError extends Error {
    readonly code: XlsxErrorCode;
    readonly path: string | undefined;
    readonly cellRef: string | undefined;

    constructor(code: XlsxErrorCode, message: string, options?: XlsxErrorOptions) {
        super(message, options?.cause !== undefined ? { cause: options.cause } : undefined);
        this.name = 'XlsxError';
        this.code = code;
        this.path = options?.path;
        this.cellRef = options?.cellRef;
    }
}
