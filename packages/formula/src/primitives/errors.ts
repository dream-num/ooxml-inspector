/**
 * 0-based 半开 UTF-16 字符区间 `[start, end)`。
 * @public
 */
export interface TextRange {
    readonly start: number;
    readonly end: number;
}

/**
 * 公式词法与语法错误码。
 * @public
 */
export type FormulaErrorCode =
    | 'EMPTY_FORMULA'
    | 'UNEXPECTED_CHAR'
    | 'UNTERMINATED_STRING'
    | 'UNTERMINATED_SHEET_PREFIX'
    | 'UNTERMINATED_STRUCTURED_REF'
    | 'INVALID_SHEET_PREFIX'
    | 'INVALID_STRUCTURED_REF'
    | 'INVALID_REFERENCE'
    | 'INVALID_ARRAY_LITERAL'
    | 'UNEXPECTED_TOKEN'
    | 'MAX_DEPTH_EXCEEDED';

/**
 * 公式解析失败时抛出的类型化错误。
 * @public
 */
export class FormulaError extends Error {
    readonly code: FormulaErrorCode;
    readonly range: TextRange;

    constructor(code: FormulaErrorCode, message: string, range: TextRange) {
        super(message);
        this.name = 'FormulaError';
        this.code = code;
        this.range = range;
    }
}
