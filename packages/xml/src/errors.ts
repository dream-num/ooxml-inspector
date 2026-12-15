/**
 * XML 文档内 1-based 的行列位置。
 * @public
 */
export interface TextPos {
    readonly line: number;
    readonly col: number;
}

/**
 * XML 源字符串中的字符区间 `[start, end)`。
 * @public
 */
export interface CharRange {
    readonly start: number;
    readonly end: number;
}

/**
 * XML 解析错误码。
 * @public
 */
export type XmlErrorCode = 'INVALID_UTF8' | 'MALFORMED_XML' | 'EMPTY_DOCUMENT';

/**
 * XML 解析失败时抛出的类型化错误。
 * @public
 */
export class XmlError extends Error {
    readonly code: XmlErrorCode;
    readonly pos: TextPos | undefined;

    constructor(code: XmlErrorCode, message: string, pos?: TextPos) {
        super(message);
        this.name = 'XmlError';
        this.code = code;
        this.pos = pos;
    }
}
