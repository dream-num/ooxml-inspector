/**
 * WordprocessingML 解析错误码。
 * @public
 */
export type DocxErrorCode =
    | 'MISSING_DOCUMENT'
    | 'INVALID_DOCUMENT'
    | 'INVALID_FONT_TABLE'
    | 'INVALID_CUSTOM_XML'
    | 'INVALID_APP_PROPERTIES'
    | 'INVALID_CUSTOM_PROPERTIES'
    | 'INVALID_STYLES'
    | 'INVALID_NUMBERING'
    | 'INVALID_SETTINGS'
    | 'INVALID_FOOTNOTES'
    | 'INVALID_ENDNOTES'
    | 'INVALID_COMMENTS'
    | 'INVALID_COMMENTS_EXTENDED'
    | 'INVALID_COMMENTS_IDS'
    | 'INVALID_COMMENTS_EXTENSIBLE'
    | 'INVALID_PEOPLE'
    | 'INVALID_HEADER'
    | 'INVALID_FOOTER'
    | 'INVALID_IMAGE';

/**
 * {@link DocxError} 构造选项。
 * @public
 */
export interface DocxErrorOptions {
    readonly path?: string;
    readonly cause?: unknown;
}

/**
 * WordprocessingML 领域解析失败时抛出的类型化错误。
 * @public
 */
export class DocxError extends Error {
    readonly code: DocxErrorCode;
    readonly path: string | undefined;

    constructor(code: DocxErrorCode, message: string, options?: DocxErrorOptions) {
        super(message, options?.cause !== undefined ? { cause: options.cause } : undefined);
        this.name = 'DocxError';
        this.code = code;
        this.path = options?.path;
    }
}
