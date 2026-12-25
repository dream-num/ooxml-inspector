/**
 * PresentationML 解析错误码。
 * @public
 */
export type PptxErrorCode =
    | 'MISSING_PRESENTATION'
    | 'INVALID_PRESENTATION'
    | 'INVALID_EXTENDED_PROPERTIES'
    | 'INVALID_CUSTOM_PROPERTIES'
    | 'INVALID_PRESENTATION_PROPERTIES'
    | 'INVALID_COMMENT_AUTHORS'
    | 'INVALID_COMMENTS'
    | 'INVALID_TAGS'
    | 'INVALID_IMAGE'
    | 'INVALID_AUTHORS'
    | 'INVALID_MODERN_COMMENTS'
    | 'INVALID_VIEW_PROPERTIES'
    | 'MISSING_SLIDE_PART'
    | 'INVALID_SLIDE'
    | 'INVALID_SLIDE_LAYOUT'
    | 'INVALID_SLIDE_MASTER'
    | 'INVALID_NOTES_SLIDE'
    | 'INVALID_NOTES_MASTER'
    | 'INVALID_HANDOUT_MASTER';

/**
 * {@link PptxError} 构造选项。
 * @public
 */
export interface PptxErrorOptions {
    readonly path?: string;
    readonly cause?: unknown;
}

/**
 * PresentationML 领域解析失败时抛出的类型化错误。
 * @public
 */
export class PptxError extends Error {
    readonly code: PptxErrorCode;
    readonly path: string | undefined;

    constructor(code: PptxErrorCode, message: string, options?: PptxErrorOptions) {
        super(message, options?.cause !== undefined ? { cause: options.cause } : undefined);
        this.name = 'PptxError';
        this.code = code;
        this.path = options?.path;
    }
}
