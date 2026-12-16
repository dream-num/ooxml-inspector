/**
 * DrawingML 解析错误码。
 * @public
 */
export type DrawingMlErrorCode = 'INVALID_THEME' | 'INVALID_DRAWING' | 'INVALID_CHART';

/**
 * {@link DrawingMlError} 构造选项。
 * @public
 */
export interface DrawingMlErrorOptions {
    readonly path?: string;
    readonly cause?: unknown;
}

/**
 * DrawingML 领域解析失败时抛出的类型化错误。
 * @public
 */
export class DrawingMlError extends Error {
    readonly code: DrawingMlErrorCode;
    readonly path: string | undefined;

    constructor(code: DrawingMlErrorCode, message: string, options?: DrawingMlErrorOptions) {
        super(message, options?.cause !== undefined ? { cause: options.cause } : undefined);
        this.name = 'DrawingMlError';
        this.code = code;
        this.path = options?.path;
    }
}
