/**
 * OPC 容器或元数据解析错误码。
 * @public
 */
export type OpcErrorCode =
    | 'NOT_A_ZIP'
    | 'CORRUPT_ZIP'
    | 'UNSUPPORTED_COMPRESSION'
    | 'SIZE_LIMIT_EXCEEDED'
    | 'INVALID_ZIP_PATH'
    | 'DUPLICATE_ZIP_ENTRY'
    | 'MISSING_CONTENT_TYPES'
    | 'INVALID_CONTENT_TYPES'
    | 'INVALID_RELS'
    | 'DUPLICATE_RELATIONSHIP_ID'
    | 'INVALID_CORE_PROPERTIES'
    | 'INVALID_UTF8';

/**
 * {@link OpcError} 构造选项。
 * @public
 */
export interface OpcErrorOptions {
    readonly path?: string;
    readonly cause?: unknown;
}

/**
 * OPC 容器或元数据解析失败时抛出的类型化错误。
 * @public
 */
export class OpcError extends Error {
    readonly code: OpcErrorCode;
    readonly path: string | undefined;

    constructor(code: OpcErrorCode, message: string, options?: OpcErrorOptions) {
        super(message, options?.cause !== undefined ? { cause: options.cause } : undefined);
        this.name = 'OpcError';
        this.code = code;
        this.path = options?.path;
    }
}
