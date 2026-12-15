import { unzipSync } from 'fflate';
import type { FlateError, UnzipFileInfo } from 'fflate';

import { OpcError } from './errors.js';
import { isDirectoryEntryName, normalizeZipEntryPath, toLookupKey } from './path.js';

/** 默认解压字节上限（200 MiB）。 */
export const DEFAULT_MAX_UNCOMPRESSED_BYTES = 200 * 1024 * 1024;

const ZIP_METHOD_STORED = 0;
const ZIP_METHOD_DEFLATE = 8;
const MIN_ZIP_BYTES = 22;

export interface ReadZipOptions {
    /** 单条目与累计解压字节上限，默认 200 MiB。 */
    readonly maxUncompressedBytes?: number;
}

/**
 * ZIP 归档中单个已读取的文件条目。
 * @public
 */
export interface ZipEntry {
    readonly rawName: string;
    readonly normalizedPath: string;
    readonly compressedSize: number;
    readonly uncompressedSize: number;
    readonly compressionMethod: number;
    bytes(): Uint8Array;
}

interface PendingEntryMeta {
    readonly rawName: string;
    readonly normalizedPath: string;
    readonly compressedSize: number;
    readonly compressionMethod: number;
}

/**
 * 同步读取并解压 ZIP 字节流到内存，返回按归档顺序排列的文件条目列表（自动跳过目录占位项）。
 */
export function readZipEntries(bytes: Uint8Array, options?: ReadZipOptions): ZipEntry[] {
    const maxUncompressedBytes = options?.maxUncompressedBytes ?? DEFAULT_MAX_UNCOMPRESSED_BYTES;
    assertZipHeader(bytes);

    const seenKeys = new Set<string>();
    const pending: PendingEntryMeta[] = [];
    let declaredTotalBytes = 0;

    let unzipped: Record<string, Uint8Array>;
    try {
        unzipped = unzipSync(bytes, {
            filter(file: UnzipFileInfo): boolean {
                if (isDirectoryEntryName(file.name)) {
                    return false;
                }

                const normalizedPath = normalizeZipEntryPath(file.name);
                const lookupKey = toLookupKey(normalizedPath);
                if (seenKeys.has(lookupKey)) {
                    throw new OpcError(
                        'DUPLICATE_ZIP_ENTRY',
                        `Duplicate ZIP entry path: ${normalizedPath}`,
                        { path: normalizedPath },
                    );
                }
                seenKeys.add(lookupKey);

                if (
                    file.compression !== ZIP_METHOD_STORED &&
                    file.compression !== ZIP_METHOD_DEFLATE
                ) {
                    throw new OpcError(
                        'UNSUPPORTED_COMPRESSION',
                        `Unsupported ZIP compression method ${file.compression} for ${normalizedPath}`,
                        { path: normalizedPath },
                    );
                }

                declaredTotalBytes += file.originalSize;
                if (
                    file.originalSize > maxUncompressedBytes ||
                    declaredTotalBytes > maxUncompressedBytes
                ) {
                    throw new OpcError(
                        'SIZE_LIMIT_EXCEEDED',
                        `ZIP uncompressed size exceeds limit of ${maxUncompressedBytes} bytes`,
                        { path: normalizedPath },
                    );
                }

                pending.push({
                    rawName: file.name,
                    normalizedPath,
                    compressedSize: file.size,
                    compressionMethod: file.compression,
                });
                return true;
            },
        });
    } catch (err) {
        if (err instanceof OpcError) {
            throw err;
        }
        throw mapFflateError(err);
    }

    let actualTotalBytes = 0;
    const entries: ZipEntry[] = [];

    for (const meta of pending) {
        const data = unzipped[meta.rawName];
        if (data === undefined) {
            throw new OpcError(
                'CORRUPT_ZIP',
                `Missing decompressed payload for ZIP entry: ${meta.normalizedPath}`,
                { path: meta.normalizedPath },
            );
        }

        actualTotalBytes += data.byteLength;
        if (data.byteLength > maxUncompressedBytes || actualTotalBytes > maxUncompressedBytes) {
            throw new OpcError(
                'SIZE_LIMIT_EXCEEDED',
                `ZIP decompressed bytes exceed limit of ${maxUncompressedBytes} bytes`,
                { path: meta.normalizedPath },
            );
        }

        entries.push({
            rawName: meta.rawName,
            normalizedPath: meta.normalizedPath,
            compressedSize: meta.compressedSize,
            uncompressedSize: data.byteLength,
            compressionMethod: meta.compressionMethod,
            bytes: () => data,
        });
    }

    return entries;
}

function assertZipHeader(bytes: Uint8Array): void {
    // 任意合法 ZIP（含空归档）均以 "PK" (0x50 0x4B) 开头且长度不少于 22 字节 EOCD。
    if (bytes.byteLength < MIN_ZIP_BYTES || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
        throw new OpcError('NOT_A_ZIP', 'Input is not a valid ZIP archive');
    }
}

function mapFflateError(err: unknown): OpcError {
    const flateErr = err as Partial<FlateError> | undefined;
    if (flateErr?.code === 14) {
        return new OpcError(
            'UNSUPPORTED_COMPRESSION',
            flateErr.message ?? 'Unsupported compression',
            {
                cause: err,
            },
        );
    }
    const message = err instanceof Error ? err.message : String(err);
    return new OpcError('CORRUPT_ZIP', `Failed to read ZIP archive: ${message}`, { cause: err });
}
