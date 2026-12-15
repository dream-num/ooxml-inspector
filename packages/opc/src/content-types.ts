import { XmlDocument, XmlError } from '@ooxml-inspector/xml';

import { OpcError } from './errors.js';
import {
    CONTENT_TYPES_PATH,
    getPartExtension,
    normalizeOpcPath,
    toAsciiLower,
    toLookupKey,
} from './path.js';

const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

/**
 * 解析后的 `[Content_Types].xml` 类型清单。
 * @public
 */
export interface ContentTypes {
    /** 按 ASCII 小写扩展名（不含 `.`）索引的默认 MIME 类型映射。 */
    readonly defaults: ReadonlyMap<string, string>;
    /** 按规范化 OPC 路径索引的精确覆盖 MIME 类型映射。 */
    readonly overrides: ReadonlyMap<string, string>;
    /** 按 OPC 规则推导目标路径的 MIME 类型：`<Override>` 优先于 `<Default>`。 */
    resolve(partPath: string): string | undefined;
    /** 对应的底层 `XmlDocument`。 */
    readonly rawXml: XmlDocument;
}

/**
 * 解析 `[Content_Types].xml` 字节流。
 */
export function parseContentTypes(
    bytes: Uint8Array,
    entryPath: string = CONTENT_TYPES_PATH,
): ContentTypes {
    let doc: XmlDocument;
    try {
        doc = XmlDocument.parseBytes(bytes);
    } catch (err) {
        if (err instanceof XmlError) {
            throw new OpcError(
                'INVALID_CONTENT_TYPES',
                `Invalid [Content_Types].xml: ${err.message}`,
                { path: entryPath, cause: err },
            );
        }
        throw err;
    }

    if (doc.root.name !== 'Types' || doc.root.namespace !== CONTENT_TYPES_NS) {
        throw new OpcError(
            'INVALID_CONTENT_TYPES',
            `Expected root element <Types xmlns="${CONTENT_TYPES_NS}">`,
            { path: entryPath },
        );
    }

    const defaults = new Map<string, string>();
    const overrides = new Map<string, string>();
    const overridesByKey = new Map<string, string>();

    for (const child of doc.root.children()) {
        if (child.namespace !== CONTENT_TYPES_NS) {
            throw new OpcError(
                'INVALID_CONTENT_TYPES',
                `Unexpected element <${child.name}> in [Content_Types].xml`,
                { path: entryPath },
            );
        }

        if (child.name === 'Default') {
            const rawExt = child.attr('Extension');
            const contentType = child.attr('ContentType');
            if (!rawExt || !contentType) {
                throw new OpcError(
                    'INVALID_CONTENT_TYPES',
                    '<Default> requires non-empty Extension and ContentType attributes',
                    { path: entryPath },
                );
            }
            const extKey = toAsciiLower(rawExt);
            if (defaults.has(extKey)) {
                throw new OpcError(
                    'INVALID_CONTENT_TYPES',
                    `Duplicate <Default> Extension: ${rawExt}`,
                    { path: entryPath },
                );
            }
            defaults.set(extKey, contentType);
        } else if (child.name === 'Override') {
            const rawPartName = child.attr('PartName');
            const contentType = child.attr('ContentType');
            if (!rawPartName || !contentType) {
                throw new OpcError(
                    'INVALID_CONTENT_TYPES',
                    '<Override> requires non-empty PartName and ContentType attributes',
                    { path: entryPath },
                );
            }
            const normalizedPath = normalizeOpcPath(rawPartName);
            if (normalizedPath === undefined) {
                throw new OpcError(
                    'INVALID_CONTENT_TYPES',
                    `Invalid <Override> PartName: ${JSON.stringify(rawPartName)}`,
                    { path: entryPath },
                );
            }
            const key = toLookupKey(normalizedPath);
            if (overridesByKey.has(key)) {
                throw new OpcError(
                    'INVALID_CONTENT_TYPES',
                    `Duplicate <Override> PartName: ${normalizedPath}`,
                    { path: entryPath },
                );
            }
            overrides.set(normalizedPath, contentType);
            overridesByKey.set(key, contentType);
        } else {
            throw new OpcError(
                'INVALID_CONTENT_TYPES',
                `Unexpected element <${child.name}> in [Content_Types].xml`,
                { path: entryPath },
            );
        }
    }

    return {
        defaults,
        overrides,
        rawXml: doc,
        resolve(partPath: string): string | undefined {
            const normalized = normalizeOpcPath(partPath);
            if (normalized === undefined) {
                return undefined;
            }
            const override = overridesByKey.get(toLookupKey(normalized));
            if (override !== undefined) {
                return override;
            }
            const ext = getPartExtension(normalized);
            return ext !== undefined ? defaults.get(ext) : undefined;
        },
    };
}
