import { XmlDocument, XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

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
 * `[Content_Types].xml` 中的单条 `<Default>` 声明（ECMA-376 Part 2 §10.1.2.2.2）。
 * @public
 */
export interface ContentTypeDefault {
    /** XML 原始 `Extension` 属性值（保留原始大小写）。 */
    readonly extension: string;
    /** XML 原始 `ContentType` 属性值。 */
    readonly contentType: string;
}

/**
 * `[Content_Types].xml` 中的单条 `<Override>` 声明（ECMA-376 Part 2 §10.1.2.2.3）。
 * @public
 */
export interface ContentTypeOverride {
    /** XML 原始 `PartName` 属性值（保留原始字符串）。 */
    readonly partName: string;
    /** XML 原始 `ContentType` 属性值。 */
    readonly contentType: string;
}

/**
 * 解析后的 `[Content_Types].xml` 类型清单。
 * @public
 */
export interface ContentTypes {
    /** `[Content_Types].xml` 的规范化路径。 */
    readonly path: string;
    /** 按 XML 文档顺序排列的全部 `<Default>` 声明（保留原始大小写）。 */
    readonly defaults: readonly ContentTypeDefault[];
    /** 按 XML 文档顺序排列的全部 `<Override>` 声明（保留原始 `PartName`）。 */
    readonly overrides: readonly ContentTypeOverride[];
    /** 按 OPC 规则推导目标路径的 MIME 类型：`<Override>` 优先于 `<Default>`（ASCII 大小写不敏感）。 */
    resolve(partPath: string): string | undefined;
    /** 首次调用时按需解析并缓存 `[Content_Types].xml` 的底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument;
}

/**
 * 解析 `[Content_Types].xml` 字节流。
 */
export function parseContentTypes(
    bytes: Uint8Array,
    entryPath: string = CONTENT_TYPES_PATH,
): ContentTypes {
    const defaults: ContentTypeDefault[] = [];
    const overrides: ContentTypeOverride[] = [];
    const defaultsByExt = new Map<string, string>();
    const overridesByKey = new Map<string, string>();

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (root.name !== 'Types' || root.namespace !== CONTENT_TYPES_NS) {
                throw new OpcError(
                    'INVALID_CONTENT_TYPES',
                    `Expected root element <Types xmlns="${CONTENT_TYPES_NS}">`,
                    { path: entryPath },
                );
            }

            r.readChildren((child) => {
                if (child.namespace !== CONTENT_TYPES_NS) {
                    throw new OpcError(
                        'INVALID_CONTENT_TYPES',
                        `Unexpected element <${child.name}> in [Content_Types].xml`,
                        { path: entryPath },
                    );
                }

                if (child.name === 'Default') {
                    const entry = readDefault(r, child, entryPath);
                    const extKey = toAsciiLower(entry.extension);
                    if (defaultsByExt.has(extKey)) {
                        throw new OpcError(
                            'INVALID_CONTENT_TYPES',
                            `Duplicate <Default> Extension: ${entry.extension}`,
                            { path: entryPath },
                        );
                    }
                    defaultsByExt.set(extKey, entry.contentType);
                    defaults.push(entry);
                } else if (child.name === 'Override') {
                    const { entry, lookupKey, normalizedPath } = readOverride(r, child, entryPath);
                    if (overridesByKey.has(lookupKey)) {
                        throw new OpcError(
                            'INVALID_CONTENT_TYPES',
                            `Duplicate <Override> PartName: ${normalizedPath}`,
                            { path: entryPath },
                        );
                    }
                    overridesByKey.set(lookupKey, entry.contentType);
                    overrides.push(entry);
                } else {
                    throw new OpcError(
                        'INVALID_CONTENT_TYPES',
                        `Unexpected element <${child.name}> in [Content_Types].xml`,
                        { path: entryPath },
                    );
                }
            });
        });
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

    const snapshot = bytes.slice();
    let cachedXmlDocument: XmlDocument | undefined;

    return {
        path: entryPath,
        defaults,
        overrides,
        xmlDocument(): XmlDocument {
            if (cachedXmlDocument === undefined) {
                cachedXmlDocument = XmlDocument.parseBytes(snapshot);
            }
            return cachedXmlDocument;
        },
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
            return ext !== undefined ? defaultsByExt.get(ext) : undefined;
        },
    };
}

function readDefault(r: XmlReader, tag: XmlStartTag, entryPath: string): ContentTypeDefault {
    const extension = tag.attr('Extension');
    const contentType = tag.attr('ContentType');
    if (!extension || !contentType) {
        throw new OpcError(
            'INVALID_CONTENT_TYPES',
            '<Default> requires non-empty Extension and ContentType attributes',
            { path: entryPath },
        );
    }
    r.readChildren((nested) => {
        throw new OpcError(
            'INVALID_CONTENT_TYPES',
            `Unexpected nested element <${nested.name}> inside <Default>`,
            { path: entryPath },
        );
    });
    return { extension, contentType };
}

function readOverride(
    r: XmlReader,
    tag: XmlStartTag,
    entryPath: string,
): {
    readonly entry: ContentTypeOverride;
    readonly normalizedPath: string;
    readonly lookupKey: string;
} {
    const partName = tag.attr('PartName');
    const contentType = tag.attr('ContentType');
    if (!partName || !contentType) {
        throw new OpcError(
            'INVALID_CONTENT_TYPES',
            '<Override> requires non-empty PartName and ContentType attributes',
            { path: entryPath },
        );
    }
    const normalizedPath = normalizeOpcPath(partName);
    if (normalizedPath === undefined) {
        throw new OpcError(
            'INVALID_CONTENT_TYPES',
            `Invalid <Override> PartName: ${JSON.stringify(partName)}`,
            { path: entryPath },
        );
    }
    r.readChildren((nested) => {
        throw new OpcError(
            'INVALID_CONTENT_TYPES',
            `Unexpected nested element <${nested.name}> inside <Override>`,
            { path: entryPath },
        );
    });
    return {
        entry: { partName, contentType },
        normalizedPath,
        lookupKey: toLookupKey(normalizedPath),
    };
}
