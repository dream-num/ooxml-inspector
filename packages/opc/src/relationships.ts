import { XmlDocument, XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { OpcError } from './errors.js';

const PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/**
 * OPC 关系目标模式（ECMA-376 Part 2 §9.3.2.2 `ST_TargetMode`）。
 * @public
 */
export type RelationshipTargetMode = 'Internal' | 'External';

/**
 * 声明在 `.rels` 文件中的单条 `<Relationship>` 忠实属性模型（ECMA-376 Part 2 §9.3）。
 * @public
 */
export interface Relationship {
    /** 在所属 `.rels` 文件内唯一的关系标识符（XML 属性 `Id`）。 */
    readonly id: string;
    /** 关系类型 URI（XML 属性 `Type`，原样保留完整 URI）。 */
    readonly type: string;
    /** 关系目标（XML 属性 `Target`，原样保留原始字符串）。 */
    readonly target: string;
    /** 目标模式（XML 属性 `TargetMode`，省略时为 `undefined`）。 */
    readonly targetMode: RelationshipTargetMode | undefined;
}

/**
 * 单份 `.rels` Relationships Part 的忠实模型（ECMA-376 Part 2 §9.3）。
 * @public
 */
export interface Relationships {
    /** 该 `.rels` 文件的规范化 OPC 路径（如 `'/_rels/.rels'`）。 */
    readonly path: string;
    /** 按 XML 文档顺序排列的全部 `<Relationship>` 声明。 */
    readonly relationships: readonly Relationship[];
    /** 按关系 ID 查找单条 `<Relationship>`。 */
    relationship(id: string): Relationship | undefined;
    /** 首次调用时按需解析并缓存该 `.rels` 文件的底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument;
}

/**
 * 忠实解析单份 `.rels` 关系文件字节流为 `Relationships` 对象。
 */
export function parseRelationships(bytes: Uint8Array, relsPath: string): Relationships {
    const byId = new Map<string, Relationship>();
    const relationships: Relationship[] = [];

    try {
        readXmlBytes(bytes, (r) => {
            const root = r.readRoot();
            if (root.name !== 'Relationships' || root.namespace !== PACKAGE_REL_NS) {
                throw new OpcError(
                    'INVALID_RELS',
                    `Expected root element <Relationships xmlns="${PACKAGE_REL_NS}">`,
                    { path: relsPath },
                );
            }

            r.readChildren((child) => {
                if (child.name !== 'Relationship' || child.namespace !== PACKAGE_REL_NS) {
                    throw new OpcError(
                        'INVALID_RELS',
                        `Unexpected element <${child.name}> in .rels`,
                        { path: relsPath },
                    );
                }

                const rel = readRelationship(r, child, relsPath);
                if (byId.has(rel.id)) {
                    throw new OpcError(
                        'DUPLICATE_RELATIONSHIP_ID',
                        `Duplicate Relationship Id ${JSON.stringify(rel.id)} in ${relsPath}`,
                        { path: relsPath },
                    );
                }
                byId.set(rel.id, rel);
                relationships.push(rel);
            });
        });
    } catch (err) {
        if (err instanceof XmlError) {
            throw new OpcError('INVALID_RELS', `Invalid relationships XML: ${err.message}`, {
                path: relsPath,
                cause: err,
            });
        }
        throw err;
    }

    const snapshot = bytes.slice();
    let cachedXmlDocument: XmlDocument | undefined;

    return {
        path: relsPath,
        relationships,
        relationship(id: string): Relationship | undefined {
            return byId.get(id);
        },
        xmlDocument(): XmlDocument {
            if (cachedXmlDocument === undefined) {
                cachedXmlDocument = XmlDocument.parseBytes(snapshot);
            }
            return cachedXmlDocument;
        },
    };
}

function readRelationship(r: XmlReader, tag: XmlStartTag, relsPath: string): Relationship {
    const id = tag.attr('Id');
    const type = tag.attr('Type');
    const target = tag.attr('Target');
    if (!id || !type || !target) {
        throw new OpcError(
            'INVALID_RELS',
            '<Relationship> requires non-empty Id, Type, and Target attributes',
            { path: relsPath },
        );
    }

    const rawTargetMode = tag.attr('TargetMode');
    let targetMode: RelationshipTargetMode | undefined;
    if (rawTargetMode === undefined) {
        targetMode = undefined;
    } else if (rawTargetMode === 'Internal' || rawTargetMode === 'External') {
        targetMode = rawTargetMode;
    } else {
        throw new OpcError(
            'INVALID_RELS',
            `Invalid TargetMode ${JSON.stringify(rawTargetMode)} for Relationship ${id}`,
            { path: relsPath },
        );
    }

    r.readChildren((nested) => {
        throw new OpcError(
            'INVALID_RELS',
            `Unexpected nested element <${nested.name}> inside <Relationship>`,
            { path: relsPath },
        );
    });

    return {
        id,
        type,
        target,
        targetMode,
    };
}
