import { XmlDocument, XmlError } from '@ooxml-inspector/xml';
import type { XmlNode } from '@ooxml-inspector/xml';

import { OpcError } from './errors.js';
import { resolveRelationshipTarget } from './path.js';

const PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

/**
 * OPC 关系目标模式。
 * @public
 */
export type RelationshipTargetMode = 'Internal' | 'External';

/**
 * 声明在 `.rels` 文件中的单条 OPC 关系边。
 * @public
 */
export interface Relationship {
    /** 在所属 `.rels` 文件内唯一的关系标识符（如 `rId1`）。 */
    readonly id: string;
    /** 关系类型 URI（原样保留 XML 中的完整 URI）。 */
    readonly type: string;
    /** `.rels` 中的原始 `Target` 属性值。 */
    readonly target: string;
    /** 目标模式：内部资源（`'Internal'`）或外部链接（`'External'`）。 */
    readonly targetMode: RelationshipTargetMode;
    /** 仅 `targetMode === 'Internal'` 时有效：解析后的规范化 OPC 路径。 */
    readonly resolvedTarget: string | undefined;
    /** 对应的底层 `<Relationship>` `XmlNode`。 */
    readonly rawXml: XmlNode;
}

/**
 * 解析 `.rels` 关系文件字节流。
 * - `sourcePartPath` 为 `null` 表示包级根关系（`/_rels/.rels`）；
 * - 否则为所属业务 Part 的规范化路径（如 `'/xl/worksheets/sheet1.xml'`）。
 */
export function parseRelationships(
    bytes: Uint8Array,
    sourcePartPath: string | null,
    relsPath: string,
): Relationship[] {
    let doc: XmlDocument;
    try {
        doc = XmlDocument.parseBytes(bytes);
    } catch (err) {
        if (err instanceof XmlError) {
            throw new OpcError('INVALID_RELS', `Invalid relationships XML: ${err.message}`, {
                path: relsPath,
                cause: err,
            });
        }
        throw err;
    }

    if (doc.root.name !== 'Relationships' || doc.root.namespace !== PACKAGE_REL_NS) {
        throw new OpcError(
            'INVALID_RELS',
            `Expected root element <Relationships xmlns="${PACKAGE_REL_NS}">`,
            { path: relsPath },
        );
    }

    const seenIds = new Set<string>();
    const relationships: Relationship[] = [];

    for (const child of doc.root.children()) {
        if (child.name !== 'Relationship' || child.namespace !== PACKAGE_REL_NS) {
            throw new OpcError('INVALID_RELS', `Unexpected element <${child.name}> in .rels`, {
                path: relsPath,
            });
        }

        const id = child.attr('Id');
        const type = child.attr('Type');
        const target = child.attr('Target');
        if (!id || !type || !target) {
            throw new OpcError(
                'INVALID_RELS',
                '<Relationship> requires non-empty Id, Type, and Target attributes',
                { path: relsPath },
            );
        }

        if (seenIds.has(id)) {
            throw new OpcError(
                'DUPLICATE_RELATIONSHIP_ID',
                `Duplicate Relationship Id ${JSON.stringify(id)} in ${relsPath}`,
                { path: relsPath },
            );
        }
        seenIds.add(id);

        const rawTargetMode = child.attr('TargetMode');
        let targetMode: RelationshipTargetMode;
        if (rawTargetMode === undefined || rawTargetMode === 'Internal') {
            targetMode = 'Internal';
        } else if (rawTargetMode === 'External') {
            targetMode = 'External';
        } else {
            throw new OpcError(
                'INVALID_RELS',
                `Invalid TargetMode ${JSON.stringify(rawTargetMode)} for Relationship ${id}`,
                { path: relsPath },
            );
        }

        let resolvedTarget: string | undefined;
        if (targetMode === 'Internal') {
            resolvedTarget = resolveRelationshipTarget(sourcePartPath, target);
            if (resolvedTarget === undefined) {
                throw new OpcError(
                    'INVALID_RELS',
                    `Invalid internal Target ${JSON.stringify(target)} for Relationship ${id}`,
                    { path: relsPath },
                );
            }
        }

        relationships.push({
            id,
            type,
            target,
            targetMode,
            resolvedTarget,
            rawXml: child,
        });
    }

    return relationships;
}
