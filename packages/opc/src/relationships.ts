import { XmlDocument, XmlError, readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import type { PartDiagnostic } from './diagnostics.js';
import { OpcError } from './errors.js';
import { resolveRelationshipTarget, sourcePartPathForRelsPath } from './path.js';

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
    /** 按 XML 文档顺序排列的完整关系，跳过 `Id` 或 `Target` 缺失或为空的声明。 */
    readonly relationships: readonly Relationship[];
    /** 跳过的声明按缺失或为空的属性逐项记录，原始声明可经 `xmlDocument()` 核对。 */
    readonly diagnostics: readonly PartDiagnostic[];
    /** 按关系 ID 查找单条 `<Relationship>`。 */
    relationship(id: string): Relationship | undefined;
    /** 首次调用时按需解析并缓存该 `.rels` 文件的底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument;
}

/**
 * 忠实解析单份 `.rels` 关系文件字节流为 `Relationships` 对象。
 */
export function parseRelationships(bytes: Uint8Array, relsPath: string): Relationships {
    const sourcePath = sourcePartPathForRelsPath(relsPath);
    // 缺少 Target 的声明仍占用其非空 Id，以便检测重复。
    const byId = new Map<string, Relationship | undefined>();
    const relationships: Relationship[] = [];
    const diagnostics: PartDiagnostic[] = [];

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

                const { id, type, target, targetMode } = readRelationship(
                    r,
                    child,
                    relsPath,
                    sourcePath,
                );
                if (id && byId.has(id)) {
                    throw new OpcError(
                        'DUPLICATE_RELATIONSHIP_ID',
                        `Duplicate Relationship Id ${JSON.stringify(id)} in ${relsPath}`,
                        { path: relsPath },
                    );
                }
                if (!id || !target) {
                    if (!id) diagnostics.push(missingAttribute(relsPath, 'Id', id));
                    if (!target) diagnostics.push(missingAttribute(relsPath, 'Target', target));
                    if (id) byId.set(id, undefined);
                    return;
                }
                const rel = { id, type, target, targetMode };
                byId.set(id, rel);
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
        diagnostics,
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

function missingAttribute(
    path: string,
    attribute: 'Id' | 'Target',
    value: string | undefined,
): PartDiagnostic {
    return {
        code: 'MISSING_REQUIRED_ATTRIBUTE',
        path,
        message: `Skipped <Relationship> with missing or empty ${attribute} attribute`,
        element: 'Relationship',
        attribute,
        ...(value !== undefined && { rawValue: value }),
    };
}

function readRelationship(
    r: XmlReader,
    tag: XmlStartTag,
    relsPath: string,
    sourcePath: string | null,
) {
    const id = tag.attr('Id');
    const type = tag.attr('Type');
    const target = tag.attr('Target');
    if (!type) {
        throw new OpcError('INVALID_RELS', '<Relationship> requires a non-empty Type attribute', {
            path: relsPath,
        });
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
            `Invalid TargetMode ${JSON.stringify(rawTargetMode)} for Relationship ${id || '(missing Id)'}`,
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

    // 即使缺少 Id，也必须校验已声明的内部目标不能越过包根。
    if (
        target &&
        targetMode !== 'External' &&
        resolveRelationshipTarget(sourcePath, target) === undefined
    ) {
        throw new OpcError(
            'INVALID_RELS',
            `Invalid internal Target ${JSON.stringify(target)} for Relationship ${id || '(missing Id)'}`,
            { path: relsPath },
        );
    }

    return {
        id,
        type,
        target,
        targetMode,
    };
}
