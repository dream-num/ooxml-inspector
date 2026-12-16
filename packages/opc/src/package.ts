import { parseContentTypes } from './content-types.js';
import type { ContentTypes } from './content-types.js';
import { CORE_PROPERTIES_REL_TYPE, parseCoreProperties } from './core-properties.js';
import type { CoreProperties } from './core-properties.js';
import { OpcError } from './errors.js';
import {
    CONTENT_TYPES_PATH,
    PACKAGE_RELS_PATH,
    isContentTypesPath,
    isRelsPath,
    normalizeOpcPath,
    relsPathForPart,
    resolveRelationshipTarget,
    sourcePartPathForRelsPath,
    toLookupKey,
} from './path.js';
import { parseRelationships } from './relationships.js';
import type { Relationship, Relationships } from './relationships.js';
import { readZipEntries } from './zip.js';
import type { ZipEntry } from './zip.js';

const EMPTY_RELATIONSHIPS: readonly Relationship[] = [];

/**
 * 打开 OPC 包的可选配置。
 * @public
 */
export interface OpenPackageOptions {
    /** 单条目与累计解压字节上限，默认 200 MiB。 */
    readonly maxUncompressedBytes?: number;
}

/**
 * OPC 包内的单个业务资源节点（不含 `[Content_Types].xml` 与 `*.rels`）。
 * @public
 */
export class Part {
    private readonly pkg: Package;
    private readonly entry: ZipEntry;
    private readonly _relationshipsPart: Relationships | undefined;
    private cachedText: string | undefined;

    /** 规范化 OPC 路径（始终带前导 `/`），如 `"/xl/worksheets/sheet1.xml"`。 */
    readonly path: string;
    /** ZIP 归档中的原始条目名，如 `"xl/worksheets/sheet1.xml"`。 */
    readonly rawEntryName: string;
    /** 由 `[Content_Types].xml` 推导的 MIME 类型，未声明时为 `undefined`。 */
    readonly contentType: string | undefined;

    /** @internal */
    constructor(
        pkg: Package,
        entry: ZipEntry,
        contentType: string | undefined,
        relationshipsPart: Relationships | undefined,
    ) {
        this.pkg = pkg;
        this.entry = entry;
        this.path = entry.normalizedPath;
        this.rawEntryName = entry.rawName;
        this.contentType = contentType;
        this._relationshipsPart = relationshipsPart;
    }

    /** 返回该 Part 的原始字节。 */
    bytes(): Uint8Array {
        return this.entry.bytes();
    }

    /** 按严格 UTF-8 解码为字符串（自动剥离前导 UTF-8 BOM 并缓存）。 */
    text(): string {
        if (this.cachedText !== undefined) {
            return this.cachedText;
        }
        try {
            const decoded = new TextDecoder('utf-8', { fatal: true }).decode(this.entry.bytes());
            this.cachedText = decoded;
            return decoded;
        } catch (err) {
            const detail = err instanceof Error ? err.message : String(err);
            throw new OpcError('INVALID_UTF8', `Part ${this.path} is not valid UTF-8: ${detail}`, {
                path: this.path,
                cause: err,
            });
        }
    }

    /** 返回该 Part 对应的 `.rels` 模型（无 `.rels` 文件时为 `undefined`）。 */
    relationshipsPart(): Relationships | undefined {
        return this._relationshipsPart;
    }

    /** 返回该 Part 的全部出向关系（无 `.rels` 时为空数组）。 */
    relationships(): readonly Relationship[] {
        return this._relationshipsPart?.relationships ?? EMPTY_RELATIONSHIPS;
    }

    /** 按关系 ID 查找单条出向关系。 */
    relationship(id: string): Relationship | undefined {
        return this._relationshipsPart?.relationship(id);
    }

    /** 解析关系 `id` 指向的内部目标规范化 OPC 路径（外链或关系不存在时返回 `undefined`）。 */
    resolveRelTarget(id: string): string | undefined {
        const rel = this._relationshipsPart?.relationship(id);
        if (rel === undefined || rel.targetMode === 'External') {
            return undefined;
        }
        return resolveRelationshipTarget(this.path, rel.target);
    }

    /** 按关系 ID 解析内部目标 Part；若为外链或目标不存在则返回 `undefined`。 */
    resolveRel(id: string): Part | undefined {
        const targetPath = this.resolveRelTarget(id);
        return targetPath !== undefined ? this.pkg.part(targetPath) : undefined;
    }

    /** 按完整关系类型 URI 筛选内部关联 Part；省略 `type` 时返回全部可解析的内部关联 Part。 */
    relatedParts(type?: string): Part[] {
        return collectRelatedParts(this.pkg, this.path, this.relationships(), type);
    }
}

/**
 * 只读 ECMA-376 Part 2（OPC）容器，提供分层视图访问原始 ZIP 条目、业务 Part、类型清单与关系图。
 * @public
 */
export class Package {
    private readonly _entries: readonly ZipEntry[];
    private readonly entriesByKey: ReadonlyMap<string, ZipEntry>;
    private readonly _parts: readonly Part[];
    private readonly partsByKey: ReadonlyMap<string, Part>;
    private readonly _contentTypes: ContentTypes;
    private readonly _relationshipsParts: readonly Relationships[];
    private readonly relsPartsByKey: ReadonlyMap<string, Relationships>;
    private readonly _rootRelationshipsPart: Relationships | undefined;
    private corePropertiesLoaded = false;
    private cachedCoreProperties: CoreProperties | undefined;

    private constructor(
        entries: readonly ZipEntry[],
        entriesByKey: ReadonlyMap<string, ZipEntry>,
        contentTypes: ContentTypes,
        relationshipsParts: readonly Relationships[],
        relsPartsByKey: ReadonlyMap<string, Relationships>,
    ) {
        this._entries = entries;
        this.entriesByKey = entriesByKey;
        this._contentTypes = contentTypes;
        this._relationshipsParts = relationshipsParts;
        this.relsPartsByKey = relsPartsByKey;
        this._rootRelationshipsPart = relsPartsByKey.get(toLookupKey(PACKAGE_RELS_PATH));

        const parts: Part[] = [];
        const partsByKey = new Map<string, Part>();

        for (const entry of entries) {
            if (isContentTypesPath(entry.normalizedPath) || isRelsPath(entry.normalizedPath)) {
                continue;
            }

            const relsPath = relsPathForPart(entry.normalizedPath);
            const partRels = relsPartsByKey.get(toLookupKey(relsPath));
            const contentType = contentTypes.resolve(entry.normalizedPath);
            const part = new Part(this, entry, contentType, partRels);
            parts.push(part);
            partsByKey.set(toLookupKey(part.path), part);
        }

        this._parts = parts;
        this.partsByKey = partsByKey;
    }

    /** 同步读取并打开 OPC ZIP 字节流。 */
    static open(bytes: Uint8Array, options?: OpenPackageOptions): Package {
        const entries = readZipEntries(
            bytes,
            options?.maxUncompressedBytes !== undefined
                ? { maxUncompressedBytes: options.maxUncompressedBytes }
                : undefined,
        );

        const entriesByKey = new Map<string, ZipEntry>();
        for (const entry of entries) {
            entriesByKey.set(toLookupKey(entry.normalizedPath), entry);
        }

        const contentTypesEntry = entriesByKey.get(toLookupKey(CONTENT_TYPES_PATH));
        if (contentTypesEntry === undefined) {
            throw new OpcError(
                'MISSING_CONTENT_TYPES',
                `OPC package is missing ${CONTENT_TYPES_PATH}`,
                { path: CONTENT_TYPES_PATH },
            );
        }
        const contentTypes = parseContentTypes(
            contentTypesEntry.bytes(),
            contentTypesEntry.normalizedPath,
        );

        // 解析并校验归档内全部 *.rels（含包根、各业务 Part 与孤儿 .rels）
        const relationshipsParts: Relationships[] = [];
        const relsPartsByKey = new Map<string, Relationships>();

        for (const entry of entries) {
            if (!isRelsPath(entry.normalizedPath)) {
                continue;
            }
            const rels = parseRelationships(entry.bytes(), entry.normalizedPath);
            validateInternalRelationshipTargets(
                rels,
                sourcePartPathForRelsPath(entry.normalizedPath),
            );
            relationshipsParts.push(rels);
            relsPartsByKey.set(toLookupKey(entry.normalizedPath), rels);
        }

        return new Package(entries, entriesByKey, contentTypes, relationshipsParts, relsPartsByKey);
    }

    /** 返回 ZIP 中的全部原始条目（包含 `[Content_Types].xml` 与 `*.rels`）。 */
    entries(): readonly ZipEntry[] {
        return this._entries;
    }

    /** 按路径查找原始 ZIP 条目（带/不带前导 `/` 均可，ASCII 大小写不敏感）。 */
    entry(path: string): ZipEntry | undefined {
        const normalized = normalizeOpcPath(path);
        return normalized !== undefined
            ? this.entriesByKey.get(toLookupKey(normalized))
            : undefined;
    }

    /** 返回全部业务 Part（不含 `[Content_Types].xml` 与 `*.rels`）。 */
    parts(): readonly Part[] {
        return this._parts;
    }

    /** 按路径查找业务 Part（带/不带前导 `/` 均可，ASCII 大小写不敏感）。 */
    part(path: string): Part | undefined {
        const normalized = normalizeOpcPath(path);
        return normalized !== undefined ? this.partsByKey.get(toLookupKey(normalized)) : undefined;
    }

    /** 返回解析后的 `[Content_Types].xml` 类型清单。 */
    contentTypes(): ContentTypes {
        return this._contentTypes;
    }

    /** 按需流式解析并缓存包级核心属性 Part（`docProps/core.xml`；不含 `core-properties` 关系时返回 `undefined`）。 */
    coreProperties(): CoreProperties | undefined {
        if (this.corePropertiesLoaded) {
            return this.cachedCoreProperties;
        }
        const coreRels = this.relationships().filter(
            (rel) => rel.type === CORE_PROPERTIES_REL_TYPE,
        );
        const [coreRel] = coreRels;
        if (coreRel === undefined) {
            this.corePropertiesLoaded = true;
            return undefined;
        }
        if (coreRels.length > 1) {
            throw new OpcError(
                'INVALID_CORE_PROPERTIES',
                `Package contains multiple (${coreRels.length}) core-properties relationships`,
                { path: PACKAGE_RELS_PATH },
            );
        }
        if (coreRel.targetMode === 'External') {
            throw new OpcError(
                'INVALID_CORE_PROPERTIES',
                `Core properties relationship ${JSON.stringify(coreRel.id)} cannot be External`,
                { path: PACKAGE_RELS_PATH },
            );
        }
        const target = this.resolveRel(coreRel.id);
        if (target === undefined) {
            const targetPath = this.resolveRelTarget(coreRel.id);
            throw new OpcError(
                'INVALID_CORE_PROPERTIES',
                `Target part for core-properties relationship ${JSON.stringify(coreRel.id)} (${targetPath ?? coreRel.target}) is missing`,
                { path: targetPath ?? PACKAGE_RELS_PATH },
            );
        }
        const parsed = parseCoreProperties(target);
        this.cachedCoreProperties = parsed;
        this.corePropertiesLoaded = true;
        return parsed;
    }

    /** 返回归档内全部 `.rels` 文件的忠实模型（按归档顺序，含孤儿 `.rels`）。 */
    relationshipsParts(): readonly Relationships[] {
        return this._relationshipsParts;
    }

    /** 按路径查找指定 `.rels` 模型（省略参数时返回包级根关系 `/_rels/.rels`）。 */
    relationshipsPart(relsPath?: string): Relationships | undefined {
        if (relsPath === undefined) {
            return this._rootRelationshipsPart;
        }
        const normalized = normalizeOpcPath(relsPath);
        return normalized !== undefined
            ? this.relsPartsByKey.get(toLookupKey(normalized))
            : undefined;
    }

    /** 返回包级根关系列表（来自 `/_rels/.rels`，缺失时为空数组）。 */
    relationships(): readonly Relationship[] {
        return this._rootRelationshipsPart?.relationships ?? EMPTY_RELATIONSHIPS;
    }

    /** 按关系 ID 查找单条包级根关系。 */
    relationship(id: string): Relationship | undefined {
        return this._rootRelationshipsPart?.relationship(id);
    }

    /** 解析包级根关系 `id` 指向的内部目标规范化路径（外链或不存在时返回 `undefined`）。 */
    resolveRelTarget(id: string): string | undefined {
        const rel = this._rootRelationshipsPart?.relationship(id);
        if (rel === undefined || rel.targetMode === 'External') {
            return undefined;
        }
        return resolveRelationshipTarget(null, rel.target);
    }

    /** 按关系 ID 解析包级根关系指向的内部 Part；外链或目标不存在时返回 `undefined`。 */
    resolveRel(id: string): Part | undefined {
        const targetPath = this.resolveRelTarget(id);
        return targetPath !== undefined ? this.part(targetPath) : undefined;
    }

    /** 按完整关系类型 URI 筛选包级根关系指向的内部 Part；省略 `type` 时返回全部可解析目标。 */
    relatedParts(type?: string): Part[] {
        return collectRelatedParts(this, null, this.relationships(), type);
    }
}

/**
 * 同步打开 OPC ZIP 字节流的便捷入口（等价于 `Package.open(bytes, options)`）。
 * @public
 */
export function openPackage(bytes: Uint8Array, options?: OpenPackageOptions): Package {
    return Package.open(bytes, options);
}

function validateInternalRelationshipTargets(
    rels: Relationships,
    sourcePartPath: string | null,
): void {
    for (const rel of rels.relationships) {
        if (rel.targetMode === 'External') {
            continue;
        }
        const resolved = resolveRelationshipTarget(sourcePartPath, rel.target);
        if (resolved === undefined) {
            throw new OpcError(
                'INVALID_RELS',
                `Invalid internal Target ${JSON.stringify(rel.target)} for Relationship ${rel.id}`,
                { path: rels.path },
            );
        }
    }
}

function collectRelatedParts(
    pkg: Package,
    sourcePartPath: string | null,
    relationships: readonly Relationship[],
    type: string | undefined,
): Part[] {
    const out: Part[] = [];
    for (const rel of relationships) {
        if (type !== undefined && rel.type !== type) {
            continue;
        }
        if (rel.targetMode === 'External') {
            continue;
        }
        const targetPath = resolveRelationshipTarget(sourcePartPath, rel.target);
        if (targetPath === undefined) {
            continue;
        }
        const target = pkg.part(targetPath);
        if (target !== undefined) {
            out.push(target);
        }
    }
    return out;
}
