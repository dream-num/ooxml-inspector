import { OpcError } from './errors.js';

/** `[Content_Types].xml` 的规范化路径。 */
export const CONTENT_TYPES_PATH = '/[Content_Types].xml';

/** 包级根关系文件的规范化路径。 */
export const PACKAGE_RELS_PATH = '/_rels/.rels';

const CONTENT_TYPES_KEY = toAsciiLower(CONTENT_TYPES_PATH);

/**
 * 仅将 ASCII `A-Z` 转为小写，遵循 ECMA-376 Part 2 §9.1.1.1 的大小写不敏感比较规则，
 * 避免依赖运行时 locale 的大小写折叠差异。
 */
export function toAsciiLower(value: string): string {
    let out = '';
    for (let i = 0; i < value.length; i++) {
        const code = value.charCodeAt(i);
        if (code >= 0x41 && code <= 0x5a) {
            out += String.fromCharCode(code + 32);
        } else {
            out += value.charAt(i);
        }
    }
    return out;
}

/** 生成用于 Map 查找的 OPC 路径键（ASCII 小写）。 */
export function toLookupKey(normalizedPath: string): string {
    return toAsciiLower(normalizedPath);
}

/** 判断 ZIP 条目名是否为目录占位项（以 `/` 或 `\` 结尾）。 */
export function isDirectoryEntryName(rawName: string): boolean {
    return rawName.endsWith('/') || rawName.endsWith('\\');
}

/**
 * 校验并规范化 ZIP 文件条目路径，返回带前导 `/` 的 OPC 路径。
 * 遇到空路径、NUL 字符、空路径段（`//`）或 `..` 路径穿越时抛出 `OpcError('INVALID_ZIP_PATH')`。
 */
export function normalizeZipEntryPath(rawName: string): string {
    if (rawName.length === 0 || rawName.includes('\0')) {
        throw new OpcError(
            'INVALID_ZIP_PATH',
            `Invalid ZIP entry path: ${JSON.stringify(rawName)}`,
            {
                path: rawName,
            },
        );
    }

    const slashNormalized = rawName.replaceAll('\\', '/');
    const trimmedLeading = slashNormalized.startsWith('/')
        ? slashNormalized.slice(1)
        : slashNormalized;

    if (trimmedLeading.length === 0 || trimmedLeading.endsWith('/')) {
        throw new OpcError(
            'INVALID_ZIP_PATH',
            `Invalid ZIP entry path: ${JSON.stringify(rawName)}`,
            {
                path: rawName,
            },
        );
    }

    const segments: string[] = [];
    for (const segment of trimmedLeading.split('/')) {
        if (segment === '' || segment === '..') {
            throw new OpcError(
                'INVALID_ZIP_PATH',
                `Illegal segment in ZIP entry path: ${JSON.stringify(rawName)}`,
                { path: rawName },
            );
        }
        if (segment === '.') {
            continue;
        }
        segments.push(segment);
    }

    if (segments.length === 0) {
        throw new OpcError('INVALID_ZIP_PATH', `Empty ZIP entry path: ${JSON.stringify(rawName)}`, {
            path: rawName,
        });
    }

    return `/${segments.join('/')}`;
}

/**
 * 规范化查询或声明用的 OPC 路径（接受带或不带前导 `/`）。
 * 若路径为空、包含 NUL/空段，或 `..` 越过根目录，返回 `undefined`。
 */
export function normalizeOpcPath(input: string): string | undefined {
    if (input.length === 0 || input.includes('\0')) {
        return undefined;
    }

    const slashNormalized = input.replaceAll('\\', '/');
    const trimmedLeading = slashNormalized.startsWith('/')
        ? slashNormalized.slice(1)
        : slashNormalized;

    if (trimmedLeading.length === 0 || trimmedLeading.endsWith('/')) {
        return undefined;
    }

    const segments: string[] = [];
    for (const segment of trimmedLeading.split('/')) {
        if (segment === '') {
            return undefined;
        }
        if (segment === '.') {
            continue;
        }
        if (segment === '..') {
            if (segments.length === 0) {
                return undefined;
            }
            segments.pop();
            continue;
        }
        segments.push(segment);
    }

    if (segments.length === 0) {
        return undefined;
    }

    return `/${segments.join('/')}`;
}

/** 判断规范化路径是否为 `/[Content_Types].xml`。 */
export function isContentTypesPath(normalizedPath: string): boolean {
    return toAsciiLower(normalizedPath) === CONTENT_TYPES_KEY;
}

/**
 * 判断规范化路径是否为 OPC 关系文件（`/_rels/.rels` 或 `<dir>/_rels/<name>.rels`）。
 */
export function isRelsPath(normalizedPath: string): boolean {
    const lastSlash = normalizedPath.lastIndexOf('/');
    if (lastSlash <= 0) {
        return false;
    }
    const fileName = normalizedPath.slice(lastSlash + 1);
    if (!toAsciiLower(fileName).endsWith('.rels')) {
        return false;
    }
    const dirPath = normalizedPath.slice(0, lastSlash);
    const parentSlash = dirPath.lastIndexOf('/');
    const dirName = dirPath.slice(parentSlash + 1);
    return toAsciiLower(dirName) === '_rels';
}

/**
 * 根据业务 Part 规范化路径推导其对应的 `.rels` 路径。
 * 例：`'/xl/worksheets/sheet1.xml'` -> `'/xl/worksheets/_rels/sheet1.xml.rels'`
 * 例：`'/foo.xml'` -> `'/_rels/foo.xml.rels'`
 */
export function relsPathForPart(normalizedPartPath: string): string {
    const lastSlash = normalizedPartPath.lastIndexOf('/');
    const dir = normalizedPartPath.slice(0, lastSlash);
    const fileName = normalizedPartPath.slice(lastSlash + 1);
    return dir === '' ? `/_rels/${fileName}.rels` : `${dir}/_rels/${fileName}.rels`;
}

/**
 * 根据 `.rels` 规范化路径反推其所属源端路径，用于校验与解析内部关系相对目标：
 * - `'/_rels/.rels'` -> `null`（包级根关系，基准目录为 `/`）
 * - `'/_rels/foo.xml.rels'` -> `'/foo.xml'`
 * - `'/xl/_rels/workbook.xml.rels'` -> `'/xl/workbook.xml'`
 */
export function sourcePartPathForRelsPath(normalizedRelsPath: string): string | null {
    if (toAsciiLower(normalizedRelsPath) === PACKAGE_RELS_PATH) {
        return null;
    }
    const lastSlash = normalizedRelsPath.lastIndexOf('/');
    const fileName = normalizedRelsPath.slice(lastSlash + 1);
    // 去掉末尾 '.rels'（5 字符）
    const sourceFileName = fileName.slice(0, -5);
    const relsDir = normalizedRelsPath.slice(0, lastSlash);
    const parentSlash = relsDir.lastIndexOf('/');
    const baseDir = relsDir.slice(0, parentSlash);
    return baseDir === '' ? `/${sourceFileName}` : `${baseDir}/${sourceFileName}`;
}

/**
 * 解析内部 `.rels` 的 `Target` 为规范化 OPC 路径。
 * - `sourcePartPath` 为 `null` 表示包级根关系（`/_rels/.rels`），基准目录为 `/`；
 * - 否则以 `sourcePartPath` 所在目录为基准解析相对路径；
 * - 以 `/` 开头的绝对目标从包根 `/` 解析；
 * - 目标非法或 `..` 越过包根时返回 `undefined`。
 */
export function resolveRelationshipTarget(
    sourcePartPath: string | null,
    rawTarget: string,
): string | undefined {
    if (rawTarget.length === 0 || rawTarget.includes('\0')) {
        return undefined;
    }

    const slashNormalized = rawTarget.replaceAll('\\', '/');
    if (slashNormalized.startsWith('/')) {
        return normalizeOpcPath(slashNormalized);
    }

    if (sourcePartPath === null) {
        return normalizeOpcPath(slashNormalized);
    }

    const lastSlash = sourcePartPath.lastIndexOf('/');
    const baseDir = lastSlash > 0 ? sourcePartPath.slice(0, lastSlash) : '';
    return normalizeOpcPath(`${baseDir}/${slashNormalized}`);
}

/**
 * 提取路径的文件扩展名（ASCII 小写，不含 `.`），用于 `[Content_Types].xml` 的 `<Default>` 匹配。
 * 注意：`/_rels/.rels` 返回 `'rels'`（不同于 Node `path.extname` 把 `.rels` 视作无扩展名）。
 */
export function getPartExtension(normalizedPath: string): string | undefined {
    const lastSlash = normalizedPath.lastIndexOf('/');
    const fileName = normalizedPath.slice(lastSlash + 1);
    const lastDot = fileName.lastIndexOf('.');
    if (lastDot < 0 || lastDot === fileName.length - 1) {
        return undefined;
    }
    return toAsciiLower(fileName.slice(lastDot + 1));
}
