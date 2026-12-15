import type { XmlStartTag } from '@ooxml-inspector/xml';

import { SPREADSHEET_STRICT_NS } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表保护设置（对应 `<sheetProtection>`，ECMA-376 Part 1 §18.3.1.85）。
 * @public
 */
export interface SheetProtection {
    readonly password: string | undefined;
    readonly algorithmName: string | undefined;
    readonly hashValue: string | undefined;
    readonly saltValue: string | undefined;
    readonly spinCount: number | undefined;
    readonly sheet: boolean | undefined;
    readonly objects: boolean | undefined;
    readonly scenarios: boolean | undefined;
    readonly formatCells: boolean | undefined;
    readonly formatColumns: boolean | undefined;
    readonly formatRows: boolean | undefined;
    readonly insertColumns: boolean | undefined;
    readonly insertRows: boolean | undefined;
    readonly insertHyperlinks: boolean | undefined;
    readonly deleteColumns: boolean | undefined;
    readonly deleteRows: boolean | undefined;
    readonly selectLockedCells: boolean | undefined;
    readonly sort: boolean | undefined;
    readonly autoFilter: boolean | undefined;
    readonly pivotTables: boolean | undefined;
    readonly selectUnlockedCells: boolean | undefined;
}

const HEX_SHORT_PATTERN = /^[0-9A-Fa-f]{4}$/;
const BASE64_PATTERN =
    /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/][AQgw]==|[A-Za-z0-9+/]{2}[AEIMQUYcgkosw048]=)?$/;

/**
 * 读取 `<sheetProtection>` 元素属性。
 */
export function readSheetProtection(tag: XmlStartTag, partPath: string): SheetProtection {
    const rawPassword = tag.attr('password');
    let password: string | undefined;
    if (rawPassword !== undefined) {
        if (tag.namespace === SPREADSHEET_STRICT_NS) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Legacy password attribute is not allowed on Strict <sheetProtection> in ${partPath}`,
                { path: partPath },
            );
        }
        const trimmed = rawPassword.trim();
        if (!HEX_SHORT_PATTERN.test(trimmed)) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid password ${JSON.stringify(rawPassword)} on <sheetProtection> in ${partPath}`,
                { path: partPath },
            );
        }
        password = trimmed;
    }

    const rawAlgorithmName = tag.attr('algorithmName');
    const algorithmName =
        rawAlgorithmName !== undefined ? decodeXstring(rawAlgorithmName) : undefined;
    const hashValue = parseOptionalBase64(tag.attr('hashValue'), 'hashValue', partPath);
    const saltValue = parseOptionalBase64(tag.attr('saltValue'), 'saltValue', partPath);

    const rawSpinCount = tag.attr('spinCount');
    let spinCount: number | undefined;
    if (rawSpinCount !== undefined) {
        spinCount = parseUnsignedInt(rawSpinCount);
        if (spinCount === undefined) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid spinCount ${JSON.stringify(rawSpinCount)} on <sheetProtection> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    return {
        password,
        algorithmName,
        hashValue,
        saltValue,
        spinCount,
        sheet: parseOptionalBool(tag.attr('sheet'), 'sheet', partPath),
        objects: parseOptionalBool(tag.attr('objects'), 'objects', partPath),
        scenarios: parseOptionalBool(tag.attr('scenarios'), 'scenarios', partPath),
        formatCells: parseOptionalBool(tag.attr('formatCells'), 'formatCells', partPath),
        formatColumns: parseOptionalBool(tag.attr('formatColumns'), 'formatColumns', partPath),
        formatRows: parseOptionalBool(tag.attr('formatRows'), 'formatRows', partPath),
        insertColumns: parseOptionalBool(tag.attr('insertColumns'), 'insertColumns', partPath),
        insertRows: parseOptionalBool(tag.attr('insertRows'), 'insertRows', partPath),
        insertHyperlinks: parseOptionalBool(
            tag.attr('insertHyperlinks'),
            'insertHyperlinks',
            partPath,
        ),
        deleteColumns: parseOptionalBool(tag.attr('deleteColumns'), 'deleteColumns', partPath),
        deleteRows: parseOptionalBool(tag.attr('deleteRows'), 'deleteRows', partPath),
        selectLockedCells: parseOptionalBool(
            tag.attr('selectLockedCells'),
            'selectLockedCells',
            partPath,
        ),
        sort: parseOptionalBool(tag.attr('sort'), 'sort', partPath),
        autoFilter: parseOptionalBool(tag.attr('autoFilter'), 'autoFilter', partPath),
        pivotTables: parseOptionalBool(tag.attr('pivotTables'), 'pivotTables', partPath),
        selectUnlockedCells: parseOptionalBool(
            tag.attr('selectUnlockedCells'),
            'selectUnlockedCells',
            partPath,
        ),
    };
}

function parseOptionalBase64(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): string | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const compact = raw.replace(/[ \t\r\n]+/g, '');
    if (!BASE64_PATTERN.test(compact)) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid base64 ${attrName} ${JSON.stringify(raw)} on <sheetProtection> in ${partPath}`,
            { path: partPath },
        );
    }
    return raw;
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <sheetProtection> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
