import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseSqref } from '../../common/cell-ref.js';
import { SPREADSHEET_STRICT_NS, isSpreadsheetTag } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表可编辑保护区域定义（对应 `<protectedRange>`，ECMA-376 Part 1 §18.3.1.71）。
 * @public
 */
export interface ProtectedRange {
    readonly sqref: string;
    readonly name: string;
    readonly password: string | undefined;
    readonly securityDescriptor: string | undefined;
    readonly securityDescriptors: readonly string[];
    readonly algorithmName: string | undefined;
    readonly hashValue: string | undefined;
    readonly saltValue: string | undefined;
    readonly spinCount: number | undefined;
}

const HEX_SHORT_PATTERN = /^[0-9A-Fa-f]{4}$/;
const BASE64_PATTERN =
    /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/][AQgw]==|[A-Za-z0-9+/]{2}[AEIMQUYcgkosw048]=)?$/;

/**
 * 流式读取 `<protectedRanges>` 容器节点。
 */
export function readProtectedRanges(r: XmlReader, partPath: string): readonly ProtectedRange[] {
    const out: ProtectedRange[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'protectedRange')) {
            return;
        }
        out.push(readProtectedRange(r, child, partPath));
    });
    if (out.length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `<protectedRanges> requires at least one <protectedRange> child in ${partPath}`,
            { path: partPath },
        );
    }
    return out;
}

function readProtectedRange(r: XmlReader, tag: XmlStartTag, partPath: string): ProtectedRange {
    const sqref = tag.attr('sqref');
    if (sqref === undefined || sqref.trim().length === 0) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing or empty sqref on <protectedRange> in ${partPath}`,
            { path: partPath },
        );
    }
    if (parseSqref(sqref) === undefined) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid sqref ${JSON.stringify(sqref)} on <protectedRange> in ${partPath}`,
            { path: partPath, cellRef: sqref },
        );
    }

    const rawName = tag.attr('name');
    if (rawName === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Missing required name on <protectedRange> in ${partPath}`,
            { path: partPath },
        );
    }
    const name = decodeXstring(rawName);

    const rawPassword = tag.attr('password');
    let password: string | undefined;
    if (rawPassword !== undefined) {
        if (tag.namespace === SPREADSHEET_STRICT_NS) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Legacy password attribute is not allowed on Strict <protectedRange> in ${partPath}`,
                { path: partPath },
            );
        }
        const trimmed = rawPassword.trim();
        if (!HEX_SHORT_PATTERN.test(trimmed)) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid password ${JSON.stringify(rawPassword)} on <protectedRange> in ${partPath}`,
                { path: partPath },
            );
        }
        password = trimmed;
    }

    const securityDescriptor = tag.attr('securityDescriptor');
    if (securityDescriptor !== undefined && tag.namespace === SPREADSHEET_STRICT_NS) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Legacy securityDescriptor attribute is not allowed on Strict <protectedRange> in ${partPath}`,
            { path: partPath },
        );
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
                `Invalid spinCount ${JSON.stringify(rawSpinCount)} on <protectedRange> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    const securityDescriptors: string[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'securityDescriptor')) {
            return;
        }
        securityDescriptors.push(r.readText());
    });

    return {
        sqref,
        name,
        password,
        securityDescriptor,
        securityDescriptors,
        algorithmName,
        hashValue,
        saltValue,
        spinCount,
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
            `Invalid base64 ${attrName} ${JSON.stringify(raw)} on <protectedRange> in ${partPath}`,
            { path: partPath },
        );
    }
    return compact;
}
