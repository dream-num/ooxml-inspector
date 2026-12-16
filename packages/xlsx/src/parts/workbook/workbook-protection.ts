import type { XmlStartTag } from '@ooxml-inspector/xml';

import { SPREADSHEET_STRICT_NS } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作簿保护设置（对应 `<workbookProtection>`，ECMA-376 Part 1 §18.2.29）。
 * @public
 */
export interface WorkbookProtection {
    readonly workbookPassword: string | undefined;
    readonly workbookPasswordCharacterSet: string | undefined;
    readonly revisionsPassword: string | undefined;
    readonly revisionsPasswordCharacterSet: string | undefined;
    readonly lockStructure: boolean | undefined;
    readonly lockWindows: boolean | undefined;
    readonly lockRevision: boolean | undefined;
    readonly revisionsAlgorithmName: string | undefined;
    readonly revisionsHashValue: string | undefined;
    readonly revisionsSaltValue: string | undefined;
    readonly revisionsSpinCount: number | undefined;
    readonly workbookAlgorithmName: string | undefined;
    readonly workbookHashValue: string | undefined;
    readonly workbookSaltValue: string | undefined;
    readonly workbookSpinCount: number | undefined;
}

const HEX_SHORT_PATTERN = /^[0-9A-Fa-f]{4}$/;
const BASE64_PATTERN =
    /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/][AQgw]==|[A-Za-z0-9+/]{2}[AEIMQUYcgkosw048]=)?$/;

/**
 * 读取 `<workbookProtection>` 元素属性。
 */
export function readWorkbookProtection(tag: XmlStartTag, partPath: string): WorkbookProtection {
    const isStrict = tag.namespace === SPREADSHEET_STRICT_NS;

    const workbookPassword = parseLegacyPassword(
        tag.attr('workbookPassword'),
        'workbookPassword',
        isStrict,
        partPath,
    );
    const workbookPasswordCharacterSet = parseLegacyAttr(
        tag.attr('workbookPasswordCharacterSet'),
        'workbookPasswordCharacterSet',
        isStrict,
        partPath,
    );
    const revisionsPassword = parseLegacyPassword(
        tag.attr('revisionsPassword'),
        'revisionsPassword',
        isStrict,
        partPath,
    );
    const revisionsPasswordCharacterSet = parseLegacyAttr(
        tag.attr('revisionsPasswordCharacterSet'),
        'revisionsPasswordCharacterSet',
        isStrict,
        partPath,
    );

    const rawRevAlg = tag.attr('revisionsAlgorithmName');
    const rawWbAlg = tag.attr('workbookAlgorithmName');

    return {
        workbookPassword,
        workbookPasswordCharacterSet,
        revisionsPassword,
        revisionsPasswordCharacterSet,
        lockStructure: parseOptionalBool(tag.attr('lockStructure'), 'lockStructure', partPath),
        lockWindows: parseOptionalBool(tag.attr('lockWindows'), 'lockWindows', partPath),
        lockRevision: parseOptionalBool(tag.attr('lockRevision'), 'lockRevision', partPath),
        revisionsAlgorithmName: rawRevAlg !== undefined ? decodeXstring(rawRevAlg) : undefined,
        revisionsHashValue: parseOptionalBase64(
            tag.attr('revisionsHashValue'),
            'revisionsHashValue',
            partPath,
        ),
        revisionsSaltValue: parseOptionalBase64(
            tag.attr('revisionsSaltValue'),
            'revisionsSaltValue',
            partPath,
        ),
        revisionsSpinCount: parseOptionalUnsignedInt(
            tag.attr('revisionsSpinCount'),
            'revisionsSpinCount',
            partPath,
        ),
        workbookAlgorithmName: rawWbAlg !== undefined ? decodeXstring(rawWbAlg) : undefined,
        workbookHashValue: parseOptionalBase64(
            tag.attr('workbookHashValue'),
            'workbookHashValue',
            partPath,
        ),
        workbookSaltValue: parseOptionalBase64(
            tag.attr('workbookSaltValue'),
            'workbookSaltValue',
            partPath,
        ),
        workbookSpinCount: parseOptionalUnsignedInt(
            tag.attr('workbookSpinCount'),
            'workbookSpinCount',
            partPath,
        ),
    };
}

function parseLegacyPassword(
    raw: string | undefined,
    attrName: string,
    isStrict: boolean,
    partPath: string,
): string | undefined {
    if (raw === undefined) {
        return undefined;
    }
    if (isStrict) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Legacy ${attrName} attribute is not allowed on Strict <workbookProtection> in ${partPath}`,
            { path: partPath },
        );
    }
    const trimmed = raw.replace(/^[ \t\r\n]+|[ \t\r\n]+$/g, '');
    if (!HEX_SHORT_PATTERN.test(trimmed)) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <workbookProtection> in ${partPath}`,
            { path: partPath },
        );
    }
    return trimmed;
}

function parseLegacyAttr(
    raw: string | undefined,
    attrName: string,
    isStrict: boolean,
    partPath: string,
): string | undefined {
    if (raw !== undefined && isStrict) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Legacy ${attrName} attribute is not allowed on Strict <workbookProtection> in ${partPath}`,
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
            'INVALID_WORKBOOK',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <workbookProtection> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}

function parseOptionalUnsignedInt(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <workbookProtection> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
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
            'INVALID_WORKBOOK',
            `Invalid base64 ${attrName} ${JSON.stringify(raw)} on <workbookProtection> in ${partPath}`,
            { path: partPath },
        );
    }
    return compact;
}
