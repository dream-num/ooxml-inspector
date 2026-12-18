import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { SPREADSHEET_STRICT_NS, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import {
    parseBase64Binary,
    parseUnsignedInt,
    parseUnsignedShortHex,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作簿的只读建议与修改密码声明（ECMA-376 Part 1 §18.2.12、Part 4 §15.2.1）。
 * @public
 */
export interface FileSharing {
    /** 打开文件时是否建议只读，不表示当前打开模式。 */
    readonly readOnlyRecommended: boolean | undefined;
    readonly userName: string | undefined;
    /** 仅 Transitional 可用的旧式验证值，保留四位十六进制文本。 */
    readonly reservationPassword: string | undefined;
    readonly algorithmName: string | undefined;
    /** 去除 XML 空白的 Base64 文本。 */
    readonly hashValue: string | undefined;
    /** 去除 XML 空白的 Base64 文本。 */
    readonly saltValue: string | undefined;
    readonly spinCount: number | undefined;
}

export function readFileSharing(r: XmlReader, tag: XmlStartTag, path: string): FileSharing {
    function invalid(reason: string): never {
        throw new XlsxError('INVALID_WORKBOOK', `${reason} on <fileSharing> in ${path}`, { path });
    }

    function optional<T>(
        name: keyof FileSharing,
        parse: (raw: string) => T | undefined,
    ): T | undefined {
        const value = tag.attr(name);
        if (value === undefined) return undefined;
        if (trimXmlWs(value) !== value.trim()) invalid(`Invalid ${name}`);
        return parse(value) ?? invalid(`Invalid ${name}`);
    }

    if (tag.namespace === SPREADSHEET_STRICT_NS && tag.attr('reservationPassword') !== undefined) {
        invalid('Strict does not allow reservationPassword');
    }

    const userName = tag.attr('userName');
    const algorithmName = tag.attr('algorithmName');
    const sharing: FileSharing = {
        readOnlyRecommended: optional('readOnlyRecommended', parseXmlBoolean),
        userName: userName === undefined ? undefined : decodeXstring(userName),
        reservationPassword: optional('reservationPassword', parseUnsignedShortHex),
        algorithmName: algorithmName === undefined ? undefined : decodeXstring(algorithmName),
        hashValue: optional('hashValue', parseBase64Binary),
        saltValue: optional('saltValue', parseBase64Binary),
        spinCount: optional('spinCount', parseUnsignedInt),
    };
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace)) invalid(`Unexpected <${child.name}>`);
    });
    return sharing;
}
