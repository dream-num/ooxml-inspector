import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作簿命名定义（对应 `<definedName>`，ECMA-376 Part 1 §18.2.5）。
 * @public
 */
export interface DefinedName {
    readonly name: string;
    /** 经 `ST_Xstring` 解码后的公式或引用正文（不含前导 `=`）。 */
    readonly text: string;
    readonly comment: string | undefined;
    readonly customMenu: string | undefined;
    readonly description: string | undefined;
    readonly help: string | undefined;
    readonly statusBar: string | undefined;
    readonly localSheetId: number | undefined;
    readonly hidden: boolean | undefined;
    readonly function: boolean | undefined;
    readonly vbProcedure: boolean | undefined;
    readonly xlm: boolean | undefined;
    readonly functionGroupId: number | undefined;
    readonly shortcutKey: string | undefined;
    readonly publishToServer: boolean | undefined;
    readonly workbookParameter: boolean | undefined;
}

/**
 * 流式读取 `<definedNames>` 容器节点下的全部 `<definedName>` 子元素。
 */
export function readDefinedNames(r: XmlReader, partPath: string): readonly DefinedName[] {
    const out: DefinedName[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'definedName')) {
            return;
        }
        out.push(readDefinedName(r, child, partPath));
    });
    return out;
}

function readDefinedName(r: XmlReader, tag: XmlStartTag, partPath: string): DefinedName {
    const rawName = tag.attr('name');
    if (rawName === undefined || rawName.length === 0) {
        throw new XlsxError(
            'INVALID_WORKBOOK',
            `<definedName> requires non-empty name attribute in ${partPath}`,
            { path: partPath },
        );
    }

    const name = decodeXstring(rawName);
    const text = decodeXstring(r.readText());

    return {
        name,
        text,
        comment: decodeOptionalXstring(tag.attr('comment')),
        customMenu: decodeOptionalXstring(tag.attr('customMenu')),
        description: decodeOptionalXstring(tag.attr('description')),
        help: decodeOptionalXstring(tag.attr('help')),
        statusBar: decodeOptionalXstring(tag.attr('statusBar')),
        localSheetId: parseOptionalUint(tag.attr('localSheetId'), 'localSheetId', partPath),
        hidden: parseOptionalBool(tag.attr('hidden'), 'hidden', partPath),
        function: parseOptionalBool(tag.attr('function'), 'function', partPath),
        vbProcedure: parseOptionalBool(tag.attr('vbProcedure'), 'vbProcedure', partPath),
        xlm: parseOptionalBool(tag.attr('xlm'), 'xlm', partPath),
        functionGroupId: parseOptionalUint(
            tag.attr('functionGroupId'),
            'functionGroupId',
            partPath,
        ),
        shortcutKey: decodeOptionalXstring(tag.attr('shortcutKey')),
        publishToServer: parseOptionalBool(
            tag.attr('publishToServer'),
            'publishToServer',
            partPath,
        ),
        workbookParameter: parseOptionalBool(
            tag.attr('workbookParameter'),
            'workbookParameter',
            partPath,
        ),
    };
}

function decodeOptionalXstring(raw: string | undefined): string | undefined {
    return raw !== undefined ? decodeXstring(raw) : undefined;
}

function parseOptionalUint(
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
            `Invalid ${attrName} ${JSON.stringify(raw)} on <definedName> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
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
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <definedName> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
