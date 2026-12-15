import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表页眉页脚定义（对应 `<headerFooter>`，ECMA-376 Part 1 §18.3.1.46）。
 * @public
 */
export interface HeaderFooter {
    readonly differentOddEven: boolean | undefined;
    readonly differentFirst: boolean | undefined;
    readonly scaleWithDoc: boolean | undefined;
    readonly alignWithMargins: boolean | undefined;
    readonly oddHeader: string | undefined;
    readonly oddFooter: string | undefined;
    readonly evenHeader: string | undefined;
    readonly evenFooter: string | undefined;
    readonly firstHeader: string | undefined;
    readonly firstFooter: string | undefined;
}

const HF_CHILD_ORDER = new Map<string, number>([
    ['oddHeader', 0],
    ['oddFooter', 1],
    ['evenHeader', 2],
    ['evenFooter', 3],
    ['firstHeader', 4],
    ['firstFooter', 5],
]);

/**
 * 流式读取 `<headerFooter>` 容器节点。
 */
export function readHeaderFooter(r: XmlReader, tag: XmlStartTag, partPath: string): HeaderFooter {
    let oddHeader: string | undefined;
    let oddFooter: string | undefined;
    let evenHeader: string | undefined;
    let evenFooter: string | undefined;
    let firstHeader: string | undefined;
    let firstFooter: string | undefined;
    let lastOrder = -1;

    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) {
            return;
        }
        const order = HF_CHILD_ORDER.get(child.name);
        if (order !== undefined) {
            if (order === lastOrder) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Duplicate <${child.name}> inside <headerFooter> in ${partPath}`,
                    { path: partPath },
                );
            }
            if (order < lastOrder) {
                throw new XlsxError(
                    'INVALID_WORKSHEET',
                    `Invalid element order for <${child.name}> inside <headerFooter> in ${partPath}`,
                    { path: partPath },
                );
            }
            lastOrder = order;
        }

        switch (child.name) {
            case 'oddHeader':
                oddHeader = decodeXstring(r.readText());
                break;
            case 'oddFooter':
                oddFooter = decodeXstring(r.readText());
                break;
            case 'evenHeader':
                evenHeader = decodeXstring(r.readText());
                break;
            case 'evenFooter':
                evenFooter = decodeXstring(r.readText());
                break;
            case 'firstHeader':
                firstHeader = decodeXstring(r.readText());
                break;
            case 'firstFooter':
                firstFooter = decodeXstring(r.readText());
                break;
        }
    });

    return {
        differentOddEven: parseOptionalBool(
            tag.attr('differentOddEven'),
            'differentOddEven',
            partPath,
        ),
        differentFirst: parseOptionalBool(tag.attr('differentFirst'), 'differentFirst', partPath),
        scaleWithDoc: parseOptionalBool(tag.attr('scaleWithDoc'), 'scaleWithDoc', partPath),
        alignWithMargins: parseOptionalBool(
            tag.attr('alignWithMargins'),
            'alignWithMargins',
            partPath,
        ),
        oddHeader,
        oddFooter,
        evenHeader,
        evenFooter,
        firstHeader,
        firstFooter,
    };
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
            `Invalid boolean ${attrName} ${JSON.stringify(raw)} on <headerFooter> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
