import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetTag } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 单条手动或自动分页符（对应 `<brk>` / `CT_Break`，ECMA-376 Part 1 §18.3.1.3）。
 * @public
 */
export interface PageBreak {
    readonly id: number | undefined;
    readonly min: number | undefined;
    readonly max: number | undefined;
    readonly man: boolean | undefined;
    readonly pt: boolean | undefined;
}

/**
 * 行或列分页符集合（对应 `<rowBreaks>` / `<colBreaks>` / `CT_PageBreak`，ECMA-376 Part 1 §18.3.1.74 / §18.3.1.14）。
 * @public
 */
export interface PageBreaks {
    readonly count: number | undefined;
    readonly manualBreakCount: number | undefined;
    readonly brk: readonly PageBreak[];
}

/**
 * 流式读取 `<rowBreaks>` 或 `<colBreaks>` 容器节点。
 */
export function readPageBreaks(
    r: XmlReader,
    tag: XmlStartTag,
    partPath: string,
    containerName: 'rowBreaks' | 'colBreaks',
): PageBreaks {
    const count = parseOptionalUnsignedInt(tag.attr('count'), 'count', containerName, partPath);
    const manualBreakCount = parseOptionalUnsignedInt(
        tag.attr('manualBreakCount'),
        'manualBreakCount',
        containerName,
        partPath,
    );

    const brk: PageBreak[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'brk')) {
            return;
        }
        brk.push({
            id: parseOptionalUnsignedInt(child.attr('id'), 'id', 'brk', partPath),
            min: parseOptionalUnsignedInt(child.attr('min'), 'min', 'brk', partPath),
            max: parseOptionalUnsignedInt(child.attr('max'), 'max', 'brk', partPath),
            man: parseOptionalBool(child.attr('man'), 'man', partPath),
            pt: parseOptionalBool(child.attr('pt'), 'pt', partPath),
        });
    });

    return { count, manualBreakCount, brk };
}

function parseOptionalUnsignedInt(
    raw: string | undefined,
    attrName: string,
    elemName: string,
    partPath: string,
): number | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseUnsignedInt(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <${elemName}> in ${partPath}`,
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
            'INVALID_WORKSHEET',
            `Invalid ${attrName} ${JSON.stringify(raw)} on <brk> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
