import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 单元格保护定义（对应 `<protection>`，ECMA-376 Part 1 §18.8.33）。
 * @public
 */
export interface CellProtection {
    readonly locked: boolean | undefined;
    readonly hidden: boolean | undefined;
}

/**
 * 读取 `<protection>` 元素属性（供 `<xf>` 与 `<dxf>` 复用）。
 */
export function readCellProtection(tag: XmlStartTag, partPath: string): CellProtection {
    const rawLocked = tag.attr('locked');
    let locked: boolean | undefined;
    if (rawLocked !== undefined) {
        locked = parseXmlBoolean(rawLocked);
        if (locked === undefined) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid boolean locked ${JSON.stringify(rawLocked)} on <protection> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    const rawHidden = tag.attr('hidden');
    let hidden: boolean | undefined;
    if (rawHidden !== undefined) {
        hidden = parseXmlBoolean(rawHidden);
        if (hidden === undefined) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid boolean hidden ${JSON.stringify(rawHidden)} on <protection> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    return { locked, hidden };
}
