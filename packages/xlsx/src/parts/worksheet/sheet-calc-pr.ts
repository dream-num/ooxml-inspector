import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 工作表计算属性（`<sheetCalcPr>`，ECMA-376 Part 1 §18.3.1.79）。
 * @public
 */
export interface SheetCalcPr {
    /** 由本表请求在加载时执行完整重算。省略时为 undefined。 */
    readonly fullCalcOnLoad: boolean | undefined;
}

export function readSheetCalcPr(r: XmlReader, tag: XmlStartTag, partPath: string): SheetCalcPr {
    const raw = tag.attr('fullCalcOnLoad');
    let fullCalcOnLoad: boolean | undefined;
    if (raw !== undefined) {
        const value = trimXmlWs(raw);
        if (value === '1' || value === 'true') {
            fullCalcOnLoad = true;
        } else if (value === '0' || value === 'false') {
            fullCalcOnLoad = false;
        } else {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Invalid fullCalcOnLoad ${JSON.stringify(raw)} on <sheetCalcPr> in ${partPath}`,
                { path: partPath },
            );
        }
    }
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace)) {
            throw new XlsxError(
                'INVALID_WORKSHEET',
                `Unexpected <${child.name}> in <sheetCalcPr> in ${partPath}`,
                { path: partPath },
            );
        }
    });
    return { fullCalcOnLoad };
}
