import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { dateTime, optionalAttr } from '../shared/pivot-cache-attributes.js';
import { readPivotItem } from '../shared/pivot-item.js';
import type { PivotSharedItem } from '../shared/pivot-item.js';

/**
 * 字段共享项及文件声明的统计值（ECMA-376 Part 1 §18.10.1.90）。
 * @public
 */
export interface PivotSharedItems {
    readonly count: number | undefined;
    readonly containsSemiMixedTypes: boolean | undefined;
    readonly containsNonDate: boolean | undefined;
    readonly containsDate: boolean | undefined;
    readonly containsString: boolean | undefined;
    readonly containsBlank: boolean | undefined;
    readonly containsMixedTypes: boolean | undefined;
    readonly containsNumber: boolean | undefined;
    readonly containsInteger: boolean | undefined;
    readonly longText: boolean | undefined;
    readonly minValue: number | undefined;
    readonly maxValue: number | undefined;
    readonly minDate: string | undefined;
    readonly maxDate: string | undefined;
    readonly items: readonly PivotSharedItem[];
}

export function readSharedItems(r: XmlReader, tag: XmlStartTag, path: string): PivotSharedItems {
    const attr = optionalAttr(tag, path);
    const items: PivotSharedItem[] = [];
    const shared = {
        count: attr('count', parseUnsignedInt),
        containsSemiMixedTypes: attr('containsSemiMixedTypes', parseXmlBoolean),
        containsNonDate: attr('containsNonDate', parseXmlBoolean),
        containsDate: attr('containsDate', parseXmlBoolean),
        containsString: attr('containsString', parseXmlBoolean),
        containsBlank: attr('containsBlank', parseXmlBoolean),
        containsMixedTypes: attr('containsMixedTypes', parseXmlBoolean),
        containsNumber: attr('containsNumber', parseXmlBoolean),
        containsInteger: attr('containsInteger', parseXmlBoolean),
        longText: attr('longText', parseXmlBoolean),
        minValue: attr('minValue', parseXmlDouble),
        maxValue: attr('maxValue', parseXmlDouble),
        minDate: attr('minDate', dateTime),
        maxDate: attr('maxDate', dateTime),
        items,
    };
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace))
            items.push(readPivotItem(r, child, path, 'INVALID_PIVOT_CACHE_DEFINITION'));
    });
    return shared;
}
