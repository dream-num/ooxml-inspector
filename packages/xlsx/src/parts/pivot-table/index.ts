import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { invalid, optional, reference, required } from '../shared/pivot-attributes.js';
import { readPivotTableExtensions } from './extensions.js';
import type { PivotTableExtension } from './extensions.js';
import { readChartFormats, readConditionalFormats, readFormats } from './formats.js';
import type { PivotChartFormat, PivotConditionalFormat, PivotFormat } from './formats.js';

export type {
    PivotAllocationMethod,
    PivotTableDefinition16Extension,
    PivotTableExtension,
    X14PivotTableDefinitionExtension,
} from './extensions.js';

/**
 * 工作表关联的数据透视表定义（ECMA-376 Part 1 §18.10.1.73）。
 * @public
 */
export interface PivotTablePart extends XmlPartModel {
    readonly name: string;
    /** 工作簿内的缓存 ID，读取透视表时不解析缓存定义。 */
    readonly cacheId: number;
    readonly dataCaption: string;
    readonly location: PivotLocation;
    readonly formats:
        | { readonly count: number | undefined; readonly items: readonly PivotFormat[] }
        | undefined;
    readonly conditionalFormats:
        | { readonly count: number | undefined; readonly items: readonly PivotConditionalFormat[] }
        | undefined;
    readonly chartFormats:
        | { readonly count: number | undefined; readonly items: readonly PivotChartFormat[] }
        | undefined;
    readonly extLst: readonly PivotTableExtension[];
}

/**
 * 透视表的区域与行列偏移（§18.10.1.49）。ref 保留区域原文。
 * @public
 */
export interface PivotLocation {
    readonly ref: string;
    readonly firstHeaderRow: number;
    readonly firstDataRow: number;
    readonly firstDataCol: number;
    readonly rowPageCount: number | undefined;
    readonly colPageCount: number | undefined;
}

// 未建模的可选区块仍参与顺序和基数检查，原文可从 Part XML Tree 查询。
const ORDER = [
    'location',
    'pivotFields',
    'rowFields',
    'rowItems',
    'colFields',
    'colItems',
    'pageFields',
    'dataFields',
    'formats',
    'conditionalFormats',
    'chartFormats',
    'pivotHierarchies',
    'pivotTableStyleInfo',
    'filters',
    'rowHierarchiesUsage',
    'colHierarchiesUsage',
    'extLst',
];

function readLocation(tag: XmlStartTag, path: string) {
    return {
        ref: required(tag, path, 'ref', reference),
        firstHeaderRow: required(tag, path, 'firstHeaderRow', parseUnsignedInt),
        firstDataRow: required(tag, path, 'firstDataRow', parseUnsignedInt),
        firstDataCol: required(tag, path, 'firstDataCol', parseUnsignedInt),
        rowPageCount: optional(tag, path, 'rowPageCount', parseUnsignedInt),
        colPageCount: optional(tag, path, 'colPageCount', parseUnsignedInt),
    };
}

export function parsePivotTablePart(part: Part): PivotTablePart {
    const path = part.path;
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'pivotTableDefinition'))
            throw invalid(path, 'Expected <pivotTableDefinition>');
        const name = required(root, path, 'name', decodeXstring);
        const cacheId = required(root, path, 'cacheId', parseUnsignedInt);
        const dataCaption = required(root, path, 'dataCaption', decodeXstring);
        let location: PivotLocation | undefined;
        let formats: PivotTablePart['formats'];
        let conditionalFormats: PivotTablePart['conditionalFormats'];
        let chartFormats: PivotTablePart['chartFormats'];
        let extLst: readonly PivotTableExtension[] = [];
        let last = -1;
        r.readChildren((child) => {
            if (!isSpreadsheetNs(child.namespace)) return;
            const index = ORDER.indexOf(child.name);
            if (index <= last)
                throw invalid(
                    path,
                    `Unexpected or out-of-order <${child.name}> in <pivotTableDefinition>`,
                );
            last = index;
            switch (child.name) {
                case 'location':
                    location = readLocation(child, path);
                    r.readChildren((nested) => {
                        if (isSpreadsheetNs(nested.namespace))
                            throw invalid(path, `Unexpected <${nested.name}> in <location>`);
                    });
                    break;
                case 'formats':
                    formats = readFormats(r, child, path);
                    break;
                case 'conditionalFormats':
                    conditionalFormats = readConditionalFormats(r, child, path);
                    break;
                case 'chartFormats':
                    chartFormats = readChartFormats(r, child, path);
                    break;
                case 'extLst':
                    extLst = readPivotTableExtensions(r, path);
                    break;
            }
        });
        if (!location) throw invalid(path, 'Missing <location> in <pivotTableDefinition>');
        return {
            path,
            rawPart: part,
            xmlDocument: createLazyXmlDocument(bytes),
            name,
            cacheId,
            dataCaption,
            location,
            formats,
            conditionalFormats,
            chartFormats,
            extLst,
        };
    });
}
