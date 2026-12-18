import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readList, readPivotArea } from '../shared/pivot-area.js';
import type { PivotArea } from '../shared/pivot-area.js';
import { invalid, oneOf, optional, required } from '../shared/pivot-attributes.js';

/**
 * 透视表格式及作用区域（ECMA-376 Part 1 §18.10.1.35）。
 * @public
 */
export interface PivotFormat {
    readonly action: 'blank' | 'formatting' | 'drill' | 'formula' | undefined;
    readonly dxfId: number | undefined;
    readonly pivotArea: PivotArea;
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 透视表条件格式的作用范围（§18.10.1.18）。priority 不解引用到工作表规则。
 * @public
 */
export interface PivotConditionalFormat {
    readonly priority: number;
    readonly scope: 'selection' | 'data' | 'field' | undefined;
    readonly type: 'none' | 'all' | 'row' | 'column' | undefined;
    readonly pivotAreas: {
        readonly count: number | undefined;
        readonly items: readonly PivotArea[];
    };
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 透视图格式引用（§18.10.1.12）。chart 和 format 均保留原始索引。
 * @public
 */
export interface PivotChartFormat {
    readonly chart: number;
    readonly format: number;
    readonly series: boolean | undefined;
    readonly pivotArea: PivotArea;
}

const action = oneOf('blank', 'formatting', 'drill', 'formula');
const scope = oneOf('selection', 'data', 'field');
const ruleType = oneOf('none', 'all', 'row', 'column');

function readTarget<T>(
    r: XmlReader,
    path: string,
    parent: string,
    name: string,
    read: (tag: XmlStartTag) => T,
) {
    let target: T | undefined;
    let extLst: readonly UnknownExtension[] | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (target === undefined && child.name === name) {
            target = read(child);
        } else if (
            target !== undefined &&
            parent !== 'chartFormat' &&
            child.name === 'extLst' &&
            !extLst
        ) {
            extLst = readExtLst(r, isSpreadsheetNs, 'INVALID_PIVOT_TABLE', path);
        } else throw invalid(path, `Unexpected <${child.name}> in <${parent}>`);
    });
    if (target === undefined) throw invalid(path, `Missing <${name}> in <${parent}>`);
    return { target, extLst: extLst ?? [] };
}

export function readFormats(r: XmlReader, tag: XmlStartTag, path: string) {
    return readList(r, tag, path, 'format', (item): PivotFormat => {
        const attrs = {
            action: optional(item, path, 'action', action),
            dxfId: optional(item, path, 'dxfId', parseUnsignedInt),
        };
        const { target, extLst } = readTarget(r, path, item.name, 'pivotArea', (area) =>
            readPivotArea(r, area, path),
        );
        return { ...attrs, pivotArea: target, extLst };
    });
}

export function readConditionalFormats(r: XmlReader, tag: XmlStartTag, path: string) {
    return readList(r, tag, path, 'conditionalFormat', (item): PivotConditionalFormat => {
        const attrs = {
            priority: required(item, path, 'priority', parseUnsignedInt),
            scope: optional(item, path, 'scope', scope),
            type: optional(item, path, 'type', ruleType),
        };
        if (attrs.scope !== 'field' && (attrs.type === 'row' || attrs.type === 'column'))
            throw invalid(path, 'Invalid type for scope on <conditionalFormat>');
        const { target, extLst } = readTarget(r, path, item.name, 'pivotAreas', (areas) =>
            readList(r, areas, path, 'pivotArea', (area) => readPivotArea(r, area, path), 0),
        );
        return { ...attrs, pivotAreas: target, extLst };
    });
}

export function readChartFormats(r: XmlReader, tag: XmlStartTag, path: string) {
    return readList(r, tag, path, 'chartFormat', (item): PivotChartFormat => {
        const attrs = {
            chart: required(item, path, 'chart', parseUnsignedInt),
            format: required(item, path, 'format', parseUnsignedInt),
            series: optional(item, path, 'series', parseXmlBoolean),
        };
        const { target } = readTarget(r, path, item.name, 'pivotArea', (area) =>
            readPivotArea(r, area, path),
        );
        return { ...attrs, pivotArea: target };
    });
}
