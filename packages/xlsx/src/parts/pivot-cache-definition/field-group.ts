import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { dateTime, invalid, optionalAttr, readLeaf } from '../shared/pivot-cache-attributes.js';
import { readPivotItem } from '../shared/pivot-item.js';
import type { PivotSharedItem } from '../shared/pivot-item.js';

const GROUP_BY = [
    'range',
    'seconds',
    'minutes',
    'hours',
    'days',
    'months',
    'quarters',
    'years',
] as const;

/**
 * 透视缓存的范围分组属性（ECMA-376 Part 1 §18.10.1.78）。
 * 省略的边界和步长不从源数据或默认值补齐。
 * @public
 */
export interface PivotRangePr {
    readonly autoStart: boolean | undefined;
    readonly autoEnd: boolean | undefined;
    readonly groupBy: (typeof GROUP_BY)[number] | undefined;
    readonly startNum: number | undefined;
    readonly endNum: number | undefined;
    readonly startDate: string | undefined;
    readonly endDate: string | undefined;
    readonly groupInterval: number | undefined;
}

/**
 * 透视缓存字段分组（ECMA-376 Part 1 §18.10.1.30）。
 * @public
 */
export interface PivotFieldGroup {
    /** 父字段索引。 */
    readonly par: number | undefined;
    /** 基字段索引。 */
    readonly base: number | undefined;
    readonly rangePr: PivotRangePr | undefined;
    /** x 按基字段共享项的顺序排列，v 是从零开始的分组项索引。 */
    readonly discretePr:
        | { readonly count: number | undefined; readonly x: readonly { readonly v: number }[] }
        | undefined;
    readonly groupItems:
        | { readonly count: number | undefined; readonly items: readonly PivotSharedItem[] }
        | undefined;
}

// 仅比较四位公元年份且时区信息对等的日期。秒以下单独比较，避免毫秒截断。
function checkDateOrder(start: string, end: string, path: string) {
    const pattern = /^(\d{4}-.+T\d\d:\d\d:\d\d)(?:\.(\d+))?(Z|[+-]\d\d:\d\d)?$/;
    const a = pattern.exec(start);
    const b = pattern.exec(end);
    if (!a || !b || Boolean(a[3]) !== Boolean(b[3])) return;
    // 两端均无时区时使用同一基准，避免引入宿主的时区和夏令时。
    const from = Date.parse(a[1] + (a[3] ?? 'Z'));
    const to = Date.parse(b[1] + (b[3] ?? 'Z'));
    const fraction = (value: string | undefined) => (value ?? '').replace(/0+$/, '');
    if (from > to || (from === to && fraction(a[2]) >= fraction(b[2])))
        throw invalid(path, 'Expected startDate < endDate on <rangePr>');
}

function readRangePr(r: XmlReader, tag: XmlStartTag, path: string): PivotRangePr {
    const attr = optionalAttr(tag, path);
    const groupBy = attr('groupBy', (raw) => GROUP_BY.find((unit) => unit === raw));
    const groupInterval = attr('groupInterval', parseXmlDouble);
    const startNum = attr('startNum', parseXmlDouble);
    const endNum = attr('endNum', parseXmlDouble);
    const startDate = attr('startDate', dateTime);
    const endDate = attr('endDate', dateTime);
    // [MS-OI29500] §2.1.791。默认单位只用于检查，返回值仍保留省略状态。
    const calendar = (groupBy ?? 'range') !== 'range';
    if (
        groupInterval !== undefined &&
        (groupInterval <= 0 ||
            (calendar && (!Number.isInteger(groupInterval) || groupInterval >= 32768)))
    ) {
        throw invalid(path, 'Invalid groupInterval on <rangePr>');
    }
    if (startNum !== undefined && endNum !== undefined && startNum >= endNum)
        throw invalid(path, 'Expected startNum < endNum on <rangePr>');
    if (startDate !== undefined && endDate !== undefined) checkDateOrder(startDate, endDate, path);
    const hasDates = startDate !== undefined || endDate !== undefined;
    if (hasDates && (startNum !== undefined || endNum !== undefined))
        throw invalid(path, 'Mixed numeric and date bounds on <rangePr>');
    if (calendar && !hasDates) throw invalid(path, 'Missing date bound on <rangePr>');
    readLeaf(r, tag, path);
    return {
        autoStart: attr('autoStart', parseXmlBoolean),
        autoEnd: attr('autoEnd', parseXmlBoolean),
        groupBy,
        startNum,
        endNum,
        startDate,
        endDate,
        groupInterval,
    };
}

function readDiscretePr(r: XmlReader, tag: XmlStartTag, path: string) {
    const count = optionalAttr(tag, path)('count', parseUnsignedInt);
    const x: { v: number }[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'x') throw invalid(path, 'Expected <x> in <discretePr>');
        const v = optionalAttr(child, path)('v', parseUnsignedInt);
        if (v === undefined) throw invalid(path, 'Missing v on <x>');
        readLeaf(r, child, path);
        x.push({ v });
    });
    if (!x.length) throw invalid(path, 'Empty <discretePr>');
    return { count, x };
}

function readGroupItems(r: XmlReader, tag: XmlStartTag, path: string) {
    const count = optionalAttr(tag, path)('count', parseUnsignedInt);
    const items: PivotSharedItem[] = [];
    r.readChildren((child) => {
        if (isSpreadsheetNs(child.namespace))
            items.push(readPivotItem(r, child, path, 'INVALID_PIVOT_CACHE_DEFINITION'));
    });
    if (!items.length) throw invalid(path, 'Empty <groupItems>');
    return { count, items };
}

export function readFieldGroup(r: XmlReader, tag: XmlStartTag, path: string): PivotFieldGroup {
    const attr = optionalAttr(tag, path);
    const par = attr('par', parseUnsignedInt);
    const base = attr('base', parseUnsignedInt);
    let rangePr: PivotRangePr | undefined;
    let discretePr: PivotFieldGroup['discretePr'];
    let groupItems: PivotFieldGroup['groupItems'];
    // [MS-OI29500] §2.1.757。范围和离散分组互斥，均要求后续有分组项。
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (groupItems) throw invalid(path, `Unexpected <${child.name}> after <groupItems>`);
        if (child.name === 'groupItems') groupItems = readGroupItems(r, child, path);
        else if (child.name === 'rangePr' && !rangePr && !discretePr) {
            rangePr = readRangePr(r, child, path);
            if (par !== undefined && (rangePr.groupBy ?? 'range') === 'range')
                throw invalid(path, 'Unexpected par on numeric <fieldGroup>');
        } else if (child.name === 'discretePr' && !rangePr && !discretePr)
            discretePr = readDiscretePr(r, child, path);
        else throw invalid(path, `Unexpected <${child.name}> in <fieldGroup>`);
    });
    if ((rangePr || discretePr) && !groupItems)
        throw invalid(path, 'Missing <groupItems> in <fieldGroup>');
    return { par, base, rangePr, discretePr, groupItems };
}
