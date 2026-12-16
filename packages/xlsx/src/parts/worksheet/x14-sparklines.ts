import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRange } from '../../common/cell-ref.js';
import { decodeXstring } from '../../common/text.js';
import { parseXmlBoolean, parseXmlDouble } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readStyleColor } from '../styles/color.js';
import type { StyleColor } from '../styles/color.js';
import { X14, XM, invalid, parseGuid } from './x14-common.js';

const XR2 = 'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2';
const COLORS = [
    'colorSeries',
    'colorNegative',
    'colorAxis',
    'colorMarkers',
    'colorFirst',
    'colorLast',
    'colorHigh',
    'colorLow',
] as const;
const AXIS_TYPES = ['individual', 'group', 'custom'] as const;

/**
 * 工作表迷你图扩展（[MS-XLSX] §2.6.6）。组顺序取自当前文件。
 * @public
 */
export interface X14SparklineGroupsExtension {
    readonly type: 'sparklineGroups';
    readonly uri: string;
    readonly sparklineGroups: readonly X14SparklineGroup[];
}

/**
 * 迷你图组（[MS-XLSX] §2.6.7）。uid 取自 xr2:uid，f 是日期轴公式。
 * @public
 */
export interface X14SparklineGroup {
    readonly uid: string | undefined;
    readonly manualMax: number | undefined;
    readonly manualMin: number | undefined;
    readonly lineWeight: number | undefined;
    readonly type: 'line' | 'column' | 'stacked' | undefined;
    readonly displayEmptyCellsAs: 'zero' | 'span' | 'gap' | undefined;
    readonly minAxisType: 'individual' | 'group' | 'custom' | undefined;
    readonly maxAxisType: 'individual' | 'group' | 'custom' | undefined;
    readonly dateAxis: boolean | undefined;
    readonly markers: boolean | undefined;
    readonly high: boolean | undefined;
    readonly low: boolean | undefined;
    readonly first: boolean | undefined;
    readonly last: boolean | undefined;
    readonly negative: boolean | undefined;
    readonly displayXAxis: boolean | undefined;
    readonly displayHidden: boolean | undefined;
    readonly rightToLeft: boolean | undefined;
    readonly colorSeries: StyleColor | undefined;
    readonly colorNegative: StyleColor | undefined;
    readonly colorAxis: StyleColor | undefined;
    readonly colorMarkers: StyleColor | undefined;
    readonly colorFirst: StyleColor | undefined;
    readonly colorLast: StyleColor | undefined;
    readonly colorHigh: StyleColor | undefined;
    readonly colorLow: StyleColor | undefined;
    readonly f: string | undefined;
    readonly sparklines: readonly X14Sparkline[];
}

/**
 * 单条迷你图（[MS-XLSX] §2.6.9）。f 是数据源公式，sqref 是当前工作表的单格目标。
 * @public
 */
export interface X14Sparkline {
    readonly f: string | undefined;
    readonly sqref: XmSqref;
}

/**
 * `xm:sqref`（[MS-XLSX] §2.6.147 CT_Sqref）。text 保留引用原文，省略的属性为 undefined。
 * @public
 */
export interface XmSqref {
    readonly text: string;
    readonly edited: boolean | undefined;
    readonly split: boolean | undefined;
    readonly adjusted: boolean | undefined;
    readonly adjust: boolean | undefined;
}

export function readX14SparklineGroups(
    r: XmlReader,
    uri: string,
    path: string,
): X14SparklineGroupsExtension {
    const sparklineGroups: X14SparklineGroup[] = [];
    const uids = new Set<string>();
    r.readChildren((tag) => {
        if (tag.namespace !== X14 || tag.name !== 'sparklineGroup')
            throw invalid(path, 'Expected x14:sparklineGroup');
        const group = readGroup(r, tag, path);
        if (group.uid !== undefined) {
            if (uids.has(group.uid))
                throw invalid(path, 'Duplicate xr2:uid in x14:sparklineGroups');
            uids.add(group.uid);
        }
        sparklineGroups.push(group);
    });
    if (!sparklineGroups.length) throw invalid(path, 'Empty x14:sparklineGroups');
    if (uids.size && uids.size !== sparklineGroups.length)
        throw invalid(path, 'Missing xr2:uid in x14:sparklineGroups');
    return { type: 'sparklineGroups', uri, sparklineGroups };
}

function readGroupAttributes(tag: XmlStartTag, path: string) {
    function optional<T>(name: string, parse: (raw: string) => T | undefined) {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const value = parse(raw);
        if (value === undefined) throw invalid(path, `Invalid ${name} on x14:sparklineGroup`);
        return value;
    }
    function choice<const T extends string>(name: string, choices: readonly T[]) {
        return optional(name, (raw) => choices.find((value) => value === raw));
    }
    const rawUid = tag.attr('uid', XR2);
    const minAxisType = choice('minAxisType', AXIS_TYPES);
    const maxAxisType = choice('maxAxisType', AXIS_TYPES);
    const manualMin = optional('manualMin', parseXmlDouble);
    const manualMax = optional('manualMax', parseXmlDouble);
    const lineWeight = optional('lineWeight', parseXmlDouble);
    if (manualMin !== undefined && minAxisType !== 'custom')
        throw invalid(path, 'manualMin requires custom minAxisType');
    if (manualMax !== undefined && maxAxisType !== 'custom')
        throw invalid(path, 'manualMax requires custom maxAxisType');
    if (lineWeight !== undefined && (lineWeight < 0 || lineWeight > 1584))
        throw invalid(path, 'Invalid sparkline lineWeight');
    return {
        uid: rawUid === undefined ? undefined : parseGuid(rawUid, path, 'xr2:uid'),
        type: choice('type', ['line', 'column', 'stacked']),
        displayEmptyCellsAs: choice('displayEmptyCellsAs', ['zero', 'span', 'gap']),
        minAxisType,
        maxAxisType,
        manualMin,
        manualMax,
        lineWeight,
        dateAxis: optional('dateAxis', parseXmlBoolean),
        markers: optional('markers', parseXmlBoolean),
        high: optional('high', parseXmlBoolean),
        low: optional('low', parseXmlBoolean),
        first: optional('first', parseXmlBoolean),
        last: optional('last', parseXmlBoolean),
        negative: optional('negative', parseXmlBoolean),
        displayXAxis: optional('displayXAxis', parseXmlBoolean),
        displayHidden: optional('displayHidden', parseXmlBoolean),
        rightToLeft: optional('rightToLeft', parseXmlBoolean),
    };
}

function readGroup(r: XmlReader, tag: XmlStartTag, path: string): X14SparklineGroup {
    const attrs = readGroupAttributes(tag, path);
    const colors: Record<(typeof COLORS)[number], StyleColor | undefined> = {
        colorSeries: undefined,
        colorNegative: undefined,
        colorAxis: undefined,
        colorMarkers: undefined,
        colorFirst: undefined,
        colorLast: undefined,
        colorHigh: undefined,
        colorLow: undefined,
    };
    let lastColor = -1;
    let f: string | undefined;
    let sparklines: X14Sparkline[] | undefined;
    r.readChildren((child) => {
        if (sparklines) throw invalid(path, 'Unexpected element after x14:sparklines');
        if (child.namespace === X14 && child.name === 'sparklines') {
            sparklines = readSparklines(r, path);
        } else if (child.namespace === XM && child.name === 'f' && f === undefined) {
            f = decodeXstring(r.readText());
        } else {
            const index = COLORS.findIndex((name) => name === child.name);
            const key = COLORS[index];
            if (child.namespace !== X14 || !key || index <= lastColor || f !== undefined) {
                throw invalid(
                    path,
                    `Unexpected or out-of-order <${child.name}> in x14:sparklineGroup`,
                );
            }
            if (child.attr('auto') !== undefined) throw invalid(path, `Unexpected auto on ${key}`);
            colors[key] = readStyleColor(child, path, 'INVALID_WORKSHEET');
            lastColor = index;
        }
    });
    if (!sparklines) throw invalid(path, 'Missing x14:sparklines');
    return { ...attrs, ...colors, f, sparklines };
}

function readSparklines(r: XmlReader, path: string) {
    const sparklines: X14Sparkline[] = [];
    r.readChildren((tag) => {
        if (tag.namespace !== X14 || tag.name !== 'sparkline')
            throw invalid(path, 'Expected x14:sparkline');
        let f: string | undefined;
        let sqref: XmSqref | undefined;
        r.readChildren((child) => {
            if (child.namespace !== XM || sqref !== undefined)
                throw invalid(path, 'Unexpected child in x14:sparkline');
            if (child.name === 'f' && f === undefined) f = decodeXstring(r.readText());
            else if (child.name === 'sqref') sqref = readSparklineTarget(r, child, path);
            else throw invalid(path, `Unexpected <${child.name}> in x14:sparkline`);
        });
        if (sqref === undefined) throw invalid(path, 'Missing xm:sqref in x14:sparkline');
        sparklines.push({ f, sqref });
    });
    if (!sparklines.length) throw invalid(path, 'Empty x14:sparklines');
    return sparklines;
}

function readSparklineTarget(r: XmlReader, tag: XmlStartTag, path: string): XmSqref {
    function flag(name: string) {
        const raw = tag.attr(name);
        if (raw === undefined) return undefined;
        const value = parseXmlBoolean(raw);
        if (value === undefined) throw invalid(path, `Invalid ${name} on xm:sqref`);
        return value;
    }
    const edited = flag('edited');
    const split = flag('split');
    const adjusted = flag('adjusted');
    const adjust = flag('adjust');
    if (adjusted && !adjust) throw invalid(path, 'Adjusted xm:sqref requires adjust="true"');

    const text = r.readText();
    const range = parseCellRange(text.trim());
    if (!range || range.startRow !== range.endRow || range.startCol !== range.endCol) {
        throw new XlsxError('INVALID_CELL_REF', `Expected single sparkline target in ${path}`, {
            path,
            cellRef: text,
        });
    }
    return { text, edited, split, adjusted, adjust };
}
