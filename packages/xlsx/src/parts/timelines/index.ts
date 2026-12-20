import type { Part } from '@ooxml-inspector/opc';
import { type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { X14, X15, isSpreadsheetNs } from '../../common/namespace.js';
import { PartParseContext, createXmlPartBase } from '../../common/part-base.js';
import {
    isValidXmlDateTime,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../../common/xml-attr.js';
import { parsePivotFilterType } from '../pivot-table/filters.js';
import { SlicerReader } from '../shared/slicer-reader.js';
import { readAutoFilter } from '../worksheet/auto-filter.js';
import type {
    Timeline,
    TimelineCacheDefinitionPart,
    TimelinePivotFilter,
    TimelineRange,
    TimelineState,
    TimelinesPart,
} from './model.js';

// 共用词法和时区检查，另核对月份天数、扩展年份与 24 点的小数秒。
function timelineDate(value: string): string | undefined {
    if (!isValidXmlDateTime(value)) return undefined;
    const match = /^-?(\d+)-(\d\d)-(\d\d)T/.exec(value);
    if (!match?.[1] || (match[1].length > 4 && match[1].startsWith('0'))) return undefined;
    if (/T24:00:00\.0*[1-9]/.test(value)) return undefined;
    // 400 年为一周期，只需年份末四位，避免长年份转换为浮点数丢失精度。
    const year = Number(match[1].slice(-4));
    const leap = year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0);
    const month = Number(match[2]);
    const days = month === 2 ? (leap ? 29 : 28) : [4, 6, 9, 11].includes(month) ? 30 : 31;
    return Number(match[3]) <= days ? value : undefined;
}

class TimelineReader extends SlicerReader {
    children(visit: (child: XmlStartTag) => void) {
        this.r.readChildren((child) => {
            if (child.namespace === X15) visit(child);
            else if (child.namespace === X14 || isSpreadsheetNs(child.namespace))
                this.unexpected(child);
        });
    }
    unexpected(tag: XmlStartTag): never {
        return this.invalid(`Unexpected <${tag.name}>`);
    }
    leaf() {
        this.children((child) => this.unexpected(child));
    }
    string(tag: XmlStartTag, key: string) {
        return this.text(tag, key) ?? this.invalid(`Missing ${key} on <${tag.name}>`);
    }
    private scalar<T>(tag: XmlStartTag, key: string, parse: (v: string) => T | undefined) {
        return this.attr(tag, key, (raw) => {
            const v = trimXmlWs(raw);
            return v.trim() === v ? parse(v) : undefined;
        });
    }
    override uint(tag: XmlStartTag, key: string) {
        return this.scalar(tag, key, parseUnsignedInt);
    }
    override bool(tag: XmlStartTag, key: string) {
        return this.scalar(tag, key, parseXmlBoolean);
    }
    date(tag: XmlStartTag, key: string) {
        return this.scalar(tag, key, timelineDate);
    }
}

function readTimeline(reader: TimelineReader, tag: XmlStartTag): Timeline {
    const attrs = {
        name: reader.string(tag, 'name'),
        uid: reader.uid(tag),
        cache: reader.string(tag, 'cache'),
        caption: reader.text(tag, 'caption'),
        showHeader: reader.bool(tag, 'showHeader'),
        showSelectionLabel: reader.bool(tag, 'showSelectionLabel'),
        showTimeLevel: reader.bool(tag, 'showTimeLevel'),
        showHorizontalScrollbar: reader.bool(tag, 'showHorizontalScrollbar'),
        level: reader.requiredUint(tag, 'level'),
        selectionLevel: reader.requiredUint(tag, 'selectionLevel'),
        scrollPosition: reader.date(tag, 'scrollPosition'),
        style: reader.text(tag, 'style'),
    };
    let extLst: Timeline['extLst'] | undefined;
    reader.children((child) => {
        if (child.name !== 'extLst' || extLst) reader.unexpected(child);
        extLst = reader.readExtensions();
    });
    return { ...attrs, extLst: extLst ?? [] };
}

export function parseTimelinesPart(part: Part): TimelinesPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const reader = new TimelineReader(r, part.path, 'INVALID_TIMELINES');
        const root = r.readRoot();
        if (root.namespace !== X15 || root.name !== 'timelines')
            reader.invalid('Expected x15:timelines');
        const timelines: Timeline[] = [];
        const uids = new Set<string>();
        reader.children((child) => {
            if (child.name !== 'timeline') reader.unexpected(child);
            const item = readTimeline(reader, child);
            if (item.uid !== undefined) {
                if (uids.has(item.uid)) reader.invalid('Duplicate xr10:uid in x15:timelines');
                uids.add(item.uid);
            }
            timelines.push(item);
        });
        if (!timelines.length) reader.invalid('Missing x15:timeline');
        if (uids.size && uids.size !== timelines.length)
            reader.invalid('Missing xr10:uid in x15:timelines');
        return { ...createXmlPartBase(part, bytes), timelines };
    });
}

function range(reader: TimelineReader, tag: XmlStartTag): TimelineRange {
    const startDate = reader.date(tag, 'startDate') ?? reader.invalid('Missing startDate');
    const endDate = reader.date(tag, 'endDate') ?? reader.invalid('Missing endDate');
    reader.leaf();
    return { startDate, endDate };
}

function readState(reader: TimelineReader, tag: XmlStartTag): TimelineState {
    const attrs = {
        singleRangeFilterState: reader.bool(tag, 'singleRangeFilterState'),
        minimalRefreshVersion: reader.requiredUint(tag, 'minimalRefreshVersion'),
        lastRefreshVersion: reader.requiredUint(tag, 'lastRefreshVersion'),
        pivotCacheId: reader.requiredUint(tag, 'pivotCacheId'),
        filterType:
            reader.attr(tag, 'filterType', parsePivotFilterType) ??
            reader.invalid('Missing filterType'),
    };
    let selection: TimelineRange | undefined;
    let bounds: TimelineRange | undefined;
    let extLst: TimelineState['extLst'] | undefined;
    reader.children((child) => {
        if (child.name === 'selection' && !selection && !bounds) selection = range(reader, child);
        else if (child.name === 'bounds' && !bounds) bounds = range(reader, child);
        else if (child.name === 'extLst' && bounds && !extLst) extLst = reader.readExtensions();
        else reader.unexpected(child);
    });
    return {
        ...attrs,
        selection,
        bounds: bounds ?? reader.invalid('Missing x15:bounds'),
        extLst: extLst ?? [],
    };
}

function readFilter(
    reader: TimelineReader,
    tag: XmlStartTag,
    ctx: PartParseContext,
): TimelinePivotFilter {
    const attrs = {
        useWholeDay: reader.bool(tag, 'useWholeDay'),
        fld: reader.requiredUint(tag, 'fld'),
        id: reader.requiredUint(tag, 'id'),
        name: reader.text(tag, 'name'),
        description: reader.text(tag, 'description'),
    };
    let autoFilter: TimelinePivotFilter['autoFilter'];
    reader.children((child) => {
        if (child.name !== 'autoFilter' || autoFilter) reader.unexpected(child);
        autoFilter = readAutoFilter(reader.r, child, reader.path, reader.code, ctx);
    });
    return { ...attrs, autoFilter };
}

function readTables(reader: TimelineReader) {
    const tables: { tabId: number; name: string }[] = [];
    const seen = new Set<string>();
    reader.children((child) => {
        if (child.name !== 'pivotTable') reader.unexpected(child);
        const tabId = reader.requiredUint(child, 'tabId');
        const name = reader.string(child, 'name');
        const key = `${tabId}/${name}`;
        if (seen.has(key)) reader.invalid('Duplicate x15:pivotTable');
        seen.add(key);
        tables.push({ tabId, name });
        reader.leaf();
    });
    if (!tables.length) reader.invalid('Missing x15:pivotTable');
    return tables;
}

export function parseTimelineCachePart(part: Part): TimelineCacheDefinitionPart {
    const bytes = part.bytes();
    const ctx = new PartParseContext(part.path);
    return readXmlBytes(bytes, (r) => {
        const reader = new TimelineReader(r, part.path, 'INVALID_TIMELINE_CACHE');
        const root = r.readRoot();
        if (root.namespace !== X15 || root.name !== 'timelineCacheDefinition')
            reader.invalid('Expected x15:timelineCacheDefinition');
        const attrs = {
            name: reader.string(root, 'name'),
            uid: reader.uid(root),
            sourceName: reader.string(root, 'sourceName'),
        };
        let pivotTables: TimelineCacheDefinitionPart['pivotTables'] | undefined;
        let state: TimelineState | undefined;
        let timelinePivotFilter: TimelinePivotFilter | undefined;
        let extLst: TimelineCacheDefinitionPart['extLst'] | undefined;
        reader.children((child) => {
            if (child.name === 'pivotTables' && !state && !pivotTables)
                pivotTables = readTables(reader);
            else if (child.name === 'state' && !state) state = readState(reader, child);
            else if (
                child.name === 'timelinePivotFilter' &&
                state &&
                !timelinePivotFilter &&
                !extLst
            ) {
                if (['dateBetween', 'dateEqual', 'unknown'].includes(state.filterType))
                    reader.invalid(`Unexpected timelinePivotFilter for ${state.filterType}`);
                timelinePivotFilter = readFilter(reader, child, ctx);
            } else if (child.name === 'extLst' && state && !extLst)
                extLst = reader.readExtensions();
            else reader.unexpected(child);
        });
        return {
            ...createXmlPartBase(part, bytes, ctx.diagnostics()),
            ...attrs,
            pivotTables: pivotTables ?? [],
            state: state ?? reader.invalid('Missing x15:state'),
            timelinePivotFilter,
            extLst: extLst ?? [],
        };
    });
}
