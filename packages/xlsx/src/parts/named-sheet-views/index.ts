import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { X14, isSpreadsheetNs } from '../../common/namespace.js';
import { PartParseContext, createXmlPartBase } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { MC_NS } from '../shared/mce.js';
import { type Dxf, readDxf } from '../styles/dxfs.js';
import {
    type FilterColumn,
    readFilterColumn,
    readSortCondition,
} from '../worksheet/auto-filter.js';
import { X14_ICON_SET_TYPES } from '../worksheet/x14-conditional-formatting.js';
import type {
    NamedSheetView,
    NamedSheetViewsPart,
    NsvColumnFilter,
    NsvFilter,
    NsvSortCondition,
    NsvSortRule,
    NsvSortRules,
} from './model.js';

const NS = 'http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews';
const code = 'INVALID_NAMED_SHEET_VIEWS';
const guid = /^\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}$/;

class ViewReader {
    readonly r: XmlReader;
    constructor(
        source: XmlReader,
        readonly ctx: PartParseContext,
    ) {
        // 根属于扩展命名空间。筛选、格式和扩展共用首次遇到的 SpreadsheetML 版本。
        let smlNs: string | undefined;
        this.r = {
            readChildren: (visit) =>
                source.readChildren((tag) => {
                    if (isSpreadsheetNs(tag.namespace)) {
                        smlNs ??= tag.namespace;
                        if (tag.namespace !== smlNs) this.invalid('Mixed SpreadsheetML namespaces');
                    }
                    visit(tag);
                }),
            readRoot: () => source.readRoot(),
            readText: () => source.readText(),
            readSimpleText: () => source.readSimpleText(),
            collectText: () => source.collectText(),
            readNode: () => source.readNode(),
            skipElement: () => source.skipElement(),
        };
    }
    invalid(reason: string): never {
        throw new XlsxError(code, `${reason} in ${this.ctx.path}`, { path: this.ctx.path });
    }
    required(tag: XmlStartTag, key: string) {
        return tag.attr(key) ?? this.invalid(`Missing ${key} on <${tag.name}>`);
    }
    id(tag: XmlStartTag, key: string) {
        const value = trimXmlWs(this.required(tag, key));
        if (!guid.test(value)) this.invalid(`Invalid ${key} on <${tag.name}>`);
        return value;
    }
    optional<T>(tag: XmlStartTag, key: string, parse: (raw: string) => T | undefined) {
        const raw = tag.attr(key);
        if (raw === undefined) return;
        const value = trimXmlWs(raw);
        const parsed = value.trim() === value ? parse(value) : undefined;
        return parsed ?? this.invalid(`Invalid ${key} on <${tag.name}>`);
    }
    column(tag: XmlStartTag) {
        return {
            colId: this.optional(tag, 'colId', parseUnsignedInt) ?? this.invalid('Missing colId'),
            id: tag.attr('id') === undefined ? undefined : this.id(tag, 'id'),
        };
    }
    unexpected(tag: XmlStartTag): never {
        return this.invalid(`Unexpected <${tag.name}>`);
    }
    children(visit: (child: XmlStartTag) => void, onAlternate?: () => void) {
        this.r.readChildren((child) => {
            if (child.namespace === NS) visit(child);
            else if (child.namespace === MC_NS && child.name === 'AlternateContent')
                onAlternate?.();
            else if (isSpreadsheetNs(child.namespace) || child.namespace === X14)
                this.unexpected(child);
        });
    }
    withExtensions(visit: (child: XmlStartTag) => void, onAlternate?: () => void) {
        let extensions: readonly UnknownExtension[] | undefined;
        this.children((child) => {
            if (extensions) this.unexpected(child);
            if (child.name === 'extLst')
                extensions = readExtLst(this.r, isSpreadsheetNs, code, this.ctx.path);
            else visit(child);
        }, onAlternate);
        return extensions ?? [];
    }
    dxf(): Dxf {
        try {
            return readDxf(this.r, this.ctx.path, 'namedSheetView', undefined, this.ctx);
        } catch (cause) {
            if (!(cause instanceof XlsxError) || cause.code !== 'INVALID_STYLES') throw cause;
            throw new XlsxError(code, `Invalid named sheet view dxf: ${cause.message}`, {
                path: this.ctx.path,
                cause,
            });
        }
    }
}

function readColumn(reader: ViewReader, tag: XmlStartTag): NsvColumnFilter {
    const attrs = reader.column(tag);
    let dxf: Dxf | undefined;
    const filters: FilterColumn[] = [];
    let mayHideFormat = false;
    let mayHideColor = false;
    const extLst = reader.withExtensions(
        (child) => {
            if (child.name === 'dxf' && !dxf && !filters.length) dxf = reader.dxf();
            else if (child.name === 'filter')
                filters.push(
                    readFilterColumn(reader.r, child, reader.ctx.path, code, () => {
                        mayHideColor = true;
                    }),
                );
            else reader.unexpected(child);
        },
        () => {
            // 格式只能出现在首个 filter 前。filter 内的分支只能补充条件。
            if (!filters.length) mayHideFormat = true;
            mayHideColor = true;
        },
    );
    const hasColor = filters.some((item) => item.colorFilter !== undefined);
    if (hasColor && !dxf && !mayHideFormat) reader.invalid('Missing dxf for colorFilter');
    if (dxf && !hasColor && !mayHideColor) reader.invalid('Unexpected dxf without colorFilter');
    return { ...attrs, dxf, filters, extLst };
}

function readCondition(reader: ViewReader, tag: XmlStartTag): NsvSortCondition {
    const attrs = readSortCondition(tag, reader.ctx.path, code, X14_ICON_SET_TYPES);
    if (attrs.dxfId !== undefined && attrs.sortBy !== 'cellColor' && attrs.sortBy !== 'fontColor')
        reader.invalid('Unexpected dxfId for sort mode');
    if ((attrs.iconSet !== undefined || attrs.iconId !== undefined) && attrs.sortBy !== 'icon')
        reader.invalid('Unexpected icon for sort mode');
    const key = tag.attr('richSortKey');
    reader.children((child) => reader.unexpected(child));
    return tag.name === 'sortCondition'
        ? { type: 'sortCondition', ...attrs }
        : {
              type: 'richSortCondition',
              ...attrs,
              richSortKey: key === undefined ? undefined : decodeXstring(key),
          };
}

function readRule(reader: ViewReader, tag: XmlStartTag): NsvSortRule {
    const attrs = reader.column(tag);
    let dxf: Dxf | undefined;
    let condition: NsvSortCondition | undefined;
    let mayHideFormat = false;
    let mayHideCondition = false;
    reader.children(
        (child) => {
            if (child.name === 'dxf' && !dxf && !condition) dxf = reader.dxf();
            else if (
                (child.name === 'sortCondition' || child.name === 'richSortCondition') &&
                !condition
            )
                condition = readCondition(reader, child);
            else reader.unexpected(child);
        },
        () => {
            if (!condition) mayHideFormat = true;
            mayHideCondition = true;
        },
    );
    // §2.6.213 只指明普通排序。替代分支不能改变已有条件的属性。
    if (condition?.type !== 'richSortCondition') {
        if (condition?.dxfId !== undefined && !dxf && !mayHideFormat)
            reader.invalid('Missing dxf for dxfId');
        if (dxf && condition?.dxfId === undefined && (condition || !mayHideCondition))
            reader.invalid('Unexpected dxf without dxfId');
    }
    return { ...attrs, dxf, condition };
}

function readRules(reader: ViewReader, tag: XmlStartTag): NsvSortRules {
    const sortMethod = tag.attr('sortMethod');
    if (
        sortMethod !== undefined &&
        sortMethod !== 'none' &&
        sortMethod !== 'stroke' &&
        sortMethod !== 'pinYin'
    )
        return reader.invalid('Invalid sortMethod');
    const caseSensitive = reader.optional(tag, 'caseSensitive', parseXmlBoolean);
    const rules: NsvSortRule[] = [];
    const extLst = reader.withExtensions((child) => {
        if (child.name !== 'sortRule' || rules.length >= 64) reader.unexpected(child);
        rules.push(readRule(reader, child));
    });
    return { sortMethod, caseSensitive, rules, extLst };
}

function readFilter(reader: ViewReader, tag: XmlStartTag): NsvFilter {
    const filterId = reader.id(tag, 'filterId');
    const ref = tag.attr('ref');
    const tableId = reader.optional(tag, 'tableId', parseUnsignedInt);
    let sortRules: NsvSortRules | undefined;
    const columnFilters: NsvColumnFilter[] = [];
    const extLst = reader.withExtensions((child) => {
        if (child.name === 'columnFilter' && !sortRules)
            columnFilters.push(readColumn(reader, child));
        else if (child.name === 'sortRules' && !sortRules) sortRules = readRules(reader, child);
        else reader.unexpected(child);
    });
    return { filterId, ref, tableId, columnFilters, sortRules, extLst };
}

export function parseNamedSheetViewsPart(part: Part): NamedSheetViewsPart {
    const bytes = part.bytes();
    const ctx = new PartParseContext(part.path);
    return readXmlBytes(bytes, (r) => {
        const reader = new ViewReader(r, ctx);
        const root = r.readRoot();
        if (root.namespace !== NS || root.name !== 'namedSheetViews')
            reader.invalid('Expected namedSheetViews');
        const namedSheetViews: NamedSheetView[] = [];
        const names = new Set<string>();
        const ids = new Set<string>();
        const extLst = reader.withExtensions((tag) => {
            if (tag.name !== 'namedSheetView') reader.unexpected(tag);
            const name = reader.required(tag, 'name');
            const id = reader.id(tag, 'id');
            if (names.has(name) || ids.has(id))
                reader.invalid('Duplicate namedSheetView name or id');
            names.add(name);
            ids.add(id);
            const nsvFilters: NsvFilter[] = [];
            const extensions = reader.withExtensions((child) => {
                if (child.name !== 'nsvFilter') reader.unexpected(child);
                nsvFilters.push(readFilter(reader, child));
            });
            namedSheetViews.push({ name, id, nsvFilters, extLst: extensions });
        });
        return { ...createXmlPartBase(part, bytes, ctx.diagnostics()), namedSheetViews, extLst };
    });
}
