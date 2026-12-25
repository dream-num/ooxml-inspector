import type { XmlNode, XmlReader } from '@ooxml-inspector/xml';
import { type UnknownDrawingExtension, readDrawingExtLst } from '../common/ext-lst.js';
import { DRAWINGML_CHART_NS as C } from '../common/namespace.js';
import { DrawingMlError } from '../errors.js';
import {
    type ChartMultiLvlStrData,
    type ChartNumData,
    type ChartStrData,
    readMultiLvlStrData,
    readNumData,
    readStrData,
} from './data.js';

export const FILTER_URI = '{02D57815-91ED-43CB-92C2-25804820EDAC}';
export const C15_NS = 'http://schemas.microsoft.com/office/drawing/2012/chart';

type UnknownChild = { readonly type: 'unknown'; readonly node: XmlNode };

/** 筛选引用中按声明顺序保留的扩展。sqref 不修复断开的引用。 @public */
export type ChartFilteredReferenceExtension =
    | UnknownDrawingExtension
    | {
          readonly type: 'filtering';
          readonly uri: string;
          readonly children: readonly (
              | { readonly type: 'formulaRef'; readonly sqref: string }
              | UnknownChild
          )[];
      };

interface Reference {
    readonly f: string | undefined;
    readonly extLst: readonly ChartFilteredReferenceExtension[];
}

type StrRef = {
    readonly type: 'strRef';
    readonly strRef: Reference & { readonly strCache: ChartStrData | undefined };
};
type NumRef = {
    readonly type: 'numRef';
    readonly numRef: Reference & { readonly numCache: ChartNumData | undefined };
};

/** 筛选系列的标题。保留直接文本、普通公式与扩展引用的区别。 @public */
export type ChartFilteredSerTx = StrRef | { readonly type: 'v'; readonly v: string };

/** 筛选系列的数值引用或字面量。 @public */
export type ChartFilteredValues =
    | NumRef
    | { readonly type: 'numLit'; readonly numLit: ChartNumData };

/** 筛选分类的数据源（MS-ODRAWXML §2.6.3.8）。 @public */
export type ChartFilteredCategory =
    | StrRef
    | ChartFilteredValues
    | {
          readonly type: 'multiLvlStrRef';
          readonly multiLvlStrRef: Reference & {
              readonly multiLvlStrCache: ChartMultiLvlStrData | undefined;
          };
      }
    | { readonly type: 'strLit'; readonly strLit: ChartStrData };

/** 系列的筛选扩展。多个载荷可共用一个 URI。 @public */
export interface ChartSeriesFilterExtension {
    readonly type: 'filtering';
    readonly uri: string;
    readonly children: readonly (
        | { readonly type: 'filteredSeriesTitle'; readonly tx: ChartFilteredSerTx }
        | { readonly type: 'filteredCategoryTitle'; readonly cat: ChartFilteredCategory }
        | UnknownChild
    )[];
}

function fail(path: string, reason: string): never {
    throw new DrawingMlError('INVALID_CHART', `${reason} in ${path}`, { path });
}

function single<T>(r: XmlReader, path: string, namespace: string, name: string, read: () => T): T {
    let value: T | undefined;
    r.readChildren((child) => {
        if (value !== undefined || child.namespace !== namespace || child.name !== name)
            fail(path, `Expected a single ${name}`);
        value = read();
    });
    return value === undefined ? fail(path, `Missing ${name}`) : value;
}

function referenceExtensions(r: XmlReader, path: string) {
    return readDrawingExtLst<Exclude<ChartFilteredReferenceExtension, UnknownDrawingExtension>>(
        r,
        C,
        false,
        'INVALID_CHART',
        path,
        (uri) => {
            if (uri.toUpperCase() !== FILTER_URI) return undefined;
            const children: ({ type: 'formulaRef'; sqref: string } | UnknownChild)[] = [];
            r.readChildren((t) => {
                if (t.namespace === C15_NS && t.name === 'formulaRef') {
                    children.push({
                        type: 'formulaRef',
                        sqref: single(r, path, C15_NS, 'sqref', () => r.readText()),
                    });
                } else children.push({ type: 'unknown', node: r.readNode() });
            });
            return { type: 'filtering', uri, children };
        },
    );
}

// 筛选引用可能以 extLst/formulaRef 代替 f，并把缓存放在 extLst 之后。
function reference<T>(
    r: XmlReader,
    path: string,
    cacheName: string,
    read: (r: XmlReader, ns: string, path: string) => T,
) {
    let f: string | undefined;
    let cache: T | undefined;
    let extLst: readonly ChartFilteredReferenceExtension[] | undefined;
    r.readChildren((child) => {
        if (child.namespace !== C) return;
        if (child.name === 'f' && f === undefined && cache === undefined && !extLst)
            f = r.readText();
        else if (child.name === cacheName && cache === undefined && (!extLst || f === undefined))
            cache = read(r, C, path);
        else if (child.name === 'extLst' && !extLst) extLst = referenceExtensions(r, path);
        else fail(path, `Unexpected or duplicate c:${child.name} in filtered reference`);
    });
    if (
        f === undefined &&
        !extLst?.some(
            (e) => e.type === 'filtering' && e.children.some((t) => t.type === 'formulaRef'),
        )
    )
        fail(path, 'Missing f or formulaRef in filtered reference');
    return { f, extLst: extLst ?? [], cache };
}

function strRef(r: XmlReader, path: string): StrRef {
    const { f, extLst, cache } = reference(r, path, 'strCache', readStrData);
    return { type: 'strRef', strRef: { f, extLst, strCache: cache } };
}

export function readFilteredTx(r: XmlReader, path: string): ChartFilteredSerTx {
    let tx: ChartFilteredSerTx | undefined;
    r.readChildren((child) => {
        if (child.namespace !== C) return;
        if (tx) fail(path, 'Multiple filtered title sources');
        if (child.name === 'strRef') tx = strRef(r, path);
        else if (child.name === 'v') tx = { type: 'v', v: r.readText() };
        else fail(path, `Unexpected c:${child.name} in filtered title`);
    });
    return tx ?? fail(path, 'Missing filtered title source');
}

function readNumbers(r: XmlReader, path: string, name: 'numLit' | 'numRef'): ChartFilteredValues {
    if (name === 'numLit') return { type: name, numLit: readNumData(r, C, path) };
    const { f, extLst, cache } = reference(r, path, 'numCache', readNumData);
    return { type: name, numRef: { f, extLst, numCache: cache } };
}

export function readFilteredValues(r: XmlReader, path: string): ChartFilteredValues {
    let val: ChartFilteredValues | undefined;
    r.readChildren((child) => {
        if (child.namespace !== C) return;
        if (val || (child.name !== 'numLit' && child.name !== 'numRef'))
            fail(path, 'Expected a single numeric source in filtered values');
        val = readNumbers(r, path, child.name);
    });
    return val ?? fail(path, 'Missing filtered values source');
}

export function readFilteredCategory(r: XmlReader, path: string): ChartFilteredCategory {
    let cat: ChartFilteredCategory | undefined;
    r.readChildren((child) => {
        if (child.namespace !== C) return;
        if (cat) fail(path, 'Multiple filtered category sources');
        switch (child.name) {
            case 'strRef':
                cat = strRef(r, path);
                break;
            case 'numRef':
            case 'numLit':
                cat = readNumbers(r, path, child.name);
                break;
            case 'multiLvlStrRef': {
                const { f, extLst, cache } = reference(
                    r,
                    path,
                    'multiLvlStrCache',
                    readMultiLvlStrData,
                );
                cat = {
                    type: 'multiLvlStrRef',
                    multiLvlStrRef: { f, extLst, multiLvlStrCache: cache },
                };
                break;
            }
            case 'strLit':
                cat = { type: 'strLit', strLit: readStrData(r, C, path) };
                break;
            default:
                fail(path, `Unexpected c:${child.name} in filtered category`);
        }
    });
    return cat ?? fail(path, 'Missing filtered category source');
}

export function readSeriesFilter(
    r: XmlReader,
    uri: string,
    path: string,
): ChartSeriesFilterExtension {
    const children: ChartSeriesFilterExtension['children'][number][] = [];
    r.readChildren((t) => {
        if (t.namespace === C15_NS && t.name === 'filteredSeriesTitle')
            children.push({
                type: t.name,
                tx: single(r, path, C15_NS, 'tx', () => readFilteredTx(r, path)),
            });
        else if (t.namespace === C15_NS && t.name === 'filteredCategoryTitle')
            children.push({
                type: t.name,
                cat: single(r, path, C15_NS, 'cat', () => readFilteredCategory(r, path)),
            });
        else children.push({ type: 'unknown', node: r.readNode() });
    });
    return { type: 'filtering', uri, children };
}
