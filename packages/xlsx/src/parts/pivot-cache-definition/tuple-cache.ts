import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { decodeXstring } from '../../common/text.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { oneOf, required } from '../shared/pivot-attributes.js';
import {
    cacheBool,
    cacheInt,
    cacheUint,
    invalid,
    optionalAttr,
    readTupleLeaf,
    requiredText,
} from '../shared/pivot-cache-attributes.js';
import {
    type PivotSharedItem,
    type PivotSharedItemFormatting,
    readPivotItem,
    readTuples,
} from '../shared/pivot-item.js';
import { children, counted } from './olap-children.js';

const code = 'INVALID_PIVOT_CACHE_DEFINITION';

/** 元组缓存条目（§18.10.1.28）。与共享项共用值、格式、元组及成员属性索引。 @public */
export type PivotTupleEntry = Extract<PivotSharedItem, { type: 'm' | 'n' | 's' | 'e' }>;

/** 元组缓存内的 OLAP 集合（§18.10.1.88），保留定义、结果计数和排序元组。 @public */
export interface PivotTupleSet {
    readonly count: number | undefined;
    readonly maxRank: number;
    readonly setDefinition: string;
    readonly sortType:
        | 'none'
        | 'ascending'
        | 'descending'
        | 'ascendingAlpha'
        | 'descendingAlpha'
        | 'ascendingNatural'
        | 'descendingNatural'
        | undefined;
    readonly queryFailed: boolean | undefined;
    readonly tpls: PivotSharedItemFormatting['tpls'];
    readonly sortByTuple: PivotSharedItemFormatting['tpls'][number] | undefined;
}

/** 透视缓存定义的元组缓存（§18.10.1.94），不执行 MDX 或查找字段、层次、成员。 @public */
export interface PivotTupleCache {
    readonly entries:
        | { readonly count: number | undefined; readonly items: readonly PivotTupleEntry[] }
        | undefined;
    readonly sets:
        | { readonly count: number | undefined; readonly items: readonly PivotTupleSet[] }
        | undefined;
    readonly queryCache:
        | {
              readonly count: number | undefined;
              readonly items: readonly {
                  readonly mdx: string;
                  readonly tpls: PivotSharedItemFormatting['tpls'][number] | undefined;
              }[];
          }
        | undefined;
    readonly serverFormats:
        | {
              readonly count: number | undefined;
              readonly items: readonly {
                  readonly culture: string | undefined;
                  readonly format: string | undefined;
              }[];
          }
        | undefined;
    readonly extLst: readonly UnknownExtension[];
}

const sortType = oneOf(
    'none',
    'ascending',
    'descending',
    'ascendingAlpha',
    'descendingAlpha',
    'ascendingNatural',
    'descendingNatural',
);

function readSet(r: XmlReader, tag: XmlStartTag, path: string): PivotTupleSet {
    const attr = optionalAttr(tag, path);
    const tpls: PivotTupleSet['tpls'][number][] = [];
    let sortByTuple: PivotTupleSet['sortByTuple'];
    children(r, tag, path, (child) => {
        if (child.name === 'tpls' && !sortByTuple)
            tpls.push(readTuples(r, child, path, code, 'tupleCache'));
        else if (child.name === 'sortByTuple' && !sortByTuple)
            sortByTuple = readTuples(r, child, path, code, 'tupleCache');
        else throw invalid(path, `Unexpected <${child.name}> in <set>`);
    });
    return {
        count: attr('count', cacheUint),
        maxRank: required(tag, path, 'maxRank', cacheInt, code),
        setDefinition: requiredText(tag, 'setDefinition', path),
        sortType: attr('sortType', sortType),
        queryFailed: attr('queryFailed', cacheBool),
        tpls,
        sortByTuple,
    };
}

function readQuery(r: XmlReader, tag: XmlStartTag, path: string) {
    const mdx = requiredText(tag, 'mdx', path);
    let tpls: PivotSharedItemFormatting['tpls'][number] | undefined;
    children(r, tag, path, (child) => {
        if (child.name !== 'tpls' || tpls)
            throw invalid(path, 'Expected at most one <tpls> in <query>');
        tpls = readTuples(r, child, path, code, 'tupleCache');
    });
    return { mdx, tpls };
}

function readFormat(r: XmlReader, tag: XmlStartTag, path: string) {
    const attr = optionalAttr(tag, path);
    const culture = attr('culture', decodeXstring);
    const format = attr('format', decodeXstring);
    if (culture !== undefined && format !== undefined)
        throw invalid(path, 'Conflicting culture and format on <serverFormat>');
    readTupleLeaf(r, tag, path);
    return { culture, format };
}

const order = ['entries', 'sets', 'queryCache', 'serverFormats', 'extLst'];
export function readTupleCache(r: XmlReader, tag: XmlStartTag, path: string): PivotTupleCache {
    let entries: PivotTupleCache['entries'];
    let sets: PivotTupleCache['sets'];
    let queryCache: PivotTupleCache['queryCache'];
    let serverFormats: PivotTupleCache['serverFormats'];
    let extLst: PivotTupleCache['extLst'] = [];
    let last = -1;
    children(r, tag, path, (child) => {
        const index = order.indexOf(child.name);
        if (index <= last) throw invalid(path, `Unexpected <${child.name}> in <tupleCache>`);
        last = index;
        switch (child.name) {
            case 'entries':
                entries = counted(r, child, path, undefined, (item): PivotTupleEntry => {
                    const value = readPivotItem(r, item, path, code, 'tupleCache');
                    if (value.type === 'b' || value.type === 'd')
                        throw invalid(path, `Unexpected <${item.name}> in <entries>`);
                    return value;
                });
                break;
            case 'sets':
                sets = counted(r, child, path, 'set', (item) => readSet(r, item, path));
                break;
            case 'queryCache':
                queryCache = counted(r, child, path, 'query', (item) => readQuery(r, item, path));
                break;
            case 'serverFormats':
                serverFormats = counted(
                    r,
                    child,
                    path,
                    'serverFormat',
                    (item) => readFormat(r, item, path),
                    true,
                );
                break;
            case 'extLst':
                extLst = readExtLst(r, (ns) => ns === tag.namespace, code, path);
                break;
        }
    });
    return { entries, sets, queryCache, serverFormats, extLst };
}
