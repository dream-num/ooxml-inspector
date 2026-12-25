import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, X15 } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { MC_NS } from '../shared/mce.js';
import { oneOf } from '../shared/pivot-attributes.js';
import {
    cacheBool,
    cacheInt,
    cacheUint,
    invalid,
    optionalAttr,
    readTupleLeaf,
    requiredText,
} from '../shared/pivot-cache-attributes.js';
import { children, counted, sequence } from './olap-children.js';

const code = 'INVALID_PIVOT_CACHE_DEFINITION';

/** 透视缓存的计算成员或命名集（§18.10.1.10）。mdx 与扩展中的 mdxLong 分别保留。 @public */
export interface PivotCalculatedMember {
    readonly name: string;
    readonly mdx: string;
    readonly memberName: string | undefined;
    readonly hierarchy: string | undefined;
    readonly parent: string | undefined;
    readonly solveOrder: number | undefined;
    readonly set: boolean | undefined;
    readonly extLst: readonly (
        | UnknownExtension
        | X14CalculatedMemberExtension
        | X15CalculatedMemberExtension
    )[];
}

/** x14 命名集的列头和行（[MS-XLSX] §2.6.16–21），不合并重复的成员。 @public */
export interface X14TupleSet {
    readonly rowCount: number | undefined;
    readonly columnCount: number | undefined;
    readonly headers: readonly {
        readonly uniqueName: string | undefined;
        readonly hierarchyName: string | undefined;
    }[];
    readonly rows: readonly {
        readonly rowItem: readonly {
            readonly u: string | undefined;
            readonly d: string | undefined;
        }[];
    }[];
}

/** 计算成员的 x14 扩展（[MS-XLSX] §2.6.15）。 @public */
export interface X14CalculatedMemberExtension {
    readonly type: 'x14CalculatedMember';
    readonly uri: string;
    readonly displayFolder: string | undefined;
    readonly flattenHierarchies: boolean | undefined;
    readonly dynamicSet: boolean | undefined;
    readonly hierarchizeDistinct: boolean | undefined;
    readonly mdxLong: string | undefined;
    readonly tupleSet: X14TupleSet | undefined;
}

/** 计算成员的 x15 扩展（[MS-XLSX] §2.6.93）。 @public */
export interface X15CalculatedMemberExtension {
    readonly type: 'x15CalculatedMember';
    readonly uri: string;
    readonly measureGroup: string | undefined;
    readonly numberFormat: 'default' | 'number' | 'percent' | undefined;
    readonly measure: boolean | undefined;
}

function readGrid(r: XmlReader, tag: XmlStartTag, path: string): X14TupleSet {
    const attr = optionalAttr(tag, path);
    const rowCount = attr('rowCount', cacheUint);
    const columnCount = attr('columnCount', cacheUint);
    let headers: X14TupleSet['headers'] | undefined;
    let rows: X14TupleSet['rows'] | undefined;
    const alternate = children(r, tag, path, (child) => {
        if (child.name === 'headers' && !headers && !rows) {
            const list = sequence(r, child, path, 'header', (item) => {
                const a = optionalAttr(item, path);
                readTupleLeaf(r, item, path);
                return {
                    uniqueName: a('uniqueName', decodeXstring),
                    hierarchyName: a('hierarchyName', decodeXstring),
                };
            });
            headers = list.items;
        } else if (child.name === 'rows' && !rows) {
            const list = sequence(r, child, path, 'row', (row) => {
                const cols = sequence(r, row, path, 'rowItem', (item) => {
                    const a = optionalAttr(item, path);
                    readTupleLeaf(r, item, path);
                    return { u: a('u', decodeXstring), d: a('d', decodeXstring) };
                });
                return { rowItem: cols.items };
            });
            rows = list.items;
        } else throw invalid(path, `Unexpected <${child.name}> in <tupleSet>`);
    });
    if ((!headers || !rows) && !alternate)
        throw invalid(path, 'Expected <headers> and <rows> in <tupleSet>');
    return { rowCount, columnCount, headers: headers ?? [], rows: rows ?? [] };
}

function readX14(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    uri: string,
): X14CalculatedMemberExtension {
    const attr = optionalAttr(tag, path);
    const displayFolder = attr('displayFolder', decodeXstring);
    const flattenHierarchies = attr('flattenHierarchies', cacheBool);
    const dynamicSet = attr('dynamicSet', cacheBool);
    const hierarchizeDistinct = attr('hierarchizeDistinct', cacheBool);
    const mdxLong = attr('mdxLong', decodeXstring);
    let tupleSet: X14TupleSet | undefined;
    children(r, tag, path, (child) => {
        if (child.name !== 'tupleSet' || tupleSet)
            throw invalid(path, 'Expected at most one <tupleSet>');
        tupleSet = readGrid(r, child, path);
    });
    return {
        type: 'x14CalculatedMember',
        uri,
        displayFolder,
        flattenHierarchies,
        dynamicSet,
        hierarchizeDistinct,
        mdxLong,
        tupleSet,
    };
}

const numberFormat = oneOf('default', 'number', 'percent');
function readX15(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    uri: string,
): X15CalculatedMemberExtension {
    const attr = optionalAttr(tag, path);
    readTupleLeaf(r, tag, path);
    return {
        type: 'x15CalculatedMember',
        uri,
        measureGroup: attr('measureGroup', decodeXstring),
        numberFormat: attr('numberFormat', numberFormat),
        measure: attr('measure', cacheBool),
    };
}

function readMember(r: XmlReader, tag: XmlStartTag, path: string): PivotCalculatedMember {
    const name = requiredText(tag, 'name', path);
    const mdx = requiredText(tag, 'mdx', path);
    const attr = optionalAttr(tag, path);
    const memberName = attr('memberName', decodeXstring);
    const hierarchy = attr('hierarchy', decodeXstring);
    const parent = attr('parent', decodeXstring);
    const solveOrder = attr('solveOrder', cacheInt);
    const set = attr('set', cacheBool);
    let extLst: PivotCalculatedMember['extLst'] | undefined;
    children(r, tag, path, (child) => {
        if (child.name !== 'extLst' || extLst)
            throw invalid(path, `Unexpected <${child.name}> in <calculatedMember>`);
        extLst = readExtLst<X14CalculatedMemberExtension | X15CalculatedMemberExtension>(
            r,
            (ns) => ns === tag.namespace,
            code,
            path,
            (reader, _ext, uri) => {
                if (uri === undefined) return;
                const id = uri.toUpperCase();
                let namespace: string;
                if (id === '{0C70D0D5-359C-4A49-802D-23BBF952B5CE}') namespace = X14;
                else if (id === '{57DEB092-E4DC-418E-9C9A-C0C97F8552CB}') namespace = X15;
                else return;
                let result: X14CalculatedMemberExtension | X15CalculatedMemberExtension | undefined;
                let alternate = false;
                reader.readChildren((t) => {
                    if (t.namespace === MC_NS && t.name === 'AlternateContent') {
                        alternate = true;
                        return;
                    }
                    if (result || t.name !== 'calculatedMember' || t.namespace !== namespace)
                        throw invalid(path, 'Unexpected calculated member extension payload');
                    result =
                        namespace === X14
                            ? readX14(reader, t, path, uri)
                            : readX15(reader, t, path, uri);
                });
                if (result) return result;
                if (alternate) return null;
                throw invalid(path, 'Missing calculated member extension payload');
            },
        );
    });
    return { name, mdx, memberName, hierarchy, parent, solveOrder, set, extLst: extLst ?? [] };
}

export function readCalculatedMembers(r: XmlReader, tag: XmlStartTag, path: string) {
    return counted(r, tag, path, 'calculatedMember', (child) => readMember(r, child, path));
}
