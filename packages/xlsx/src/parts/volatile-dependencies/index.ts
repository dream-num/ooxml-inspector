import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import { parseCellRef } from '../../common/cell-ref.js';
import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import { type XmlPartModel, createXmlPartBase } from '../../common/part-base.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlToken } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';

const code = 'INVALID_VOLATILE_DEPENDENCIES';

/** 易失依赖类型（ST_VolDepType）。 @public */
export type VolatileDependencyType = 'realTimeData' | 'olapFunctions';

/** 主题缓存值的类型（ST_VolValueType）。 @public */
export type VolatileValueType = 'b' | 'n' | 'e' | 's';

/** 依赖该主题的单元格（`<tr>`）。 @public */
export interface VolatileTopicRef {
    /** 单格 A1 引用，保留原始大小写。 */
    readonly r: string;
    /** 工作表标识，不核对工作簿中的 sheetId。 */
    readonly s: number;
}

/** 易失依赖主题（`<tp>`）。 @public */
export interface VolatileTopic {
    /** 省略时为 undefined，不补默认值 n。 */
    readonly t: VolatileValueType | undefined;
    /** 解码后的缓存文本，不按 t 转换。 */
    readonly v: string;
    /** 按原序保留每个 `<stp>`，包括空字符串。 */
    readonly subtopics: readonly string[];
    readonly refs: readonly VolatileTopicRef[];
}

/** 按首个参数分组的主题（`<main>`）。 @public */
export interface VolatileMain {
    readonly first: string;
    readonly topics: readonly VolatileTopic[];
}

/** 同一依赖类型下的分组（`<volType>`）。 @public */
export interface VolatileType {
    readonly type: VolatileDependencyType;
    readonly mains: readonly VolatileMain[];
}

/** 工作簿易失依赖（`xl/volatileDependencies.xml`，ECMA-376 Part 1 §18.15）。 @public */
export interface VolatileDependenciesPart extends XmlPartModel {
    readonly volTypes: readonly VolatileType[];
    readonly extLst: readonly UnknownExtension[];
}

export function parseVolatileDependenciesPart(part: Part): VolatileDependenciesPart {
    const bytes = part.bytes();
    const data = readXmlBytes(bytes, (reader) => readVolTypes(reader, part.path));
    return { ...createXmlPartBase(part, bytes), ...data };
}

function readVolTypes(reader: XmlReader, path: string) {
    function invalid(reason: string): never {
        throw new XlsxError(code, `${reason} in ${path}`, { path });
    }

    const root = reader.readRoot();
    if (!isSpreadsheetTag(root, 'volTypes')) invalid('Expected SpreadsheetML root <volTypes>');

    function matchesNamespace(ns: string | undefined): boolean {
        if (ns === root.namespace) return true;
        if (isSpreadsheetNs(ns)) invalid('Mixed SpreadsheetML namespaces');
        return false;
    }

    function readList<T>(parent: XmlStartTag, name: string, read: (tag: XmlStartTag) => T): T[] {
        const items: T[] = [];
        reader.readChildren((child) => {
            if (!matchesNamespace(child.namespace)) return;
            if (child.name !== name) invalid(`Unexpected <${child.name}> in <${parent.name}>`);
            items.push(read(child));
        });
        if (!items.length) invalid(`Missing <${name}> in <${parent.name}>`);
        return items;
    }

    function readType(tag: XmlStartTag): VolatileType {
        const type = tag.attr('type');
        if (type !== 'realTimeData' && type !== 'olapFunctions')
            invalid('Missing or invalid type on <volType>');
        return { type, mains: readList(tag, 'main', readMain) };
    }

    function readMain(tag: XmlStartTag): VolatileMain {
        const first = tag.attr('first') ?? invalid('Missing first on <main>');
        return { first: decodeXstring(first), topics: readList(tag, 'tp', readTopic) };
    }

    function readText(tag: XmlStartTag): string {
        const text = reader.readSimpleText() ?? invalid(`Unexpected child in <${tag.name}>`);
        return decodeXstring(text);
    }

    function readTopic(tag: XmlStartTag): VolatileTopic {
        const t = tag.attr('t');
        if (t !== undefined && t !== 'b' && t !== 'n' && t !== 'e' && t !== 's')
            invalid('Invalid t on <tp>');
        let v: string | undefined;
        const subtopics: string[] = [];
        const refs: VolatileTopicRef[] = [];
        reader.readChildren((child) => {
            if (!matchesNamespace(child.namespace)) return;
            if (v === undefined) {
                if (child.name !== 'v') invalid('Expected <v> first in <tp>');
                v = readText(child);
            } else if (child.name === 'stp' && refs.length === 0) {
                subtopics.push(readText(child));
            } else if (child.name === 'tr') {
                refs.push(readRef(child));
            } else {
                invalid(`Unexpected <${child.name}> in <tp>`);
            }
        });
        if (v === undefined) invalid('Missing <v> in <tp>');
        if (!refs.length) invalid('Missing <tr> in <tp>');
        return { t, v, subtopics, refs };
    }

    function readRef(tag: XmlStartTag): VolatileTopicRef {
        const r = tag.attr('r') ?? invalid('Missing r on <tr>');
        if (parseCellRef(r) === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid cell ref r=${JSON.stringify(r)} on <tr> in ${path}`,
                {
                    path,
                    cellRef: r,
                },
            );
        }
        const rawS = tag.attr('s') ?? invalid('Missing s on <tr>');
        const s = parseXmlToken(rawS, parseUnsignedInt) ?? invalid('Invalid s on <tr>');
        if (reader.readSimpleText() !== '') invalid('Expected empty <tr>');
        return { r, s };
    }

    const volTypes: VolatileType[] = [];
    let extLst: readonly UnknownExtension[] | undefined;
    reader.readChildren((child) => {
        if (!matchesNamespace(child.namespace)) return;
        if (extLst !== undefined) invalid(`Unexpected <${child.name}> after <extLst>`);
        if (child.name === 'volType') volTypes.push(readType(child));
        else if (child.name === 'extLst' && volTypes.length > 0)
            extLst = readExtLst(reader, matchesNamespace, code, path);
        else invalid(`Unexpected <${child.name}> in <volTypes>`);
    });
    if (!volTypes.length) invalid('Missing <volType> in <volTypes>');
    return { volTypes, extLst: extLst ?? [] };
}
