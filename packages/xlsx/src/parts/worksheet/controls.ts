import { DrawingMlError } from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    SPREADSHEET_STRICT_NS,
    getRelTagAttr,
    isSpreadsheetNs,
    isSpreadsheetTag,
} from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type DrawingMarker, XDR_NS, XDR_STRICT_NS, readMarker } from '../shared/drawing-marker.js';

const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const MAX_DEPTH = 32;

/**
 * 工作表中的对象锚点。端点保留实际命名空间，以区分 Schema 与 Excel 写法。
 * @public
 */
export interface WorksheetObjectAnchor {
    readonly moveWithCells: boolean | undefined;
    readonly sizeWithCells: boolean | undefined;
    readonly zOrder: number | undefined;
    readonly from: DrawingMarker & { readonly namespace: string };
    readonly to: DrawingMarker & { readonly namespace: string };
}

/**
 * 工作表中直接声明的控件属性（§18.3.1.20）。
 * @public
 */
export interface WorksheetControlPr {
    readonly locked: boolean | undefined;
    readonly defaultSize: boolean | undefined;
    readonly print: boolean | undefined;
    readonly disabled: boolean | undefined;
    readonly recalcAlways: boolean | undefined;
    readonly uiObject: boolean | undefined;
    readonly autoFill: boolean | undefined;
    readonly autoLine: boolean | undefined;
    readonly autoPict: boolean | undefined;
    readonly macro: string | undefined;
    readonly altText: string | undefined;
    readonly linkedCell: string | undefined;
    readonly listFillRange: string | undefined;
    readonly cf: string | undefined;
    /** controlPr 自身的关系 ID，与外层 control 的声明独立。 */
    readonly rId: string | undefined;
    readonly anchor: WorksheetObjectAnchor;
}

/**
 * 工作表嵌入控件引用（§18.3.1.19）。
 * @public
 */
export interface WorksheetControl {
    readonly type: 'control';
    readonly shapeId: number;
    readonly rId: string;
    readonly name: string | undefined;
    readonly controlPr: WorksheetControlPr | undefined;
}

/**
 * 覆盖控件列表或单个控件位置的兼容性分支。保留 Requires 原文及前缀绑定，不选择活动分支。
 * @public
 */
export interface WorksheetControlAlternateContent {
    readonly type: 'alternateContent';
    readonly scope: 'controls' | 'control';
    readonly choices: readonly {
        readonly requires: string;
        /** 按 Requires 中的前缀顺序保留各自绑定的命名空间 URI。 */
        readonly requiresNamespaces: readonly string[];
        readonly controls: readonly WorksheetControlEntry[];
    }[];
    readonly fallback: { readonly controls: readonly WorksheetControlEntry[] } | undefined;
}

/**
 * 工作表控件或包裹控件声明的兼容性分支。
 * @public
 */
export type WorksheetControlEntry = WorksheetControl | WorksheetControlAlternateContent;

function invalid(path: string, reason: string, cause?: unknown) {
    return new XlsxError('INVALID_WORKSHEET', `${reason} in ${path}`, { path, cause });
}

function attr<T>(
    tag: XmlStartTag,
    path: string,
    name: string,
    parse: (value: string) => T | undefined,
): T | undefined {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const text = trimXmlWs(raw);
    const value = text === text.trim() ? parse(text) : undefined;
    if (value === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`);
    return value;
}

function readAnchor(r: XmlReader, tag: XmlStartTag, path: string): WorksheetObjectAnchor {
    const xdr = tag.namespace === SPREADSHEET_STRICT_NS ? XDR_STRICT_NS : XDR_NS;
    const moveWithCells = attr(tag, path, 'moveWithCells', parseXmlBoolean);
    const sizeWithCells = attr(tag, path, 'sizeWithCells', parseXmlBoolean);
    const zOrder = attr(tag, path, 'z-order', parseUnsignedInt);
    let from: WorksheetObjectAnchor['from'] | undefined;
    let to: WorksheetObjectAnchor['to'] | undefined;
    r.readChildren((child) => {
        const ns = child.namespace;
        if (ns !== xdr && ns !== tag.namespace) {
            if (isSpreadsheetNs(ns) || ns === XDR_NS || ns === XDR_STRICT_NS)
                throw invalid(path, 'Inconsistent anchor namespace');
            return;
        }
        if (!ns || to || child.name !== (from ? 'to' : 'from'))
            throw invalid(path, `Unexpected <${child.name}> in <anchor>`);
        try {
            const point = {
                namespace: ns,
                ...readMarker(r, xdr, from ? 'to' : 'from', path, 'INVALID_WORKSHEET'),
            };
            if (!from) from = point;
            else to = point;
        } catch (e) {
            if (e instanceof DrawingMlError) throw invalid(path, e.message, e);
            throw e;
        }
    });
    if (!from || !to) throw invalid(path, 'Missing <from> or <to> in <anchor>');
    return { moveWithCells, sizeWithCells, zOrder, from, to };
}

function readControlPr(r: XmlReader, tag: XmlStartTag, path: string): WorksheetControlPr {
    const bool = (name: string) => attr(tag, path, name, parseXmlBoolean);
    const text = (name: string) => {
        const raw = tag.attr(name);
        return raw === undefined ? undefined : decodeXstring(raw);
    };
    const rId = getRelTagAttr(tag, 'id');
    if (rId !== undefined && !trimXmlWs(rId)) throw invalid(path, 'Empty r:id on <controlPr>');
    const attrs = {
        locked: bool('locked'),
        defaultSize: bool('defaultSize'),
        print: bool('print'),
        disabled: bool('disabled'),
        recalcAlways: bool('recalcAlways'),
        uiObject: bool('uiObject'),
        autoFill: bool('autoFill'),
        autoLine: bool('autoLine'),
        autoPict: bool('autoPict'),
        macro: text('macro'),
        altText: text('altText'),
        linkedCell: text('linkedCell'),
        listFillRange: text('listFillRange'),
        cf: text('cf'),
        rId,
    };
    let anchor: WorksheetObjectAnchor | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'anchor' || anchor)
            throw invalid(path, `Unexpected <${child.name}> in <controlPr>`);
        anchor = readAnchor(r, child, path);
    });
    if (!anchor) throw invalid(path, 'Missing <anchor> in <controlPr>');
    return { ...attrs, anchor };
}

function readControl(r: XmlReader, tag: XmlStartTag, path: string): WorksheetControl {
    const shapeId = attr(tag, path, 'shapeId', parseUnsignedInt);
    const name = tag.attr('name');
    const rId = getRelTagAttr(tag, 'id');
    // [MS-OI29500] §2.1.603。name 是 xsd:string，保留字面转义序列。
    if (shapeId === undefined || shapeId < 1 || shapeId > 67098623)
        throw invalid(path, 'Missing or invalid shapeId on <control>');
    if (name !== undefined && (name.length > 64 || Array.from(name).length > 32))
        throw invalid(path, 'Control name exceeds 32 characters');
    if (!rId || !trimXmlWs(rId)) throw invalid(path, 'Missing or empty r:id on <control>');
    let controlPr: WorksheetControlPr | undefined;
    r.readChildren((child) => {
        if (!isSpreadsheetNs(child.namespace)) return;
        if (child.name !== 'controlPr' || controlPr)
            throw invalid(path, `Unexpected <${child.name}> in <control>`);
        controlPr = readControlPr(r, child, path);
    });
    return { type: 'control', shapeId, name, rId, controlPr };
}

export function isAlternateContent(tag: XmlStartTag): boolean {
    return tag.namespace === MC && tag.name === 'AlternateContent';
}

type Scope = WorksheetControlAlternateContent['scope'];

// 同一位置的互斥分支不共享名称集合，也不将声明数相加。
function readEntries(
    r: XmlReader,
    path: string,
    scope: Scope,
    depth: number,
): WorksheetControlEntry[] {
    const entries: WorksheetControlEntry[] = [];
    const names = new Set<string>();
    let hasList = false;
    let count = 0;
    r.readChildren((child) => {
        if (isAlternateContent(child)) {
            const alt = readControlAlternatives(r, child, path, scope, depth + 1);
            if (alt) entries.push(alt);
        } else if (scope === 'controls') {
            if (!isSpreadsheetTag(child, 'controls')) return;
            if (hasList) throw invalid(path, 'Duplicate <controls> in compatibility branch');
            hasList = true;
            for (const entry of readControls(r, path, depth)) entries.push(entry);
        } else if (isSpreadsheetNs(child.namespace)) {
            if (child.name !== 'control')
                throw invalid(path, `Unexpected <${child.name}> in <controls>`);
            // [MS-OI29500] §2.1.605 对同一列表内直接声明的数量设限。
            count++;
            if (count > 65535) throw invalid(path, 'Too many control elements');
            const item = readControl(r, child, path);
            if (item.name !== undefined) {
                if (names.has(item.name)) throw invalid(path, 'Duplicate control name');
                names.add(item.name);
            }
            entries.push(item);
        }
    });
    return entries;
}

export function readControls(r: XmlReader, path: string, depth = 0): WorksheetControlEntry[] {
    const entries = readEntries(r, path, 'control', depth);
    if (!entries.length) throw invalid(path, 'Missing <control> in <controls>');
    return entries;
}

function invalidAttributes(tag: XmlStartTag) {
    return tag
        .attrs()
        .some(
            (a) =>
                (!a.namespace && !(tag.name === 'Choice' && a.name === 'Requires')) ||
                (a.namespace === MC && a.name === 'Requires') ||
                (a.namespace === 'http://www.w3.org/XML/1998/namespace' &&
                    (a.name === 'lang' || a.name === 'space')),
        );
}

export function readControlAlternatives(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    scope: Scope,
    depth = 1,
): WorksheetControlAlternateContent | undefined {
    if (depth > MAX_DEPTH) throw invalid(path, 'Excessive nesting of control alternatives');
    const choices: WorksheetControlAlternateContent['choices'][number][] = [];
    let fallback: WorksheetControlAlternateContent['fallback'];
    let malformed = invalidAttributes(tag);
    let found = false;
    r.readChildren((branch) => {
        if (isSpreadsheetNs(branch.namespace)) {
            if (branch.name === 'controls' || branch.name === 'control')
                throw invalid(
                    path,
                    `Unexpected <${branch.name}> directly in <mc:AlternateContent>`,
                );
            malformed = true;
            return;
        }
        if (branch.namespace !== MC) return;
        malformed ||= invalidAttributes(branch);
        if (branch.name !== 'Choice' && branch.name !== 'Fallback') {
            malformed = true;
            return;
        }
        const controls = readEntries(r, path, scope, depth);
        found ||= controls.length > 0;
        if (branch.name === 'Choice') {
            const requires = branch.attr('Requires') ?? '';
            const prefixes = trimXmlWs(requires);
            if (fallback || !prefixes) {
                malformed = true;
                return;
            }
            const requiresNamespaces: string[] = [];
            for (const prefix of prefixes.split(/[\t\n\r ]+/)) {
                const uri = branch.resolveNamespace(prefix);
                if (prefix === 'xmlns' || prefix.includes(':') || !uri) {
                    malformed = true;
                    return;
                }
                requiresNamespaces.push(uri);
            }
            choices.push({ requires, requiresNamespaces, controls });
        } else {
            if (fallback || !choices.length) malformed = true;
            fallback = { controls };
        }
    });
    // 工作表还可能为其他功能声明 AlternateContent，仅读取包裹 controls 的分支。
    if (!found && scope === 'controls') return undefined;
    if (malformed || !choices.length)
        throw invalid(path, 'Invalid <mc:AlternateContent> for controls');
    return { type: 'alternateContent', scope, choices, fallback };
}
