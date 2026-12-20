import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_STRICT_NS,
} from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type WorksheetObjectAnchor, readAnchor, readObjectAttr } from './object-anchor.js';

/**
 * 工作表 OLE 对象的显示属性（§18.3.1.56）。自身的关系 ID 与外层对象分别记录。
 * @public
 */
export interface WorksheetObjectPr {
    readonly locked: boolean | undefined;
    readonly defaultSize: boolean | undefined;
    readonly print: boolean | undefined;
    readonly disabled: boolean | undefined;
    readonly uiObject: boolean | undefined;
    readonly autoFill: boolean | undefined;
    readonly autoLine: boolean | undefined;
    readonly autoPict: boolean | undefined;
    readonly macro: string | undefined;
    readonly altText: string | undefined;
    readonly dde: boolean | undefined;
    /** objectPr 自身的关系 ID。 */
    readonly rId: string | undefined;
    readonly anchor: WorksheetObjectAnchor;
}

/**
 * 工作表上的嵌入或链接对象（§18.3.1.59）。仅读取声明，不加载对象或执行链接。
 * @public
 */
export interface WorksheetOleObject {
    readonly type: 'oleObject';
    readonly shapeId: number;
    readonly progId: string | undefined;
    readonly dvAspect: 'DVASPECT_CONTENT' | 'DVASPECT_ICON' | undefined;
    readonly link: string | undefined;
    readonly oleUpdate: 'OLEUPDATE_ALWAYS' | 'OLEUPDATE_ONCALL' | undefined;
    readonly autoLoad: boolean | undefined;
    /** 对象持久化部件的关系 ID。 */
    readonly rId: string | undefined;
    /** MS-OI29500 §2.1.635 的 ObjectID。 */
    readonly objectId: string | undefined;
    /** Office 的 DrawAspect，与 dvAspect 分开保留。 */
    readonly drawAspect: 'Content' | 'Icon' | undefined;
    /** Office 的 Type，与条目判别字段 type 分开保留。 */
    readonly objectType: 'Embed' | 'Link' | undefined;
    readonly objectPr: WorksheetObjectPr | undefined;
}

/** @public */
export interface WorksheetOleObjectAlternateContentChoice {
    readonly requires: string;
    readonly requiresNamespaces: readonly string[];
    readonly oleObjects: readonly WorksheetOleObjectEntry[];
}

/** @public */
export interface WorksheetOleObjectAlternateContentFallback {
    readonly oleObjects: readonly WorksheetOleObjectEntry[];
}

/**
 * 包裹整个列表或单个对象位置的兼容性分支，未选择生效分支。
 * @public
 */
export interface WorksheetOleObjectAlternateContent {
    readonly type: 'alternateContent';
    readonly scope: 'oleObjects' | 'oleObject';
    readonly choices: readonly WorksheetOleObjectAlternateContentChoice[];
    readonly fallback: WorksheetOleObjectAlternateContentFallback | undefined;
}

/**
 * 工作表 OLE 对象或兼容性分支。
 * @public
 */
export type WorksheetOleObjectEntry = WorksheetOleObject | WorksheetOleObjectAlternateContent;

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_WORKSHEET', `${reason} in ${path}`, { path });
}

function relationship(tag: XmlStartTag, path: string) {
    const ns = tag.namespace === SPREADSHEET_STRICT_NS ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const id = tag.attr('id', ns);
    if (id !== undefined && !trimXmlWs(id)) throw invalid(path, `Empty r:id on <${tag.name}>`);
    return id;
}

function text(tag: XmlStartTag, name: string) {
    const value = tag.attr(name);
    return value === undefined ? undefined : decodeXstring(value);
}

function choice<T extends string>(
    tag: XmlStartTag,
    path: string,
    name: string,
    values: readonly T[],
) {
    const raw = tag.attr(name);
    if (raw === undefined) return undefined;
    const value = values.find((v) => v === raw);
    if (value === undefined) throw invalid(path, `Invalid ${name} on <oleObject>`);
    return value;
}

function readObjectPr(r: XmlReader, tag: XmlStartTag, path: string): WorksheetObjectPr {
    const bool = (name: string) => readObjectAttr(tag, path, name, parseXmlBoolean);
    let anchor: WorksheetObjectAnchor | undefined;
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'anchor' || anchor)
            throw invalid(path, `Unexpected <${child.name}> in <objectPr>`);
        anchor = readAnchor(r, child, path);
    });
    if (!anchor) throw invalid(path, 'Missing <anchor> in <objectPr>');
    return {
        locked: bool('locked'),
        defaultSize: bool('defaultSize'),
        print: bool('print'),
        disabled: bool('disabled'),
        uiObject: bool('uiObject'),
        autoFill: bool('autoFill'),
        autoLine: bool('autoLine'),
        autoPict: bool('autoPict'),
        macro: text(tag, 'macro'),
        altText: text(tag, 'altText'),
        dde: bool('dde'),
        rId: relationship(tag, path),
        anchor,
    };
}

export function readOleObject(r: XmlReader, tag: XmlStartTag, path: string): WorksheetOleObject {
    const shapeId = readObjectAttr(tag, path, 'shapeId', parseUnsignedInt);
    if (shapeId === undefined) throw invalid(path, 'Missing shapeId on <oleObject>');
    let objectPr: WorksheetObjectPr | undefined;
    r.readChildren((child) => {
        if (child.namespace !== tag.namespace) return;
        if (child.name !== 'objectPr' || objectPr)
            throw invalid(path, `Unexpected <${child.name}> in <oleObject>`);
        objectPr = readObjectPr(r, child, path);
    });
    return {
        type: 'oleObject',
        shapeId,
        progId: tag.attr('progId'),
        dvAspect: choice(tag, path, 'dvAspect', ['DVASPECT_CONTENT', 'DVASPECT_ICON']),
        link: text(tag, 'link'),
        oleUpdate: choice(tag, path, 'oleUpdate', ['OLEUPDATE_ALWAYS', 'OLEUPDATE_ONCALL']),
        autoLoad: readObjectAttr(tag, path, 'autoLoad', parseXmlBoolean),
        rId: relationship(tag, path),
        objectId: tag.attr('ObjectID'),
        drawAspect: choice(tag, path, 'DrawAspect', ['Content', 'Icon']),
        objectType: choice(tag, path, 'Type', ['Embed', 'Link']),
        objectPr,
    };
}
