import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { getRelTagAttr, isSpreadsheetNs } from '../../common/namespace.js';
import { decodeXstring } from '../../common/text.js';
import { parseUnsignedInt, parseXmlBoolean, trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { type WorksheetObjectAnchor, readAnchor, readObjectAttr } from './object-anchor.js';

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
    readonly choices: readonly WorksheetControlAlternateContentChoice[];
    readonly fallback: WorksheetControlAlternateContentFallback | undefined;
}

/** @public */
export interface WorksheetControlAlternateContentChoice {
    readonly requires: string;
    /** 按 Requires 中的前缀顺序保留各自绑定的命名空间 URI。 */
    readonly requiresNamespaces: readonly string[];
    readonly controls: readonly WorksheetControlEntry[];
}

/** @public */
export interface WorksheetControlAlternateContentFallback {
    readonly controls: readonly WorksheetControlEntry[];
}

/**
 * 工作表控件或包裹控件声明的兼容性分支。
 * @public
 */
export type WorksheetControlEntry = WorksheetControl | WorksheetControlAlternateContent;

function invalid(path: string, reason: string, cause?: unknown) {
    return new XlsxError('INVALID_WORKSHEET', `${reason} in ${path}`, { path, cause });
}

function readControlPr(r: XmlReader, tag: XmlStartTag, path: string): WorksheetControlPr {
    const bool = (name: string) => readObjectAttr(tag, path, name, parseXmlBoolean);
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

export function readControl(r: XmlReader, tag: XmlStartTag, path: string): WorksheetControl {
    const shapeId = readObjectAttr(tag, path, 'shapeId', parseUnsignedInt);
    const name = tag.attr('name');
    const rId = getRelTagAttr(tag, 'id');
    if (shapeId === undefined) throw invalid(path, 'Missing or invalid shapeId on <control>');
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
