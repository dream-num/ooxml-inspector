import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';

import { type XmlPartModel, createXmlPartBase } from '../../common/part-base.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

const VML = 'urn:schemas-microsoft-com:vml';
const EXCEL = 'urn:schemas-microsoft-com:office:excel';
const OBJECT_TYPES = [
    'Button',
    'Checkbox',
    'Dialog',
    'Drop',
    'Edit',
    'GBox',
    'Label',
    'LineA',
    'List',
    'Movie',
    'Note',
    'Pict',
    'Radio',
    'RectA',
    'Scroll',
    'Spin',
    'Shape',
    'Group',
    'Rect',
] as const;
const FLAGS = ['t', 'f', 'true', 'false', 'True', 'False', ''] as const;

/**
 * 工作表传统绘图部件（ECMA-376 Part 4 §8.1）。仅列出根下直接声明的 v:shape。
 * @public
 */
export interface VmlDrawingPart extends XmlPartModel {
    readonly shapes: readonly VmlShape[];
}

/**
 * VML 形状（§19.1.2.19）。style 保留属性原文，不推导位置、尺寸或可见性。
 * @public
 */
export interface VmlShape {
    readonly id: string | undefined;
    readonly style: string | undefined;
    readonly clientData: readonly VmlClientData[];
}

/**
 * 形状关联的工作表对象（§19.4.2.12）。Note 按文件顺序保留已识别的声明及重复项。
 * 其他对象仅记录 ObjectType，完整内容可查所属部件的 xmlDocument()。
 * @public
 */
export type VmlClientData =
    | { readonly objectType: 'Note'; readonly items: readonly VmlNoteItem[] }
    | { readonly objectType: Exclude<(typeof OBJECT_TYPES)[number], 'Note'> };

/**
 * 传统批注框的原始声明。行列从零开始，按无界整数校验并保留文本。
 * Anchor 保留逗号与空白。开关的空元素值为 ''，省略的元素不产生条目。
 * @public
 */
export type VmlNoteItem =
    | { readonly type: 'row' | 'column' | 'anchor'; readonly value: string }
    | {
          readonly type: 'moveWithCells' | 'sizeWithCells' | 'visible';
          readonly value: (typeof FLAGS)[number];
      };

function invalid(path: string, message: string) {
    return new XlsxError('INVALID_VML_DRAWING', `${message} in ${path}`, { path });
}

const NOTE_ITEMS = new Map<string, VmlNoteItem['type']>([
    ['Row', 'row'],
    ['Column', 'column'],
    ['Anchor', 'anchor'],
    ['MoveWithCells', 'moveWithCells'],
    ['SizeWithCells', 'sizeWithCells'],
    ['Visible', 'visible'],
]);

function readClientData(r: XmlReader, tag: XmlStartTag, path: string): VmlClientData {
    const raw = tag.attr('ObjectType');
    const objectType = OBJECT_TYPES.find((name) => name === raw);
    if (!objectType) throw invalid(path, 'Missing or invalid ObjectType on <ClientData>');
    if (objectType !== 'Note') return { objectType };

    const items: VmlNoteItem[] = [];
    r.readChildren((child) => {
        if (child.namespace !== EXCEL) return;
        const type = NOTE_ITEMS.get(child.name);
        if (!type) return;
        const value = r.readSimpleText();
        if (value === undefined) throw invalid(path, `Expected text in <${child.name}>`);
        if (type === 'anchor' || type === 'row' || type === 'column') {
            if (type !== 'anchor' && !/^[+-]?\d+$/.test(trimXmlWs(value)))
                throw invalid(path, `Invalid integer in <${child.name}>`);
            items.push({ type, value });
        } else {
            const flag = FLAGS.find((token) => token === value);
            if (flag === undefined) throw invalid(path, `Invalid flag in <${child.name}>`);
            items.push({ type, value: flag });
        }
    });
    return { objectType, items };
}

export function parseVmlDrawingPart(part: Part): VmlDrawingPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (root.name !== 'xml' || root.namespace !== undefined)
            throw invalid(part.path, 'Expected unqualified <xml> root');
        const shapes: VmlShape[] = [];
        r.readChildren((shape) => {
            if (shape.namespace !== VML || shape.name !== 'shape') return;
            const id = shape.attr('id');
            const style = shape.attr('style');
            const clientData: VmlClientData[] = [];
            r.readChildren((child) => {
                if (child.namespace === EXCEL && child.name === 'ClientData')
                    clientData.push(readClientData(r, child, part.path));
            });
            shapes.push({ id, style, clientData });
        });
        return { ...createXmlPartBase(part, bytes), shapes };
    });
}
