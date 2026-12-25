import type { Part } from '@ooxml-inspector/opc';
import { type XmlReader, type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';

import { OFFICE_REL_NS } from '../../common/namespace.js';
import { type XmlPartModel, createXmlPartBase } from '../../common/part-base.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

const VML = 'urn:schemas-microsoft-com:vml';
const OFFICE = 'urn:schemas-microsoft-com:office:office';
const EXCEL = 'urn:schemas-microsoft-com:office:excel';
const SHAPES = [
    'shape',
    'group',
    'arc',
    'curve',
    'image',
    'line',
    'oval',
    'polyline',
    'rect',
    'roundrect',
] as const;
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
 * 传统绘图部件（ECMA-376 Part 4 §8.1）。按序列出顶层形状与分组，不展开组内对象或模板。
 * @public
 */
export interface VmlDrawingPart extends XmlPartModel {
    readonly shapes: readonly VmlShape[];
}

/**
 * VML 形状（§19.1.2）。elementName 保留元素本地名，style 保留属性原文，不推导位置、尺寸或可见性。
 * @public
 */
export interface VmlShape {
    readonly elementName: (typeof SHAPES)[number];
    readonly id: string | undefined;
    readonly style: string | undefined;
    readonly clientData: readonly VmlClientData[];
    /** 直接声明的 v:imagedata，按文件顺序保留。 */
    readonly imagedata: readonly VmlImageData[];
}

/**
 * VML 图片来源与链接（Part 4 §19.1.2.11）。o:relid 与 r:id 分开记录。
 * 不解引用或读取外部资源，其他图片属性可查所属部件的 XML Tree。
 * @public
 */
export interface VmlImageData {
    readonly id: string | undefined;
    readonly src: string | undefined;
    readonly title: string | undefined;
    readonly relid: string | undefined;
    readonly href: string | undefined;
    readonly althref: string | undefined;
    readonly rId: string | undefined;
    readonly rPict: string | undefined;
    readonly rHref: string | undefined;
}

const FLAG_ITEMS = {
    MoveWithCells: 'moveWithCells',
    SizeWithCells: 'sizeWithCells',
    Locked: 'locked',
    DefaultSize: 'defaultSize',
    PrintObject: 'printObject',
    Disabled: 'disabled',
    AutoFill: 'autoFill',
    AutoLine: 'autoLine',
    AutoPict: 'autoPict',
    LockText: 'lockText',
    JustLastX: 'justLastX',
    SecretEdit: 'secretEdit',
    Default: 'default',
    Help: 'help',
    Cancel: 'cancel',
    Dismiss: 'dismiss',
    Visible: 'visible',
    RowHidden: 'rowHidden',
    ColHidden: 'colHidden',
    MultiLine: 'multiLine',
    VScroll: 'vScroll',
    ValidIds: 'validIds',
    NoThreeD2: 'noThreeD2',
    Colored: 'colored',
    NoThreeD: 'noThreeD',
    FirstButton: 'firstButton',
    Horiz: 'horiz',
    MapOCX: 'mapOCX',
    Camera: 'camera',
    RecalcAlways: 'recalcAlways',
    AutoScale: 'autoScale',
    DDE: 'dde',
    UIObj: 'uiObj',
} as const;
const INTEGER_ITEMS = {
    Accel: 'accel',
    Accel2: 'accel2',
    Row: 'row',
    Column: 'column',
    VTEdit: 'vtEdit',
    WidthMin: 'widthMin',
    Sel: 'sel',
    DropLines: 'dropLines',
    Checked: 'checked',
    Val: 'val',
    Min: 'min',
    Max: 'max',
    Inc: 'inc',
    Page: 'page',
    Dx: 'dx',
} as const;
const NON_NEGATIVE_ITEMS = {
    ScriptLanguage: 'scriptLanguage',
    ScriptLocation: 'scriptLocation',
} as const;
const STRING_ITEMS = {
    Anchor: 'anchor',
    FmlaMacro: 'fmlaMacro',
    TextHAlign: 'textHAlign',
    TextVAlign: 'textVAlign',
    FmlaRange: 'fmlaRange',
    SelType: 'selType',
    MultiSel: 'multiSel',
    LCT: 'lct',
    ListItem: 'listItem',
    DropStyle: 'dropStyle',
    FmlaLink: 'fmlaLink',
    FmlaPict: 'fmlaPict',
    FmlaGroup: 'fmlaGroup',
    CF: 'cf',
    ScriptText: 'scriptText',
    ScriptExtended: 'scriptExtended',
    FmlaTxbx: 'fmlaTxbx',
} as const;

type ItemType<T> = T[keyof T];

/**
 * VML 形状关联的工作表对象（Part 4 §19.4.2.12）。各类对象共享子元素列表，保留顺序和重复项。
 * @public
 */
export interface VmlClientData {
    readonly objectType: (typeof OBJECT_TYPES)[number];
    readonly items: readonly VmlClientDataItem[];
}

/**
 * ClientData 的直接声明。开关保留原始枚举，空元素值为 ''。无界整数校验后保留文本。
 * 字符串按 XML 文本读取，不解析锚点、公式、宏或脚本。省略的元素不产生条目。
 * @public
 */
export type VmlClientDataItem =
    | { readonly type: ItemType<typeof FLAG_ITEMS>; readonly value: (typeof FLAGS)[number] }
    | {
          readonly type:
              | ItemType<typeof INTEGER_ITEMS>
              | ItemType<typeof NON_NEGATIVE_ITEMS>
              | ItemType<typeof STRING_ITEMS>;
          readonly value: string;
      };

function invalid(path: string, message: string) {
    return new XlsxError('INVALID_VML_DRAWING', `${message} in ${path}`, { path });
}

function itemType<T extends Record<string, string>>(
    names: T,
    name: string,
): ItemType<T> | undefined {
    return Object.hasOwn(names, name) ? names[name as keyof T] : undefined;
}

function readClientData(r: XmlReader, tag: XmlStartTag, path: string): VmlClientData {
    const raw = tag.attr('ObjectType');
    const objectType = OBJECT_TYPES.find((name) => name === raw);
    if (!objectType) throw invalid(path, 'Missing or invalid ObjectType on <ClientData>');
    const items: VmlClientDataItem[] = [];
    r.readChildren((child) => {
        if (child.namespace !== EXCEL) return;
        const name = child.name;
        const flag = itemType(FLAG_ITEMS, name);
        const integer = itemType(INTEGER_ITEMS, name);
        const nonNegative = itemType(NON_NEGATIVE_ITEMS, name);
        const type = integer ?? nonNegative ?? itemType(STRING_ITEMS, name);
        if (!flag && !type) return;
        const value = r.readSimpleText();
        if (value === undefined) throw invalid(path, `Expected text in <${name}>`);
        if (flag) {
            const token = FLAGS.find((v) => v === value);
            if (token === undefined) throw invalid(path, `Invalid flag in <${name}>`);
            items.push({ type: flag, value: token });
        } else if (type) {
            if (integer || nonNegative) {
                const text = trimXmlWs(value);
                if (
                    !/^[+-]?\d+$/.test(text) ||
                    (nonNegative && text.startsWith('-') && !/^-0+$/.test(text))
                )
                    throw invalid(path, `Invalid integer in <${name}>`);
            }
            items.push({ type, value });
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
            if (shape.namespace !== VML) return;
            const elementName = SHAPES.find((name) => name === shape.name);
            if (!elementName) return;
            const id = shape.attr('id');
            const style = shape.attr('style');
            const imagedata: VmlImageData[] = [];
            const clientData: VmlClientData[] = [];
            r.readChildren((child) => {
                if (child.namespace === EXCEL && child.name === 'ClientData')
                    clientData.push(readClientData(r, child, part.path));
                if (child.namespace === VML && child.name === 'imagedata') {
                    if (r.readSimpleText() !== '')
                        throw invalid(part.path, 'Unexpected content in <v:imagedata>');
                    imagedata.push({
                        id: child.attr('id'),
                        src: child.attr('src'),
                        title: child.attr('title', OFFICE),
                        relid: child.attr('relid', OFFICE),
                        href: child.attr('href', OFFICE),
                        althref: child.attr('althref', OFFICE),
                        rId: child.attr('id', OFFICE_REL_NS),
                        rPict: child.attr('pict', OFFICE_REL_NS),
                        rHref: child.attr('href', OFFICE_REL_NS),
                    });
                }
            });
            shapes.push({ elementName, id, style, clientData, imagedata });
        });
        return { ...createXmlPartBase(part, bytes), shapes };
    });
}
