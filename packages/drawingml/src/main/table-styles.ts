import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import { createDrawingMlPartBase, isDrawingMlMainNs } from '../common/namespace.js';
import type { DrawingMlPartModel } from '../common/namespace.js';
import { parseGuid, parseUnsignedInt, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import { isDrawingColorTag, readDrawingColorElement, readOptionalDrawingColor } from './color.js';
import type { DrawingColor } from './color.js';
import { readDrawingEffectList } from './effects.js';
import type { DrawingEffectList } from './effects.js';
import { isDrawingFillTag, readDrawingFill, readDrawingLineProperties } from './shape-props.js';
import type { DrawingFill, DrawingLineProperties } from './shape-props.js';
import type { DrawingFontReference, DrawingStyleMatrixReference } from './shape-style.js';
import { type FontCollection, readFontCollection } from './theme.js';

const regions = [
    'wholeTbl',
    'band1H',
    'band2H',
    'band1V',
    'band2V',
    'lastCol',
    'firstCol',
    'lastRow',
    'seCell',
    'swCell',
    'firstRow',
    'neCell',
    'nwCell',
] as const;
const edges = ['left', 'right', 'top', 'bottom', 'insideH', 'insideV', 'tl2br', 'tr2bl'] as const;

/** 表格样式列表（§20.1.4.2.27）。def 可以不对应本列表中的条目。 @public */
export interface TableStylesPart extends DrawingMlPartModel {
    readonly def: string;
    readonly tblStyle: readonly DrawingTableStyle[];
}

/** 表格样式声明。区域名保留原始元素名称，不合并各区域的格式。 @public */
export interface DrawingTableStyle
    extends Readonly<Partial<Record<(typeof regions)[number], DrawingTablePartStyle>>> {
    readonly styleId: string;
    readonly styleName: string;
    readonly tblBg: DrawingTableBackgroundStyle | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** 表格背景的直接格式或主题引用。 @public */
export interface DrawingTableBackgroundStyle {
    readonly fill: DrawingFill | undefined;
    readonly fillRef: DrawingStyleMatrixReference | undefined;
    readonly effectLst: DrawingEffectList | undefined;
    readonly effectRef: DrawingStyleMatrixReference | undefined;
}

/** 表格一个区域的文字与单元格格式。 @public */
export interface DrawingTablePartStyle {
    readonly tcTxStyle: DrawingTableStyleTextStyle | undefined;
    readonly tcStyle: DrawingTableStyleCellStyle | undefined;
}

/** 显式 def 与省略分别保留。 @public */
export interface DrawingTableStyleTextStyle {
    readonly b: 'on' | 'off' | 'def' | undefined;
    readonly i: 'on' | 'off' | 'def' | undefined;
    readonly font: (FontCollection & { readonly extLst: readonly DrawingExtension[] }) | undefined;
    readonly fontRef: DrawingFontReference | undefined;
    readonly color: DrawingColor | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** 单元格的区域样式。 @public */
export interface DrawingTableStyleCellStyle {
    readonly tcBdr: DrawingTableCellBorderStyle | undefined;
    readonly fill: DrawingFill | undefined;
    readonly fillRef: DrawingStyleMatrixReference | undefined;
}

/** 单条边线的直接格式或主题引用。 @public */
export type DrawingTableLineStyle =
    | { readonly ln: DrawingLineProperties }
    | { readonly lnRef: DrawingStyleMatrixReference };

/** 表格区域的外边框、内部边线和对角线。 @public */
export interface DrawingTableCellBorderStyle
    extends Readonly<Partial<Record<(typeof edges)[number], DrawingTableLineStyle>>> {
    readonly extLst: readonly DrawingExtension[];
}

const code = 'INVALID_DRAWING';

function fail(path: string, reason: string): never {
    throw new DrawingMlError(code, `${reason} in ${path}`, { path });
}

function required(tag: XmlStartTag, name: string, path: string) {
    return tag.attr(name) ?? fail(path, `Missing ${tag.name}/@${name}`);
}

/** 按关系目标读取 DrawingML 表格样式 Part（§14.2.9）。 @public */
export function parseTableStylesPart(part: Part): TableStylesPart {
    const bytes = part.bytes();
    const path = part.path;
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ns = root.namespace;
        if (root.name !== 'tblStyleLst' || !isDrawingMlMainNs(ns))
            fail(path, 'Expected <a:tblStyleLst>');
        const def = parseGuid(required(root, 'def', path), 'tblStyleLst/@def', code, path);
        const tblStyle: DrawingTableStyle[] = [];
        r.readChildren((tag) => {
            if (tag.namespace !== ns) return;
            if (tag.name !== 'tblStyle') fail(path, `Unexpected <a:${tag.name}> in tblStyleLst`);
            tblStyle.push(readTableStyle(r, tag, ns, path));
        });
        return { ...createDrawingMlPartBase(part, bytes), def, tblStyle };
    });
}

function readTableStyle(
    r: XmlReader,
    tag: XmlStartTag,
    ns: string,
    path: string,
): DrawingTableStyle {
    const styleId = parseGuid(required(tag, 'styleId', path), 'tblStyle/@styleId', code, path);
    const styleName = required(tag, 'styleName', path);
    const ext = () => readDrawingExtLst(r, ns, true, code, path);
    // 数组内的一组名称共享一个可选位置，对应 XSD 的 choice。
    function sequence(
        order: readonly (string | readonly string[])[],
        visit: (child: XmlStartTag) => void,
    ) {
        let last = -1;
        r.readChildren((child) => {
            if (child.namespace !== ns) return;
            const key = isDrawingColorTag(child, ns) ? '#color' : child.name;
            const index = order.findIndex((entry) =>
                typeof entry === 'string' ? entry === key : entry.includes(key),
            );
            if (index <= last)
                fail(path, `Unexpected or duplicate <a:${child.name}> in table style`);
            last = index;
            visit(child);
        });
    }
    function singleChild<T>(read: (item: XmlStartTag) => T): T {
        let value: T | undefined;
        r.readChildren((item) => {
            if (item.namespace !== ns) return;
            if (value !== undefined) fail(path, `Duplicate choice at <a:${item.name}>`);
            value = read(item);
        });
        return value ?? fail(path, 'Missing table style choice');
    }
    function reference(child: XmlStartTag): DrawingStyleMatrixReference {
        const idx = parseUnsignedInt(required(child, 'idx', path), child.name, code, path);
        return { idx, color: readOptionalDrawingColor(r, ns, child.name, code, path) };
    }
    function fill() {
        return singleChild((item) => {
            if (!isDrawingFillTag(item, ns)) fail(path, `Invalid fill <a:${item.name}>`);
            return readDrawingFill(r, item, ns, code, path);
        });
    }
    function background(): DrawingTableBackgroundStyle {
        let direct: DrawingFill | undefined;
        let fillRef: DrawingStyleMatrixReference | undefined;
        let effectRef: DrawingStyleMatrixReference | undefined;
        let effectLst: DrawingEffectList | undefined;
        sequence(
            [
                ['fill', 'fillRef'],
                ['effect', 'effectRef'],
            ],
            (item) => {
                if (item.name === 'fill') direct = fill();
                else if (item.name === 'fillRef') fillRef = reference(item);
                else if (item.name === 'effectRef') effectRef = reference(item);
                else
                    singleChild((effect) => {
                        if (effect.name === 'effectLst')
                            effectLst = readDrawingEffectList(r, ns, code, path);
                        else if (effect.name !== 'effectDag')
                            fail(path, `Invalid effect <a:${effect.name}>`);
                        return true;
                    });
            },
        );
        return { fill: direct, fillRef, effectLst, effectRef };
    }
    function borders(): DrawingTableCellBorderStyle {
        const lines: Partial<Record<(typeof edges)[number], DrawingTableLineStyle>> = {};
        let extLst: readonly DrawingExtension[] = [];
        sequence([...edges, 'extLst'], (child) => {
            const edge = edges.find((name) => name === child.name);
            if (!edge) {
                extLst = ext();
                return;
            }
            lines[edge] = singleChild<DrawingTableLineStyle>((line) => {
                if (line.name === 'ln')
                    return { ln: readDrawingLineProperties(r, line, ns, code, path) };
                if (line.name === 'lnRef') return { lnRef: reference(line) };
                return fail(path, `Invalid border <a:${line.name}>`);
            });
        });
        return { ...lines, extLst };
    }
    function cell(): DrawingTableStyleCellStyle {
        let tcBdr: DrawingTableCellBorderStyle | undefined;
        let direct: DrawingFill | undefined;
        let fillRef: DrawingStyleMatrixReference | undefined;
        sequence(['tcBdr', ['fill', 'fillRef'], 'cell3D'], (child) => {
            if (child.name === 'tcBdr') tcBdr = borders();
            else if (child.name === 'fill') direct = fill();
            else if (child.name === 'fillRef') fillRef = reference(child);
        });
        return { tcBdr, fill: direct, fillRef };
    }
    function text(source: XmlStartTag): DrawingTableStyleTextStyle {
        function toggle(key: string): DrawingTableStyleTextStyle['b'] {
            const raw = source.attr(key);
            if (raw === undefined) return undefined;
            const value = trimXmlWs(raw);
            if (value === 'on' || value === 'off' || value === 'def') return value;
            return fail(path, `Invalid tcTxStyle/@${key}`);
        }
        const b = toggle('b');
        const i = toggle('i');
        let font: DrawingTableStyleTextStyle['font'];
        let fontRef: DrawingFontReference | undefined;
        let color: DrawingColor | undefined;
        let extLst: readonly DrawingExtension[] = [];
        sequence([['font', 'fontRef'], '#color', 'extLst'], (child) => {
            if (child.name === 'font') {
                let fontExtensions: readonly DrawingExtension[] = [];
                const collection = readFontCollection(r, ns, 'font', path, code, () => {
                    fontExtensions = ext();
                });
                font = { ...collection, extLst: fontExtensions };
            } else if (child.name === 'fontRef') {
                const idx = trimXmlWs(required(child, 'idx', path));
                if (idx !== 'major' && idx !== 'minor' && idx !== 'none')
                    fail(path, 'Invalid fontRef/@idx');
                fontRef = { idx, color: readOptionalDrawingColor(r, ns, child.name, code, path) };
            } else if (isDrawingColorTag(child, ns))
                color = readDrawingColorElement(r, child, ns, code, path);
            else if (child.name === 'extLst') extLst = ext();
        });
        return { b, i, font, fontRef, color, extLst };
    }
    function region(): DrawingTablePartStyle {
        let tcTxStyle: DrawingTableStyleTextStyle | undefined;
        let tcStyle: DrawingTableStyleCellStyle | undefined;
        sequence(['tcTxStyle', 'tcStyle'], (child) => {
            if (child.name === 'tcTxStyle') tcTxStyle = text(child);
            else tcStyle = cell();
        });
        return { tcTxStyle, tcStyle };
    }
    const styles: Partial<Record<(typeof regions)[number], DrawingTablePartStyle>> = {};
    let tblBg: DrawingTableBackgroundStyle | undefined;
    let extLst: readonly DrawingExtension[] = [];
    sequence(['tblBg', ...regions, 'extLst'], (child) => {
        const name = regions.find((key) => key === child.name);
        if (name) styles[name] = region();
        else if (child.name === 'tblBg') tblBg = background();
        else extLst = ext();
    });
    return { styleId, styleName, tblBg, ...styles, extLst };
}
