import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import {
    parseGuid,
    parseSignedInt,
    parseUnsignedInt,
    parseXmlBoolean,
    trimXmlWs,
} from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readDrawingEffectList } from './effects.js';
import type { DrawingEffectList } from './effects.js';
import { UNIVERSAL_MEASURE_PATTERN, parseDrawingCoordinate } from './geometry.js';
import type { DrawingCoordinate } from './geometry.js';
import { isDrawingFillTag, readDrawingFill, readDrawingLineProperties } from './shape-props.js';
import type { DrawingFill, DrawingLineProperties } from './shape-props.js';
import type { DrawingTextBodyPr } from './text-body-properties.js';
import { readDrawingTextBody } from './text-body.js';
import type { DrawingTextBody } from './text-body.js';

/** DrawingML 表格（§21.1.3.13），按声明顺序保留网格与行，不展开合并区域。 @public */
export interface DrawingTable {
    readonly tblPr: DrawingTableProperties | undefined;
    readonly tblGrid: readonly DrawingTableColumn[];
    readonly tr: readonly DrawingTableRow[];
}

/** 表格直接格式与样式引用，省略的开关不补默认值。 @public */
export interface DrawingTableProperties {
    readonly rtl: boolean | undefined;
    readonly firstRow: boolean | undefined;
    readonly firstCol: boolean | undefined;
    readonly lastRow: boolean | undefined;
    readonly lastCol: boolean | undefined;
    readonly bandRow: boolean | undefined;
    readonly bandCol: boolean | undefined;
    readonly fill: DrawingFill | undefined;
    readonly effectLst: DrawingEffectList | undefined;
    readonly tableStyleId: string | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** 表格列扩展，保留 a16:colId 声明的无符号整数。 @public */
export type DrawingTableColumnExtension =
    | DrawingExtension
    | { readonly type: 'colId'; readonly uri: string; readonly val: number };

/** 表格网格列（gridCol）。 @public */
export interface DrawingTableColumn {
    readonly w: DrawingCoordinate;
    readonly extLst: readonly DrawingTableColumnExtension[];
}

/** 表格行扩展，保留 a16:rowId 声明的无符号整数。 @public */
export type DrawingTableRowExtension =
    | DrawingExtension
    | { readonly type: 'rowId'; readonly uri: string; readonly val: number };

/** 表格行，tc 包括合并区域的延续单元格。 @public */
export interface DrawingTableRow {
    readonly h: DrawingCoordinate;
    readonly tc: readonly DrawingTableCell[];
    readonly extLst: readonly DrawingTableRowExtension[];
}

/** 表格单元格（§21.1.3.16）。 @public */
export interface DrawingTableCell {
    readonly id: string | undefined;
    readonly gridSpan: number | undefined;
    readonly rowSpan: number | undefined;
    readonly hMerge: boolean | undefined;
    readonly vMerge: boolean | undefined;
    readonly txBody: DrawingTextBody | undefined;
    readonly tcPr: DrawingTableCellProperties | undefined;
    readonly extLst: readonly DrawingExtension[];
}

/** 单元格直接属性。边距为 EMU 数值或带单位的原始量值。 @public */
export interface DrawingTableCellProperties {
    readonly marL: DrawingCoordinate | undefined;
    readonly marR: DrawingCoordinate | undefined;
    readonly marT: DrawingCoordinate | undefined;
    readonly marB: DrawingCoordinate | undefined;
    readonly vert: DrawingTextBodyPr['vert'];
    readonly anchor: DrawingTextBodyPr['anchor'];
    readonly anchorCtr: boolean | undefined;
    readonly horzOverflow: DrawingTextBodyPr['horzOverflow'];
    readonly lnL: DrawingLineProperties | undefined;
    readonly lnR: DrawingLineProperties | undefined;
    readonly lnT: DrawingLineProperties | undefined;
    readonly lnB: DrawingLineProperties | undefined;
    readonly lnTlToBr: DrawingLineProperties | undefined;
    readonly lnBlToTr: DrawingLineProperties | undefined;
    readonly fill: DrawingFill | undefined;
    readonly headers: readonly string[] | undefined;
    readonly extLst: readonly DrawingExtension[];
}

const borders = ['lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr'] as const;

const identifierUris = {
    colId: '{9D8B030D-6E8A-4147-A177-3AD203B41FA5}',
    rowId: '{0D108BD9-81ED-4DB2-BD59-A6C34878D82A}',
};
const A16_NS = 'http://schemas.microsoft.com/office/drawing/2014/main';

/** 流式读取当前 a:tbl 的直接声明。 @public */
export function readDrawingTable(
    r: XmlReader,
    ns: string,
    code: DrawingMlErrorCode,
    path: string,
): DrawingTable {
    function fail(message: string): never {
        throw new DrawingMlError(code, `${message} in ${path}`, { path });
    }

    // 同一 choice 的分支占用同一个顺序位置，只有末尾带 * 的项可重复。
    function sequence(order: readonly string[], visit: (child: XmlStartTag, key: string) => void) {
        let next = 0;
        r.readChildren((child) => {
            if (child.namespace !== ns) return;
            let key = child.name;
            if (isDrawingFillTag(child, ns)) key = '#fill';
            else if (key === 'effectLst' || key === 'effectDag') key = '#effect';
            else if (key === 'tableStyle' || key === 'tableStyleId') key = '#style';
            const index = order.findIndex((item) => item === key || item === `${key}*`);
            if (index < next) fail(`Unexpected or duplicate <a:${child.name}> in table`);
            next = index + (order[index]?.endsWith('*') ? 0 : 1);
            visit(child, key);
        });
    }

    function coordinate(tag: XmlStartTag, key: string) {
        const raw = tag.attr(key) ?? fail(`Missing ${tag.name}/@${key}`);
        return parseDrawingCoordinate(raw, `${tag.name}/@${key}`, code, path);
    }
    function flag(tag: XmlStartTag, key: string) {
        const raw = tag.attr(key);
        return raw === undefined
            ? undefined
            : parseXmlBoolean(raw, `${tag.name}/@${key}`, code, path);
    }
    const extensions = () => readDrawingExtLst(r, ns, true, code, path);
    function identifierExtensions<T extends keyof typeof identifierUris>(type: T) {
        return readDrawingExtLst(r, ns, true, code, path, (uri) => {
            if (uri.toUpperCase() !== identifierUris[type]) return undefined;
            let val: number | undefined;
            r.readChildren((child) => {
                if (val !== undefined || child.namespace !== A16_NS || child.name !== type) {
                    fail(`Expected a single <a16:${type}> in <a:ext>`);
                }
                const raw = child.attr('val') ?? fail(`Missing a16:${type}/@val`);
                val = parseUnsignedInt(raw, `a16:${type}/@val`, code, path);
                r.readChildren(() => fail(`Unexpected child of <a16:${type}>`));
            });
            if (val === undefined) fail(`Missing <a16:${type}> in <a:ext>`);
            return { type, uri, val };
        });
    }
    const simpleText = (tag: XmlStartTag) =>
        r.readSimpleText() ?? fail(`Expected text in <a:${tag.name}>`);

    function properties(tag: XmlStartTag): DrawingTableProperties {
        const flags = {
            rtl: flag(tag, 'rtl'),
            firstRow: flag(tag, 'firstRow'),
            firstCol: flag(tag, 'firstCol'),
            lastRow: flag(tag, 'lastRow'),
            lastCol: flag(tag, 'lastCol'),
            bandRow: flag(tag, 'bandRow'),
            bandCol: flag(tag, 'bandCol'),
        };
        let fill: DrawingFill | undefined;
        let effectLst: DrawingEffectList | undefined;
        let tableStyleId: string | undefined;
        let extLst: readonly DrawingExtension[] = [];
        sequence(['#fill', '#effect', '#style', 'extLst'], (child, key) => {
            if (key === '#fill') fill = readDrawingFill(r, child, ns, code, path);
            else if (child.name === 'effectLst')
                effectLst = readDrawingEffectList(r, ns, code, path);
            else if (child.name === 'tableStyleId')
                tableStyleId = parseGuid(simpleText(child), 'tableStyleId', code, path);
            else if (key === 'extLst') extLst = extensions();
        });
        return { ...flags, fill, effectLst, tableStyleId, extLst };
    }

    function cellProperties(tag: XmlStartTag): DrawingTableCellProperties {
        function margin(key: string) {
            const raw = tag.attr(key);
            return raw === undefined || UNIVERSAL_MEASURE_PATTERN.test(raw)
                ? raw
                : parseSignedInt(raw, key, code, path);
        }
        function token<T extends string>(key: string, values: readonly T[]): T | undefined {
            const raw = tag.attr(key);
            if (raw === undefined) return undefined;
            return values.find((value) => value === trimXmlWs(raw)) ?? fail(`Invalid tcPr/@${key}`);
        }
        const attrs = {
            marL: margin('marL'),
            marR: margin('marR'),
            marT: margin('marT'),
            marB: margin('marB'),
            vert: token('vert', [
                'horz',
                'vert',
                'vert270',
                'wordArtVert',
                'eaVert',
                'mongolianVert',
                'wordArtVertRtl',
            ]),
            anchor: token('anchor', ['t', 'ctr', 'b', 'just', 'dist']),
            anchorCtr: flag(tag, 'anchorCtr'),
            horzOverflow: token('horzOverflow', ['overflow', 'clip']),
        };
        const lines: Partial<Record<(typeof borders)[number], DrawingLineProperties>> = {};
        let fill: DrawingFill | undefined;
        let headers: string[] | undefined;
        let extLst: readonly DrawingExtension[] = [];
        sequence([...borders, 'cell3D', '#fill', 'headers', 'extLst'], (child, key) => {
            const line = borders.find((name) => name === key);
            if (line) lines[line] = readDrawingLineProperties(r, child, ns, code, path);
            else if (key === '#fill') fill = readDrawingFill(r, child, ns, code, path);
            else if (key === 'headers') {
                const ids: string[] = [];
                sequence(['header*'], (header) => ids.push(simpleText(header)));
                headers = ids;
            } else if (key === 'extLst') extLst = extensions();
        });
        return {
            ...attrs,
            lnL: lines.lnL,
            lnR: lines.lnR,
            lnT: lines.lnT,
            lnB: lines.lnB,
            lnTlToBr: lines.lnTlToBr,
            lnBlToTr: lines.lnBlToTr,
            fill,
            headers,
            extLst,
        };
    }

    function cell(tag: XmlStartTag): DrawingTableCell {
        function span(key: string) {
            const raw = tag.attr(key);
            return raw === undefined ? undefined : parseSignedInt(raw, key, code, path);
        }
        const attrs = {
            id: tag.attr('id'),
            gridSpan: span('gridSpan'),
            rowSpan: span('rowSpan'),
            hMerge: flag(tag, 'hMerge'),
            vMerge: flag(tag, 'vMerge'),
        };
        let txBody: DrawingTextBody | undefined;
        let tcPr: DrawingTableCellProperties | undefined;
        let extLst: readonly DrawingExtension[] = [];
        sequence(['txBody', 'tcPr', 'extLst'], (child, key) => {
            if (key === 'txBody') txBody = readDrawingTextBody(r, ns, code, path);
            else if (key === 'tcPr') tcPr = cellProperties(child);
            else extLst = extensions();
        });
        return { ...attrs, txBody, tcPr, extLst };
    }

    let tblPr: DrawingTableProperties | undefined;
    let tblGrid: DrawingTableColumn[] | undefined;
    const tr: DrawingTableRow[] = [];
    sequence(['tblPr', 'tblGrid', 'tr*'], (child, key) => {
        if (key === 'tblPr') tblPr = properties(child);
        else if (key === 'tblGrid') {
            const columns: DrawingTableColumn[] = [];
            sequence(['gridCol*'], (col) => {
                const w = coordinate(col, 'w');
                let extLst: readonly DrawingTableColumnExtension[] = [];
                sequence(['extLst'], () => {
                    extLst = identifierExtensions('colId');
                });
                columns.push({ w, extLst });
            });
            tblGrid = columns;
        } else {
            if (!tblGrid) fail('Missing <a:tblGrid> before <a:tr>');
            const h = coordinate(child, 'h');
            const tc: DrawingTableCell[] = [];
            let extLst: readonly DrawingTableRowExtension[] = [];
            sequence(['tc*', 'extLst'], (item, name) => {
                if (name === 'tc') tc.push(cell(item));
                else extLst = identifierExtensions('rowId');
            });
            tr.push({ h, tc, extLst });
        }
    });
    return { tblPr, tblGrid: tblGrid ?? fail('Missing <a:tblGrid>'), tr };
}
