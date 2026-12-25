import type { XmlReader } from '@ooxml-inspector/xml';

import { isSpreadsheetNs, isSpreadsheetTag } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import { MC_NS } from '../shared/mce.js';
import { readCellAlignment } from './alignment.js';
import type { CellAlignment } from './alignment.js';
import { readBorder } from './borders.js';
import type { Border } from './borders.js';
import { type DxfExtension, complementReader } from './complements.js';
import { readFill } from './fills.js';
import type { Fill } from './fills.js';
import { readFont } from './fonts.js';
import type { Font } from './fonts.js';
import { readNumFmt } from './num-fmts.js';
import type { NumFmt } from './num-fmts.js';
import { readCellProtection } from './protection.js';
import type { CellProtection } from './protection.js';

/**
 * 差量格式定义（对应 `<dxf>`，ECMA-376 Part 1 §18.8.14）。
 * @public
 */
export interface Dxf {
    readonly font: Font | undefined;
    readonly numFmt: NumFmt | undefined;
    readonly fill: Fill | undefined;
    readonly alignment: CellAlignment | undefined;
    readonly border: Border | undefined;
    readonly protection: CellProtection | undefined;
    readonly extLst: readonly DxfExtension[];
}

const DXF_CHILD_ORDER = new Map<string, number>([
    ['font', 0],
    ['numFmt', 1],
    ['fill', 2],
    ['alignment', 3],
    ['border', 4],
    ['protection', 5],
    ['extLst', 6],
]);

/**
 * 流式读取 `<dxfs>` 容器节点下的全部 `<dxf>` 子元素。
 */
export function readDxfs(r: XmlReader, partPath: string, ctx?: PartParseContext): readonly Dxf[] {
    const dxfs: Dxf[] = [];
    r.readChildren((child) => {
        if (!isSpreadsheetTag(child, 'dxf')) {
            return;
        }
        dxfs.push(readDxf(r, partPath, 'dxfs', child.namespace, ctx));
    });
    return dxfs;
}

// x14:dxf 的容器属于扩展命名空间，直接子元素使用 SpreadsheetML。
export function readDxf(
    r: XmlReader,
    partPath: string,
    parent: 'dxfs' | 'cfRule' | 'namedSheetView',
    hostNs: string | undefined,
    ctx?: PartParseContext,
): Dxf {
    let font: Font | undefined;
    let numFmt: NumFmt | undefined;
    let fill: Fill | undefined;
    let alignment: CellAlignment | undefined;
    let border: Border | undefined;
    let protection: CellProtection | undefined;
    let extLst: readonly DxfExtension[] = [];
    let lastOrder = -1;
    let smlNs = hostNs;

    r.readChildren((child) => {
        if (
            parent === 'namedSheetView' &&
            child.namespace === MC_NS &&
            child.name === 'AlternateContent'
        )
            return;
        // 独立命名视图部件的根没有 SpreadsheetML 版本，由内嵌 dxf 的内容确定。
        if (parent === 'namedSheetView' && smlNs === undefined && isSpreadsheetNs(child.namespace))
            smlNs = child.namespace;
        const order =
            smlNs !== undefined && child.namespace === smlNs
                ? DXF_CHILD_ORDER.get(child.name)
                : undefined;
        if (order === undefined) {
            if (parent !== 'dxfs') {
                throw new XlsxError(
                    'INVALID_STYLES',
                    `Unexpected <${child.name}> inside <${parent === 'cfRule' ? 'x14' : 'namedSheetView'}:dxf> in ${partPath}`,
                    { path: partPath },
                );
            }
            return;
        }
        if (order === lastOrder) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Duplicate <${child.name}> element inside <dxf> in ${partPath}`,
                { path: partPath },
            );
        }
        if (order < lastOrder) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Invalid element order for <${child.name}> inside <dxf> in ${partPath}`,
                { path: partPath },
            );
        }
        lastOrder = order;

        switch (child.name) {
            case 'font':
                font = readFont(r, partPath, ctx);
                break;
            case 'numFmt':
                numFmt = readNumFmt(child, partPath);
                break;
            case 'fill':
                fill = readFill(r, partPath, ctx);
                break;
            case 'alignment':
                alignment = readCellAlignment(child, partPath);
                break;
            case 'border':
                border = readBorder(r, child, partPath, ctx);
                break;
            case 'protection':
                protection = readCellProtection(child, partPath);
                break;
            case 'extLst':
                extLst = readExtLst(
                    r,
                    (ns) => ns === smlNs,
                    'INVALID_STYLES',
                    partPath,
                    parent === 'dxfs' ? complementReader('DXFComplement', partPath) : undefined,
                );
                break;
        }
    });

    return { font, numFmt, fill, alignment, border, protection, extLst };
}
