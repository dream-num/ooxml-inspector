import type { Part } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import type { XmlStartTag } from '@ooxml-inspector/xml';

import { parseCellRef } from '../../common/cell-ref.js';
import { SPREADSHEET_STRICT_NS, isSpreadsheetTag } from '../../common/namespace.js';
import { EMPTY_DIAGNOSTICS, createLazyXmlDocument } from '../../common/part-base.js';
import type { XmlPartModel } from '../../common/part-base.js';
import { parseSignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

/**
 * 计算链中的单个公式单元格条目（对应 `<c>` / `CT_CalcCell`，ECMA-376 Part 1 §18.6.1）。
 * @public
 */
export interface CalcCell {
    /** 大写规范化单元格引用（`r`；Strict 必填，Transitional 可选）。 */
    readonly r: string | undefined;
    /** Transitional 兼容单元格引用别名（`ref`；Strict 禁止）。 */
    readonly ref: string | undefined;
    /** 工作表 `sheetId`（对应 `i`；省略时保留 `undefined`，不做前项继承推断）。 */
    readonly i: number | undefined;
    /** 子计算链标记（`s`）。 */
    readonly s: boolean | undefined;
    /** 新依赖层级标记（`l`）。 */
    readonly l: boolean | undefined;
    /** 新线程标记（`t`）。 */
    readonly t: boolean | undefined;
    /** 数组公式标记（`a`）。 */
    readonly a: boolean | undefined;
}

/**
 * `xl/calcChain.xml` 的 1:1 忠实只读模型（ECMA-376 Part 1 §18.6.2 `<calcChain>`）。
 * @public
 */
export interface CalcChainPart extends XmlPartModel {
    readonly c: readonly CalcCell[];
    readonly extLst: readonly UnknownExtension[];
}

/**
 * 通过 `XmlReader` 单遍流式解析 `xl/calcChain.xml` 为忠实的 `CalcChainPart`。
 */
export function parseCalcChainPart(part: Part): CalcChainPart {
    const bytes = part.bytes();
    const partPath = part.path;
    const cells: CalcCell[] = [];
    let extLst: readonly UnknownExtension[] = [];
    let sawExtLst = false;

    readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        if (!isSpreadsheetTag(root, 'calcChain')) {
            throw new XlsxError(
                'INVALID_CALC_CHAIN',
                `Expected root element <calcChain> in ${partPath}, got <${root.name}>`,
                { path: partPath },
            );
        }

        const rootNs = root.namespace;
        const isStrict = rootNs === SPREADSHEET_STRICT_NS;

        r.readChildren((child) => {
            if (child.namespace !== rootNs) {
                return;
            }
            if (child.name === 'c') {
                if (sawExtLst) {
                    throw new XlsxError(
                        'INVALID_CALC_CHAIN',
                        `Invalid element order: <c> must precede <extLst> in ${partPath}`,
                        { path: partPath },
                    );
                }
                cells.push(readCalcCell(child, partPath, isStrict));
            } else if (child.name === 'extLst') {
                if (sawExtLst) {
                    throw new XlsxError(
                        'INVALID_CALC_CHAIN',
                        `Duplicate <extLst> element in ${partPath}`,
                        { path: partPath },
                    );
                }
                sawExtLst = true;
                extLst = readExtLst(r, (ns) => ns === rootNs, 'INVALID_CALC_CHAIN', partPath);
            }
        });
    });

    if (cells.length === 0) {
        throw new XlsxError(
            'INVALID_CALC_CHAIN',
            `<calcChain> requires at least one <c> child in ${partPath}`,
            { path: partPath },
        );
    }

    return {
        path: partPath,
        rawPart: part,
        diagnostics: EMPTY_DIAGNOSTICS,
        xmlDocument: createLazyXmlDocument(bytes),
        c: cells,
        extLst,
    };
}

function readCalcCell(tag: XmlStartTag, partPath: string, isStrict: boolean): CalcCell {
    const rawR = tag.attr('r');
    let r: string | undefined;
    if (rawR !== undefined) {
        const parsed = parseCellRef(rawR);
        if (parsed === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid cell ref r=${JSON.stringify(rawR)} on <calcChain>/<c> in ${partPath}`,
                { path: partPath, cellRef: rawR },
            );
        }
        r = parsed.ref;
    } else if (isStrict) {
        throw new XlsxError(
            'INVALID_CALC_CHAIN',
            `Missing required r attribute on Strict <calcChain>/<c> in ${partPath}`,
            { path: partPath },
        );
    }

    const rawRef = tag.attr('ref');
    let ref: string | undefined;
    if (rawRef !== undefined) {
        if (isStrict) {
            throw new XlsxError(
                'INVALID_CALC_CHAIN',
                `Legacy ref attribute is not allowed on Strict <calcChain>/<c> in ${partPath}`,
                { path: partPath },
            );
        }
        const parsed = parseCellRef(rawRef);
        if (parsed === undefined) {
            throw new XlsxError(
                'INVALID_CELL_REF',
                `Invalid cell ref ref=${JSON.stringify(rawRef)} on <calcChain>/<c> in ${partPath}`,
                { path: partPath, cellRef: rawRef },
            );
        }
        ref = parsed.ref;
    }

    if (!isStrict && (r === undefined) === (ref === undefined)) {
        throw new XlsxError(
            'INVALID_CALC_CHAIN',
            `Transitional <calcChain>/<c> must specify exactly one of r or ref in ${partPath}`,
            { path: partPath },
        );
    }

    const rawI = tag.attr('i');
    let i: number | undefined;
    if (rawI !== undefined) {
        i = parseSignedInt(rawI);
        if (i === undefined) {
            throw new XlsxError(
                'INVALID_CALC_CHAIN',
                `Invalid sheet index i=${JSON.stringify(rawI)} on <calcChain>/<c> in ${partPath}`,
                { path: partPath },
            );
        }
    }

    return {
        r,
        ref,
        i,
        s: parseOptionalBool(tag.attr('s'), 's', partPath),
        l: parseOptionalBool(tag.attr('l'), 'l', partPath),
        t: parseOptionalBool(tag.attr('t'), 't', partPath),
        a: parseOptionalBool(tag.attr('a'), 'a', partPath),
    };
}

function parseOptionalBool(
    raw: string | undefined,
    attrName: string,
    partPath: string,
): boolean | undefined {
    if (raw === undefined) {
        return undefined;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed === undefined) {
        throw new XlsxError(
            'INVALID_CALC_CHAIN',
            `Invalid boolean ${attrName}=${JSON.stringify(raw)} on <calcChain>/<c> in ${partPath}`,
            { path: partPath },
        );
    }
    return parsed;
}
