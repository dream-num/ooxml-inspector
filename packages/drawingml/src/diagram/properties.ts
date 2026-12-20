import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { DrawingExtension } from '../common/ext-lst.js';
import { parseGuid, parsePercentage, parseSignedInt, trimXmlWs } from '../common/values.js';
import { type DrawingShapeStyle, readDrawingShapeStyle } from '../main/shape-style.js';
import type { DiagramContext } from './context.js';

/** 图示模型标识符，区分有符号整数和 GUID。 @public */
export type DiagramModelId = number | string;

export function modelId(
    ctx: DiagramContext,
    tag: XmlStartTag,
    key: string,
): DiagramModelId | undefined {
    const raw = tag.attr(key);
    if (raw === undefined) return undefined;
    const parse = trimXmlWs(raw).startsWith('{') ? parseGuid : parseSignedInt;
    return parse(raw, `${tag.name}/@${key}`, 'INVALID_DRAWING', ctx.path);
}

/** 变量元素省略与元素存在但未写 val 分别保留。 @public */
export interface DiagramLayoutVariables {
    readonly orgChart: { readonly val: boolean | undefined } | undefined;
    readonly chMax: { readonly val: number | undefined } | undefined;
    readonly chPref: { readonly val: number | undefined } | undefined;
    readonly bulletEnabled: { readonly val: boolean | undefined } | undefined;
    readonly dir: { readonly val: 'norm' | 'rev' | undefined } | undefined;
    readonly hierBranch:
        | { readonly val: 'l' | 'r' | 'hang' | 'std' | 'init' | undefined }
        | undefined;
    readonly animOne: { readonly val: 'none' | 'one' | 'branch' | undefined } | undefined;
    readonly animLvl: { readonly val: 'none' | 'lvl' | 'ctr' | undefined } | undefined;
    readonly resizeHandles: { readonly val: 'exact' | 'rel' | undefined } | undefined;
}

export function readLayoutVariables(ctx: DiagramContext): DiagramLayoutVariables {
    let orgChart: DiagramLayoutVariables['orgChart'];
    let chMax: DiagramLayoutVariables['chMax'];
    let chPref: DiagramLayoutVariables['chPref'];
    let bulletEnabled: DiagramLayoutVariables['bulletEnabled'];
    let dir: DiagramLayoutVariables['dir'];
    let hierBranch: DiagramLayoutVariables['hierBranch'];
    let animOne: DiagramLayoutVariables['animOne'];
    let animLvl: DiagramLayoutVariables['animLvl'];
    let resizeHandles: DiagramLayoutVariables['resizeHandles'];
    ctx.sequence(
        [
            'orgChart',
            'chMax',
            'chPref',
            'bulletEnabled',
            'dir',
            'hierBranch',
            'animOne',
            'animLvl',
            'resizeHandles',
        ],
        (child) => {
            switch (child.name) {
                case 'orgChart':
                    orgChart = { val: ctx.bool(child, 'val') };
                    break;
                case 'chMax':
                    chMax = { val: ctx.int(child, 'val', -1) };
                    break;
                case 'chPref':
                    chPref = { val: ctx.int(child, 'val', -1) };
                    break;
                case 'bulletEnabled':
                    bulletEnabled = { val: ctx.bool(child, 'val') };
                    break;
                case 'dir':
                    dir = { val: ctx.token(child, 'val', ['norm', 'rev'] as const) };
                    break;
                case 'hierBranch':
                    hierBranch = {
                        val: ctx.token(child, 'val', ['l', 'r', 'hang', 'std', 'init'] as const),
                    };
                    break;
                case 'animOne':
                    animOne = { val: ctx.token(child, 'val', ['none', 'one', 'branch'] as const) };
                    break;
                case 'animLvl':
                    animLvl = { val: ctx.token(child, 'val', ['none', 'lvl', 'ctr'] as const) };
                    break;
                case 'resizeHandles':
                    resizeHandles = { val: ctx.token(child, 'val', ['exact', 'rel'] as const) };
                    break;
            }
            ctx.r.readChildren((nested) => {
                if (nested.namespace === ctx.ns || nested.namespace === ctx.main)
                    ctx.fail(`Unexpected child in ${child.name}`);
            });
        },
    );
    return {
        orgChart,
        chMax,
        chPref,
        bulletEnabled,
        dir,
        hierBranch,
        animOne,
        animLvl,
        resizeHandles,
    };
}

/** 图示点属性。自定义比例及位置因子以千分之一百分比表示。 @public */
export interface DiagramPointProperties {
    /** 非标准位置的扩展列表。保留原始条目并在所属 Part 记录诊断。 */
    readonly extLst: readonly DrawingExtension[] | undefined;
    readonly presLayoutVars: DiagramLayoutVariables | undefined;
    readonly style: DrawingShapeStyle | undefined;
    readonly presAssocID: DiagramModelId | undefined;
    readonly presName: string | undefined;
    readonly presStyleLbl: string | undefined;
    readonly presStyleIdx: number | undefined;
    readonly presStyleCnt: number | undefined;
    readonly loTypeId: string | undefined;
    readonly loCatId: string | undefined;
    readonly qsTypeId: string | undefined;
    readonly qsCatId: string | undefined;
    readonly csTypeId: string | undefined;
    readonly csCatId: string | undefined;
    readonly coherent3DOff: boolean | undefined;
    readonly phldrT: string | undefined;
    readonly phldr: boolean | undefined;
    readonly custAng: number | undefined;
    readonly custFlipVert: boolean | undefined;
    readonly custFlipHor: boolean | undefined;
    readonly custSzX: number | undefined;
    readonly custSzY: number | undefined;
    readonly custScaleX: number | undefined;
    readonly custScaleY: number | undefined;
    readonly custT: boolean | undefined;
    readonly custLinFactX: number | undefined;
    readonly custLinFactY: number | undefined;
    readonly custLinFactNeighborX: number | undefined;
    readonly custLinFactNeighborY: number | undefined;
    readonly custRadScaleRad: number | undefined;
    readonly custRadScaleInc: number | undefined;
}

export function readPointProperties(ctx: DiagramContext, tag: XmlStartTag): DiagramPointProperties {
    function percentage(key: string) {
        const raw = tag.attr(key);
        return raw === undefined
            ? undefined
            : parsePercentage(
                  trimXmlWs(raw),
                  ctx.strict,
                  'percentage',
                  `prSet/@${key}`,
                  'INVALID_DRAWING',
                  ctx.path,
              );
    }
    const attrs = {
        presAssocID: modelId(ctx, tag, 'presAssocID'),
        presName: tag.attr('presName'),
        presStyleLbl: tag.attr('presStyleLbl'),
        presStyleIdx: ctx.int(tag, 'presStyleIdx'),
        presStyleCnt: ctx.int(tag, 'presStyleCnt'),
        loTypeId: tag.attr('loTypeId'),
        loCatId: tag.attr('loCatId'),
        qsTypeId: tag.attr('qsTypeId'),
        qsCatId: tag.attr('qsCatId'),
        csTypeId: tag.attr('csTypeId'),
        csCatId: tag.attr('csCatId'),
        coherent3DOff: ctx.bool(tag, 'coherent3DOff'),
        phldrT: tag.attr('phldrT'),
        phldr: ctx.bool(tag, 'phldr'),
        custAng: ctx.int(tag, 'custAng'),
        custFlipVert: ctx.bool(tag, 'custFlipVert'),
        custFlipHor: ctx.bool(tag, 'custFlipHor'),
        custSzX: ctx.int(tag, 'custSzX'),
        custSzY: ctx.int(tag, 'custSzY'),
        custScaleX: percentage('custScaleX'),
        custScaleY: percentage('custScaleY'),
        custT: ctx.bool(tag, 'custT'),
        custLinFactX: percentage('custLinFactX'),
        custLinFactY: percentage('custLinFactY'),
        custLinFactNeighborX: percentage('custLinFactNeighborX'),
        custLinFactNeighborY: percentage('custLinFactNeighborY'),
        custRadScaleRad: percentage('custRadScaleRad'),
        custRadScaleInc: percentage('custRadScaleInc'),
    };
    let presLayoutVars: DiagramLayoutVariables | undefined;
    let style: DrawingShapeStyle | undefined;
    let extLst: DiagramPointProperties['extLst'];
    ctx.sequence(['presLayoutVars', 'style', 'extLst'], (child) => {
        if (child.name === 'extLst') {
            ctx.warn('UNEXPECTED_ELEMENT', 'Unexpected <dgm:extLst> in <dgm:prSet>', {
                element: 'extLst',
            });
            extLst = ctx.extensions();
            return;
        }
        if (child.name === 'style')
            style = readDrawingShapeStyle(ctx.r, ctx.main, 'INVALID_DRAWING', ctx.path);
        else presLayoutVars = readLayoutVariables(ctx);
    });
    return { ...attrs, presLayoutVars, style, extLst };
}
