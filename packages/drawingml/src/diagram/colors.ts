import type { Part } from '@ooxml-inspector/opc';
import { type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import type { DrawingExtension } from '../common/ext-lst.js';
import { type DrawingMlPartModel, createDrawingMlPartBase } from '../common/namespace.js';
import { type DrawingColor, isDrawingColorTag, readDrawingColorElement } from '../main/color.js';
import { DiagramContext } from './context.js';
import { type DefinitionFields, readDefinition } from './definitions.js';

/** SmartArt 颜色列表。仅保留分配方法与色相方向的显式声明。 @public */
export interface DiagramColorList {
    readonly meth: 'span' | 'cycle' | 'repeat' | undefined;
    readonly hueDir: 'cw' | 'ccw' | undefined;
    readonly colors: readonly DrawingColor[];
}

/** 颜色标签下图形与文字的六组配色声明。 @public */
export interface DiagramColorLabel {
    readonly name: string;
    readonly fillClrLst: DiagramColorList | undefined;
    readonly linClrLst: DiagramColorList | undefined;
    readonly effectClrLst: DiagramColorList | undefined;
    readonly txLinClrLst: DiagramColorList | undefined;
    readonly txFillClrLst: DiagramColorList | undefined;
    readonly txEffectClrLst: DiagramColorList | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 图示颜色定义（dgm:colorsDef），标签按源文件顺序保留。 @public */
export interface DiagramColorsPart extends DrawingMlPartModel, DefinitionFields {
    readonly styleLbl: readonly DiagramColorLabel[];
}

function readColors(ctx: DiagramContext, tag: XmlStartTag): DiagramColorList {
    const meth = ctx.token(tag, 'meth', ['span', 'cycle', 'repeat'] as const);
    const hueDir = ctx.token(tag, 'hueDir', ['cw', 'ccw'] as const);
    const colors: DrawingColor[] = [];
    ctx.r.readChildren((child) => {
        if (child.namespace !== ctx.main && child.namespace !== ctx.ns) return;
        if (!isDrawingColorTag(child, ctx.main))
            ctx.fail(`Unexpected <${child.name}> in diagram colors`);
        colors.push(readDrawingColorElement(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx.path));
    });
    return { meth, hueDir, colors };
}

function readLabel(ctx: DiagramContext, tag: XmlStartTag): DiagramColorLabel {
    const name = ctx.required(tag.attr('name'), 'styleLbl/@name');
    const lists = [
        'fillClrLst',
        'linClrLst',
        'effectClrLst',
        'txLinClrLst',
        'txFillClrLst',
        'txEffectClrLst',
    ] as const;
    const values: Record<(typeof lists)[number], DiagramColorList | undefined> = {
        fillClrLst: undefined,
        linClrLst: undefined,
        effectClrLst: undefined,
        txLinClrLst: undefined,
        txFillClrLst: undefined,
        txEffectClrLst: undefined,
    };
    let extLst: DiagramColorLabel['extLst'];
    ctx.sequence([...lists, 'extLst'], (child) => {
        if (child.name === 'extLst') extLst = ctx.extensions();
        else values[child.name as (typeof lists)[number]] = readColors(ctx, child);
    });
    return { name, ...values, extLst };
}

/** 读取图示配色，不计算最终颜色。 @public */
export function parseDiagramColorsPart(part: Part): DiagramColorsPart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ctx = new DiagramContext(r, part.path, root, 'colorsDef');
        const styleLbl: DiagramColorLabel[] = [];
        const fields = readDefinition(ctx, root, ['styleLbl'], (child) => {
            styleLbl.push(readLabel(ctx, child));
        });
        return { ...createDrawingMlPartBase(part, bytes, ctx.diagnostics()), ...fields, styleLbl };
    });
}
