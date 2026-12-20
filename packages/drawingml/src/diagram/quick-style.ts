import type { Part } from '@ooxml-inspector/opc';
import { type XmlStartTag, readXmlBytes } from '@ooxml-inspector/xml';
import type { DrawingExtension } from '../common/ext-lst.js';
import { type DrawingMlPartModel, createDrawingMlPartBase } from '../common/namespace.js';
import { type DrawingScene3D, readDrawingScene3D } from '../main/scene3d.js';
import { type DrawingShapeStyle, readDrawingShapeStyle } from '../main/shape-style.js';
import { type DrawingShape3D, readDrawingShape3D } from '../main/shape3d.js';
import { type DrawingTextBodyPr, readFlatText } from '../main/text-body-properties.js';
import { DiagramContext } from './context.js';
import { type DefinitionFields, readDefinition } from './definitions.js';

/** 图示快速样式标签。文字三维属性与平面文字互斥。 @public */
export interface DiagramStyleLabel {
    readonly name: string;
    readonly scene3d: DrawingScene3D | undefined;
    readonly sp3d: DrawingShape3D | undefined;
    readonly txPr:
        | {
              readonly sp3d: DrawingShape3D | undefined;
              readonly flatTx: DrawingTextBodyPr['flatTx'];
          }
        | undefined;
    readonly style: DrawingShapeStyle | undefined;
    readonly extLst: readonly DrawingExtension[] | undefined;
}

/** 图示快速样式（dgm:styleDef）。 @public */
export interface DiagramQuickStylePart extends DrawingMlPartModel, DefinitionFields {
    readonly scene3d: DrawingScene3D | undefined;
    readonly styleLbl: readonly DiagramStyleLabel[];
}

function readTextProperties(ctx: DiagramContext) {
    let sp3d: DrawingShape3D | undefined;
    let flatTx: DrawingTextBodyPr['flatTx'];
    ctx.r.readChildren((child) => {
        if (child.namespace !== ctx.main && child.namespace !== ctx.ns) return;
        if (child.namespace !== ctx.main || sp3d || flatTx)
            ctx.fail(`Unexpected <${child.name}> in <dgm:txPr>`);
        if (child.name === 'sp3d')
            sp3d = readDrawingShape3D(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx.path);
        else if (child.name === 'flatTx')
            flatTx = readFlatText(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx.path);
        else ctx.fail(`Unexpected <a:${child.name}> in <dgm:txPr>`);
    });
    return { sp3d, flatTx };
}

function readLabel(ctx: DiagramContext, tag: XmlStartTag): DiagramStyleLabel {
    const name = ctx.required(tag.attr('name'), 'styleLbl/@name');
    let scene3d: DrawingScene3D | undefined;
    let sp3d: DrawingShape3D | undefined;
    let txPr: DiagramStyleLabel['txPr'];
    let style: DrawingShapeStyle | undefined;
    let extLst: DiagramStyleLabel['extLst'];
    ctx.sequence(['scene3d', 'sp3d', 'txPr', 'style', 'extLst'], (child) => {
        switch (child.name) {
            case 'scene3d':
                scene3d = readDrawingScene3D(ctx.r, ctx.main, 'INVALID_DRAWING', ctx.path);
                break;
            case 'sp3d':
                sp3d = readDrawingShape3D(ctx.r, child, ctx.main, 'INVALID_DRAWING', ctx.path);
                break;
            case 'txPr':
                txPr = readTextProperties(ctx);
                break;
            case 'style':
                style = readDrawingShapeStyle(ctx.r, ctx.main, 'INVALID_DRAWING', ctx.path);
                break;
            case 'extLst':
                extLst = ctx.extensions();
                break;
        }
    });
    return { name, scene3d, sp3d, txPr, style, extLst };
}

/** 读取图示快速样式，不匹配布局标签或合并样式。 @public */
export function parseDiagramQuickStylePart(part: Part): DiagramQuickStylePart {
    const bytes = part.bytes();
    return readXmlBytes(bytes, (r) => {
        const root = r.readRoot();
        const ctx = new DiagramContext(r, part.path, root, 'styleDef');
        let scene3d: DrawingScene3D | undefined;
        const styleLbl: DiagramStyleLabel[] = [];
        const fields = readDefinition(ctx, root, ['scene3d', 'styleLbl'], (child) => {
            if (child.name === 'scene3d')
                scene3d = readDrawingScene3D(r, ctx.main, 'INVALID_DRAWING', ctx.path);
            else styleLbl.push(readLabel(ctx, child));
        });
        if (!styleLbl.length) ctx.fail('Missing <dgm:styleLbl> in <dgm:styleDef>');
        return {
            ...createDrawingMlPartBase(part, bytes, ctx.diagnostics()),
            ...fields,
            scene3d,
            styleLbl,
        };
    });
}
