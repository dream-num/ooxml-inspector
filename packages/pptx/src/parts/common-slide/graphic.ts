import {
    readDrawingNonVisualGraphicFrameProps,
    readDrawingTransform2D,
} from '@ooxml-inspector/drawingml';
import type { DrawingTransform2D } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { OFFICE_REL_NS } from '../../common/namespace.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import type { SlideContext } from './context.js';
import { readNonVisual } from './non-visual.js';
import type { NonVisual } from './non-visual.js';
import { BLACK_WHITE_MODES } from './types.js';
import type { GraphicFrameObject, SlideGraphic } from './types.js';

const CHART_EX_NS = 'http://schemas.microsoft.com/office/drawing/2014/chartex';

function readGraphic(ctx: SlideContext, tag: XmlStartTag): SlideGraphic {
    let graphic: SlideGraphic | undefined;
    ctx.sequence(tag, ['a:graphicData'], (child) => {
        const uri = trimXmlWs(ctx.required(child.attr('uri'), 'graphicData/@uri'));
        let chartRId: string | undefined;
        let chartExRId: string | undefined;
        // 仅提取直接图表引用，表格等其他载荷由所属 Part 的 XML Tree 保留。
        ctx.r.readChildren((item) => {
            if (item.name !== 'chart') return;
            if (item.namespace === ctx.chartNs) {
                if (chartRId !== undefined) ctx.fail('Duplicate <c:chart>');
                chartRId = ctx.relId(item);
            } else if (item.namespace === CHART_EX_NS) {
                if (chartExRId !== undefined) ctx.fail('Duplicate <cx:chart>');
                chartExRId = ctx.relId(item, OFFICE_REL_NS);
            }
        });
        graphic = { uri, chartRId, chartExRId };
    });
    return ctx.required(graphic, '<a:graphicData>');
}

export function readGraphicFrame(ctx: SlideContext, tag: XmlStartTag): GraphicFrameObject {
    const bwMode = ctx.enumAttr(tag, 'bwMode', BLACK_WHITE_MODES);
    let nv: NonVisual<GraphicFrameObject['cNvGraphicFramePr']> | undefined;
    let xfrm: DrawingTransform2D | undefined;
    let graphic: SlideGraphic | undefined;
    let extensions = ctx.modifiedExtensions();
    ctx.sequence(
        tag,
        ['nvGraphicFramePr', 'xfrm', 'a:graphic', 'extLst'],
        (child, key) => {
            switch (key) {
                case 'nvGraphicFramePr':
                    nv = readNonVisual(
                        ctx,
                        child,
                        'cNvGraphicFramePr',
                        readDrawingNonVisualGraphicFrameProps,
                    );
                    break;
                case 'xfrm':
                    xfrm = readDrawingTransform2D(
                        ctx.r,
                        child,
                        ctx.dmlNs,
                        'INVALID_DRAWING',
                        ctx.path,
                    );
                    break;
                case 'a:graphic':
                    graphic = readGraphic(ctx, child);
                    break;
                case 'extLst':
                    extensions = ctx.modifiedExtensions(child);
                    break;
            }
        },
        { required: ['nvGraphicFramePr', 'xfrm', 'a:graphic'] },
    );
    const { cNvPr, props: cNvGraphicFramePr, nvPr } = ctx.required(nv, '<nvGraphicFramePr>');
    return {
        type: 'graphicFrame',
        bwMode,
        cNvPr,
        cNvGraphicFramePr,
        nvPr,
        xfrm: ctx.required(xfrm, '<xfrm>'),
        graphic: ctx.required(graphic, '<a:graphic>'),
        ...extensions,
    };
}
