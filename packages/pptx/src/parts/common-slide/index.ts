import { DrawingMlError } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { isPresentationNs } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import { readCustomerDataList } from '../shared/customer-data.js';

import { readBackground } from './background.js';
import type { SlideContext } from './context.js';
import { readCanvasExtensions } from './extensions.js';
import { readControls } from './ole.js';
import { readGroup, readPreviewPicture } from './shape-tree.js';
import type {
    CommonSlideData,
    CommonSlideDataExtension,
    GroupShapeObject,
    SlideBackground,
} from './types.js';

export type * from './types.js';

/** 流式读取幻灯片、版式、母版和备注页共享的 p:cSld。 */
export function readCommonSlideData(ctx: SlideContext, tag: XmlStartTag): CommonSlideData {
    const { r, pmlNs: expectedNs, code: errorCode, path: partPath } = ctx;
    if (!isPresentationNs(expectedNs) || tag.namespace !== expectedNs || tag.name !== 'cSld')
        ctx.fail('Expected <p:cSld>');
    const name = tag.attr('name');
    let bg: SlideBackground | undefined;
    let controls: CommonSlideData['controls'];
    let custDataLst: CommonSlideData['custDataLst'];
    let spTree: GroupShapeObject | undefined;
    let extLst: readonly CommonSlideDataExtension[] = [];
    try {
        ctx.sequence(
            tag,
            ['bg', 'spTree', 'custDataLst', 'controls', 'extLst'],
            (child, key) => {
                switch (key) {
                    case 'bg':
                        bg = readBackground(ctx, child);
                        break;
                    case 'spTree':
                        spTree = readGroup(ctx, child);
                        break;
                    case 'custDataLst':
                        custDataLst = readCustomerDataList(ctx);
                        break;
                    case 'controls':
                        controls = readControls(ctx, (tag) => readPreviewPicture(ctx, tag));
                        break;
                    case 'extLst':
                        extLst = readCanvasExtensions(ctx);
                        break;
                    default:
                        r.skipElement();
                }
            },
            { required: ['spTree'] },
        );
    } catch (err) {
        if (err instanceof DrawingMlError)
            throw new PptxError(errorCode, err.message, { path: partPath, cause: err });
        throw err;
    }
    return { name, bg, spTree: ctx.required(spTree, '<spTree>'), custDataLst, controls, extLst };
}
