import { DrawingMlError } from '@ooxml-inspector/drawingml';
import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { isPresentationNs } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import type { PptxErrorCode } from '../../errors.js';
import { readBackground } from './background.js';
import { SlideContext } from './context.js';
import { readCanvasExtensions } from './extensions.js';
import { readGroup } from './shape-tree.js';
import type {
    CommonSlideData,
    CommonSlideDataExtension,
    GroupShapeObject,
    SlideBackground,
} from './types.js';

export type * from './types.js';

/** 流式读取幻灯片、版式、母版和备注页共享的 p:cSld。 */
export function readCommonSlideData(
    r: XmlReader,
    tag: XmlStartTag,
    expectedNs: string,
    errorCode: PptxErrorCode,
    partPath: string,
): CommonSlideData {
    const ctx = new SlideContext(r, expectedNs, errorCode, partPath);
    if (!isPresentationNs(expectedNs) || tag.namespace !== expectedNs || tag.name !== 'cSld')
        ctx.fail('Expected <p:cSld>');
    const name = tag.attr('name');
    let bg: SlideBackground | undefined;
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
    return { name, bg, spTree: ctx.required(spTree, '<spTree>'), extLst };
}
