import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { SlideContext } from '../common-slide/context.js';
import type { UnknownExtension } from './ext-lst.js';

/** 页眉页脚扩展条目。 @public */
export type HeaderFooterExtension = UnknownExtension;

/** 版式与母版共用的页眉页脚声明（CT_HeaderFooter）。 @public */
export interface SlideHeaderFooter {
    readonly sldNum: boolean | undefined;
    readonly hdr: boolean | undefined;
    readonly ftr: boolean | undefined;
    readonly dt: boolean | undefined;
    readonly extLst: readonly HeaderFooterExtension[];
    readonly extLstMod: boolean | undefined;
}

export function readHeaderFooter(ctx: SlideContext, tag: XmlStartTag): SlideHeaderFooter {
    const sldNum = ctx.bool(tag, 'sldNum');
    const hdr = ctx.bool(tag, 'hdr');
    const ftr = ctx.bool(tag, 'ftr');
    const dt = ctx.bool(tag, 'dt');
    let extensions = ctx.modifiedExtensions();
    ctx.sequence(
        tag,
        ['extLst'],
        (child) => {
            extensions = ctx.modifiedExtensions(child);
        },
        { pmlOnly: true },
    );
    return { sldNum, hdr, ftr, dt, ...extensions };
}
