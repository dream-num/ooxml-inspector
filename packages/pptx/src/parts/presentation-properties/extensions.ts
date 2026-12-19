import { DRAWINGML_MAIN_NS, type DrawingColor, readDrawingColor } from '@ooxml-inspector/drawingml';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import type { SlideContext } from '../common-slide/context.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { P14_NS } from '../shared/p14.js';

const P15_NS = 'http://schemas.microsoft.com/office/powerpoint/2012/main';
const chartUri = '{FD5EFAAD-0ECE-453E-9831-46B23BE46B34}';
const browseUri = '{F99C55AA-B7CB-42B0-86F8-08522FDF87E8}';
const laserUri = '{EC167BDD-8182-4AB7-AECC-EB403E3ABB37}';
const controlsUri = '{2FDB2607-1784-4EEB-B798-7EB5836EED8A}';
const discardUri = '{E76CE94A-603C-4142-B9EB-6D1370010A27}';
const dpiUri = '{D31A062A-798A-4329-ABDD-BBA856620510}';

/** 演示文稿属性 Part 的根级扩展，保留图片保存设置和图表引用跟踪声明。 @public */
export type PresentationPropertiesExtension =
    | {
          readonly type: 'discardImageEditData';
          readonly uri: typeof discardUri;
          readonly val: boolean;
      }
    | { readonly type: 'defaultImageDpi'; readonly uri: typeof dpiUri; readonly val: number }
    | {
          readonly type: 'chartTrackingRefBased';
          readonly uri: typeof chartUri;
          readonly val: boolean;
      }
    | UnknownExtension;

/** p:showPr 的放映扩展，独立保留浏览模式状态栏、激光笔颜色和媒体控件声明。 @public */
export type ShowPropertiesExtension =
    | {
          readonly type: 'browseMode';
          readonly uri: typeof browseUri;
          readonly showStatus: boolean | undefined;
      }
    | { readonly type: 'laserClr'; readonly uri: typeof laserUri; readonly color: DrawingColor }
    | { readonly type: 'showMediaCtrls'; readonly uri: typeof controlsUri; readonly val: boolean }
    | UnknownExtension;

function single<const T>(
    ctx: SlideContext,
    ns: string,
    name: string,
    parse: (child: XmlStartTag) => T,
): T {
    let result: T | undefined;
    ctx.r.readChildren((child) => {
        if (result !== undefined || child.namespace !== ns || child.name !== name)
            ctx.fail(`Expected a single <${name}> in extension`);
        result = parse(child);
    });
    return ctx.required(result, `<${name}>`);
}

function leaf(ctx: SlideContext, tag: XmlStartTag) {
    ctx.r.readChildren((child) => {
        if (child.namespace === tag.namespace)
            ctx.fail(`Unexpected <${child.name}> in <${tag.name}>`);
    });
}

function booleanValue(ctx: SlideContext, tag: XmlStartTag): boolean {
    const val = ctx.required(ctx.bool(tag, 'val'), `${tag.name}/@val`);
    leaf(ctx, tag);
    return val;
}

export function readShowExtensions(ctx: SlideContext): readonly ShowPropertiesExtension[] {
    return readExtLst<ShowPropertiesExtension>(
        ctx.r,
        ctx.pmlNs,
        ctx.code,
        ctx.path,
        (_r, _tag, uri) => {
            switch (uri) {
                case browseUri:
                    return single(ctx, P14_NS, 'browseMode', (child) => {
                        const showStatus = ctx.bool(child, 'showStatus');
                        leaf(ctx, child);
                        return { type: 'browseMode', uri, showStatus };
                    });
                case laserUri:
                    // p14 架构固定引入 Transitional DrawingML，与宿主版本无关。
                    return single(ctx, P14_NS, 'laserClr', () => ({
                        type: 'laserClr',
                        uri,
                        color: readDrawingColor(
                            ctx.r,
                            DRAWINGML_MAIN_NS,
                            'laserClr',
                            'INVALID_DRAWING',
                            ctx.path,
                        ),
                    }));
                case controlsUri:
                    return single(ctx, P14_NS, 'showMediaCtrls', (child) => ({
                        type: 'showMediaCtrls',
                        uri,
                        val: booleanValue(ctx, child),
                    }));
                default:
                    return undefined;
            }
        },
    );
}

export function readPropertiesExtensions(
    ctx: SlideContext,
): readonly PresentationPropertiesExtension[] {
    return readExtLst<PresentationPropertiesExtension>(
        ctx.r,
        ctx.pmlNs,
        ctx.code,
        ctx.path,
        (_r, _tag, uri) => {
            switch (uri) {
                case chartUri:
                    return single(ctx, P15_NS, 'chartTrackingRefBased', (child) => ({
                        type: 'chartTrackingRefBased',
                        uri,
                        val: booleanValue(ctx, child),
                    }));
                case discardUri:
                    return single(ctx, P14_NS, 'discardImageEditData', (child) => ({
                        type: 'discardImageEditData',
                        uri,
                        val: booleanValue(ctx, child),
                    }));
                case dpiUri:
                    return single(ctx, P14_NS, 'defaultImageDpi', (child) => {
                        const raw = ctx.required(child.attr('val'), 'defaultImageDpi/@val');
                        const val =
                            parseUnsignedInt(raw) ?? ctx.fail('Invalid defaultImageDpi/@val');
                        leaf(ctx, child);
                        return { type: 'defaultImageDpi', uri, val };
                    });
                default:
                    return undefined;
            }
        },
    );
}
