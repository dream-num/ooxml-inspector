import { parseUnsignedInt } from '../../common/xml-attr.js';
import type { SlideContext } from '../common-slide/context.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { P14_NS } from '../shared/p14.js';

const discardUri = '{E76CE94A-603C-4142-B9EB-6D1370010A27}';
const dpiUri = '{D31A062A-798A-4329-ABDD-BBA856620510}';

/** 演示文稿属性 Part 的根级扩展。图片设置保留保存时的声明，不推算实际图片分辨率。 @public */
export type PresentationPropertiesExtension =
    | {
          readonly type: 'discardImageEditData';
          readonly uri: typeof discardUri;
          readonly val: boolean;
      }
    | { readonly type: 'defaultImageDpi'; readonly uri: typeof dpiUri; readonly val: number }
    | UnknownExtension;

export function readPropertiesExtensions(
    ctx: SlideContext,
): readonly PresentationPropertiesExtension[] {
    return readExtLst(ctx.r, ctx.pmlNs, ctx.code, ctx.path, (r, _tag, uri) => {
        if (uri !== discardUri && uri !== dpiUri) return;
        const name = uri === discardUri ? 'discardImageEditData' : 'defaultImageDpi';
        let result: PresentationPropertiesExtension | undefined;
        r.readChildren((child) => {
            if (result || child.namespace !== P14_NS || child.name !== name)
                ctx.fail(`Expected a single <p14:${name}> in image extension`);
            if (uri === discardUri) {
                result = {
                    type: 'discardImageEditData',
                    uri,
                    val: ctx.required(ctx.bool(child, 'val'), `${name}/@val`),
                };
            } else {
                const raw = ctx.required(child.attr('val'), `${name}/@val`);
                result = {
                    type: 'defaultImageDpi',
                    uri,
                    val: parseUnsignedInt(raw) ?? ctx.fail('Invalid defaultImageDpi/@val'),
                };
            }
            r.readChildren((nested) => {
                if (nested.namespace === P14_NS)
                    ctx.fail(`Unexpected <p14:${nested.name}> in <p14:${name}>`);
            });
        });
        return ctx.required(result, `<p14:${name}>`);
    });
}
