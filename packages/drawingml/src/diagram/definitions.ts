import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { DrawingExtension } from '../common/ext-lst.js';
import { trimXmlWs } from '../common/values.js';
import type { DiagramContext } from './context.js';

/** 图示定义的本地化标题或说明。 @public */
export interface DiagramDescription {
    readonly lang: string | undefined;
    readonly val: string;
}

/** 图示定义的类别与优先级。 @public */
export interface DiagramCategory {
    readonly type: string;
    readonly pri: number;
}

/** 图示定义文件共有的描述字段。 */
export interface DefinitionFields<T = never> {
    readonly uniqueId: string | undefined;
    readonly minVer: string | undefined;
    readonly title: readonly DiagramDescription[];
    readonly desc: readonly DiagramDescription[];
    readonly catLst: readonly DiagramCategory[] | undefined;
    readonly extLst: readonly (DrawingExtension | T)[] | undefined;
}

function description(ctx: DiagramContext, tag: XmlStartTag): DiagramDescription {
    const val = ctx.required(tag.attr('val'), `${tag.name}/@val`);
    const lang = tag.attr('lang');
    ctx.empty();
    return { val, lang };
}

function category(ctx: DiagramContext, tag: XmlStartTag): DiagramCategory {
    const type = trimXmlWs(ctx.required(tag.attr('type'), 'cat/@type'));
    const pri = ctx.uint(tag, 'pri');
    ctx.empty();
    return { type, pri };
}

/** 在统一的标题、说明、类别与扩展之间读取各定义自己的载荷。 */
export function readDefinition<T = never>(
    ctx: DiagramContext,
    root: XmlStartTag,
    order: readonly string[],
    read: (tag: XmlStartTag) => void,
    readExtensions?: (ctx: DiagramContext) => readonly (DrawingExtension | T)[],
): DefinitionFields<T> {
    const uniqueId = root.attr('uniqueId');
    const minVer = root.attr('minVer');
    const title: DiagramDescription[] = [];
    const desc: DiagramDescription[] = [];
    let catLst: DefinitionFields['catLst'];
    let extLst: DefinitionFields<T>['extLst'];
    ctx.sequence(
        ['title', 'desc', 'catLst', ...order, 'extLst'],
        (child) => {
            switch (child.name) {
                case 'title':
                    title.push(description(ctx, child));
                    break;
                case 'desc':
                    desc.push(description(ctx, child));
                    break;
                case 'catLst':
                    catLst = ctx.readList('cat', (tag) => category(ctx, tag));
                    break;
                case 'extLst':
                    extLst = readExtensions ? readExtensions(ctx) : ctx.extensions();
                    break;
                default:
                    read(child);
            }
        },
        ['title', 'desc', 'styleLbl'],
    );
    return { uniqueId, minVer, title, desc, catLst, extLst };
}
