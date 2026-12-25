import type { DrawingHyperlink, DrawingTextBody } from '@ooxml-inspector/drawingml';
import { isOfficeRelType } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import type { FSlide } from './index.js';
import type { ObjectContext } from './objects.js';

/** 画布对象或文本片段上的超链接与动作，保留原始动作字符串。 @public */
export interface FHyperlink {
    /** 宿主关系的外部 URL 或规范化内部 Part 路径。省略或置空 r:id 时为 undefined。 */
    readonly target: string | undefined;
    /** 仅当关系显式指向外部时为 true。 */
    readonly isExternal: boolean;
    readonly action: string | undefined;
    readonly tooltip: string | undefined;
    readonly invalidUrl: string | undefined;
    readonly tgtFrame: string | undefined;
    readonly partModel: DrawingHyperlink;

    /** 沿内部 slide 关系按需加载本演示文稿中的目标页。多个条目匹配时取文档顺序首项，未命中时返回 undefined。 */
    targetSlide(): FSlide | undefined;
}

/** 文本片段上直接声明的单个超链接。 @public */
export interface FTextHyperlink {
    readonly trigger: 'click' | 'mouseOver';
    /** a:r 或 a:fld 的原文，域省略文本时为空字符串。 */
    readonly text: string;
    readonly hyperlink: FHyperlink;
}

export function resolveHyperlink(
    partModel: DrawingHyperlink,
    { rawPart, errorCode, slideByPath }: ObjectContext,
): FHyperlink {
    const { rId, action, tooltip, invalidUrl, tgtFrame } = partModel;
    const fields = { action, tooltip, invalidUrl, tgtFrame, partModel };
    if (rId === undefined || rId === '') {
        return { ...fields, target: undefined, isExternal: false, targetSlide: () => undefined };
    }

    const rel = rawPart.relationship(rId);
    const jump = action?.split('?', 1)[0] === 'ppaction://hlinksldjump';
    const isExternal = rel?.targetMode === 'External';
    const isSlide = rel !== undefined && !isExternal && isOfficeRelType(rel.type, 'slide');
    if (!rel || (jump && !isSlide)) {
        throw new PptxError(
            errorCode,
            `Invalid hyperlink relationship ${JSON.stringify(rId)} in ${rawPart.path}`,
            { path: rawPart.path },
        );
    }
    const path = isExternal ? undefined : rawPart.resolveRelTarget(rId);
    // 指定页动作只检查 OPC 目标存在，解析幻灯片留给 targetSlide()。
    if (jump && !rawPart.resolveRel(rId)) {
        throw new PptxError(
            errorCode,
            `Missing slide target for ${JSON.stringify(rId)} in ${rawPart.path}`,
            { path: path ?? rawPart.path },
        );
    }
    return {
        ...fields,
        target: path ?? rel.target,
        isExternal,
        targetSlide: () => (isSlide && path !== undefined ? slideByPath(path) : undefined),
    };
}

export function collectTextHyperlinks(
    body: DrawingTextBody | undefined,
    context: ObjectContext,
): readonly FTextHyperlink[] {
    const links: FTextHyperlink[] = [];
    for (const { runs } of body?.paragraphs ?? []) {
        for (const run of runs) {
            if (run.type === 'br' || !run.rPr) continue;
            const { hlinkClick, hlinkMouseOver } = run.rPr;
            const text = run.t ?? '';
            if (hlinkClick) {
                links.push({
                    trigger: 'click',
                    text,
                    hyperlink: resolveHyperlink(hlinkClick, context),
                });
            }
            if (hlinkMouseOver) {
                links.push({
                    trigger: 'mouseOver',
                    text,
                    hyperlink: resolveHyperlink(hlinkMouseOver, context),
                });
            }
        }
    }
    return links;
}
