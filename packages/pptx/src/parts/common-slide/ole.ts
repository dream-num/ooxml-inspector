import type { XmlStartTag } from '@ooxml-inspector/xml';
import { PRESENTATION_STRICT_NS } from '../../common/namespace.js';
import { parseSignedInt, trimXmlWs } from '../../common/xml-attr.js';
import { MC_NS, checkBranchAttributes, isAlternate, readRequires } from '../shared/alternate.js';
import type { SlideContext } from './context.js';
import type {
    PictureObject,
    SlideControl,
    SlideOleAlternateContent,
    SlideOleObject,
} from './types.js';

export type ReadPreview = (tag: XmlStartTag) => PictureObject;
const MAX_DEPTH = 32;
function readSource(ctx: SlideContext, tag: XmlStartTag): SlideOleObject['source'] {
    let extLst: SlideOleObject['source']['extLst'];
    ctx.sequence(
        tag,
        ['extLst'],
        (child) => {
            if (child.attr('mod') !== undefined) ctx.fail('Unexpected mod on OLE extLst');
            extLst = ctx.extensions();
        },
        { pmlOnly: true },
    );
    return tag.name === 'embed'
        ? {
              type: 'embed',
              followColorScheme: ctx.enumAttr(tag, 'followColorScheme', [
                  'none',
                  'full',
                  'textAndBackground',
              ]),
              extLst,
          }
        : { type: 'link', updateAutomatic: ctx.bool(tag, 'updateAutomatic'), extLst };
}

function previewSize(ctx: SlideContext, tag: XmlStartTag, key: string) {
    const raw = tag.attr(key);
    if (raw === undefined) return undefined;
    const value = parseSignedInt(raw);
    if (value === undefined || value < 0) ctx.fail(`Invalid ${tag.name}/@${key}`);
    return value;
}

/** p:control 与 p:oleObj 共用 AG_Ole 属性组，控件不要求 embed/link 子项。 */
export function readControls(ctx: SlideContext, readPreview: ReadPreview): readonly SlideControl[] {
    const controls: SlideControl[] = [];
    ctx.r.readChildren((tag) => {
        if (tag.namespace !== ctx.pmlNs) return;
        if (tag.name !== 'control') ctx.fail(`Unexpected <${tag.name}> in controls`);
        const spid = tag.attr('spid');
        if (ctx.pmlNs === PRESENTATION_STRICT_NS && spid !== undefined)
            ctx.fail('Unexpected spid on Strict control');
        let pic: PictureObject | undefined;
        let extLst: SlideControl['extLst'];
        ctx.sequence(
            tag,
            ['extLst', 'pic'],
            (child, key) => {
                if (key === 'pic') pic = readPreview(child);
                else {
                    if (child.attr('mod') !== undefined)
                        ctx.fail('Unexpected mod on control extLst');
                    extLst = ctx.extensions();
                }
            },
            { pmlOnly: true },
        );
        controls.push({
            spid,
            name: tag.attr('name'),
            showAsIcon: ctx.bool(tag, 'showAsIcon'),
            rId: tag.attr('id', ctx.relNs),
            imgW: previewSize(ctx, tag, 'imgW'),
            imgH: previewSize(ctx, tag, 'imgH'),
            extLst,
            pic,
        });
    });
    return controls;
}

function readOleObject(
    ctx: SlideContext,
    tag: XmlStartTag,
    readPreview: ReadPreview,
    inChoice: boolean,
): SlideOleObject {
    const strict = ctx.pmlNs === PRESENTATION_STRICT_NS;
    const spid = tag.attr('spid');
    if (strict && spid !== undefined) ctx.fail('Unexpected spid on Strict oleObj');
    const rId = tag.attr('id', ctx.relNs);
    let source: SlideOleObject['source'] | undefined;
    let pic: PictureObject | undefined;
    ctx.sequence(
        tag,
        ['#source', 'pic'],
        (child, key) => {
            if (key === '#source') source = readSource(ctx, child);
            else pic = readPreview(child);
        },
        {
            pmlOnly: true,
            required: ['#source'],
            classify: (child) =>
                child.name === 'embed' || child.name === 'link' ? '#source' : undefined,
        },
    );
    const declaration = ctx.required(source, 'embed or link');
    // PowerPoint 的 VML Choice 可不带预览或关系。仅对实测的直接声明及回退中的嵌入对象收紧约束。
    const requiresPayload =
        !strict && !inChoice && declaration.type === 'embed' && !trimXmlWs(spid ?? '');
    if ((strict || requiresPayload) && !pic) ctx.fail('Missing pic in oleObj');
    if (requiresPayload && (rId === undefined || !trimXmlWs(rId)))
        ctx.fail('Missing r:id in embedded oleObj');
    return {
        type: 'oleObj',
        spid,
        name: tag.attr('name'),
        progId: tag.attr('progId'),
        showAsIcon: ctx.bool(tag, 'showAsIcon'),
        rId,
        imgW: previewSize(ctx, tag, 'imgW'),
        imgH: previewSize(ctx, tag, 'imgH'),
        source: declaration,
        pic,
    };
}

export function readOleEntry(
    ctx: SlideContext,
    tag: XmlStartTag,
    readPreview: ReadPreview,
    inChoice: boolean,
    uri: string,
    depth = 0,
): SlideOleObject | SlideOleAlternateContent | undefined {
    if (tag.namespace === ctx.pmlNs && tag.name === 'oleObj')
        return readOleObject(ctx, tag, readPreview, inChoice);
    if (!isAlternate(tag)) return undefined;
    // 达到搜索上限后只对明确声明 OLE 的宿主报错，其他未知载荷由 xmlDocument() 兜底。
    if (depth >= MAX_DEPTH) {
        if (
            uri === 'http://schemas.openxmlformats.org/presentationml/2006/ole' ||
            uri === 'http://purl.oclc.org/ooxml/presentationml/ole'
        )
            ctx.fail(`OLE nesting exceeds ${MAX_DEPTH}`);
        return undefined;
    }
    // graphicData 也可承载其他未建模内容。先读取声明，发现 OLE 后才校验包装。
    type Entry = SlideOleObject | SlideOleAlternateContent;
    const branches: { tag: XmlStartTag; oleObjects: Entry[] }[] = [];
    ctx.r.readChildren((branch) => {
        if (branch.namespace !== MC_NS && branch.namespace !== ctx.pmlNs) return;
        const oleObjects: Entry[] = [];
        branches.push({ tag: branch, oleObjects });
        if (branch.namespace !== MC_NS || (branch.name !== 'Choice' && branch.name !== 'Fallback'))
            return;
        ctx.r.readChildren((child) => {
            const item = readOleEntry(
                ctx,
                child,
                readPreview,
                inChoice || branch.name === 'Choice',
                uri,
                depth + 1,
            );
            if (item) oleObjects.push(item);
        });
    });
    if (!branches.some(({ oleObjects }) => oleObjects.length)) return undefined;
    checkBranchAttributes(ctx, tag);
    const choices: SlideOleAlternateContent['choices'][number][] = [];
    let fallback: SlideOleAlternateContent['fallback'];
    for (const { tag: branch, oleObjects } of branches) {
        if (branch.namespace !== MC_NS) ctx.fail(`Unexpected <${branch.name}> in AlternateContent`);
        checkBranchAttributes(ctx, branch);
        if (branch.name === 'Choice' && !fallback)
            choices.push({ ...readRequires(ctx, branch), oleObjects });
        else if (branch.name === 'Fallback' && choices.length && !fallback)
            fallback = { oleObjects };
        else ctx.fail(`Unexpected <mc:${branch.name}> in <mc:AlternateContent>`);
    }
    if (!choices.length) ctx.fail('Missing <mc:Choice> in <mc:AlternateContent>');
    return { type: 'alternateContent', choices, fallback };
}
