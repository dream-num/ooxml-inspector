import type { ColorMapping, DrawingTextListStyle } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlStartTag } from '@ooxml-inspector/xml';
import type { XmlPartModel } from '../../common/part-base.js';
import { parseUnsignedInt, trimXmlWs } from '../../common/xml-attr.js';
import type { SlideContext } from '../common-slide/context.js';
import { readCommonSlideData } from '../common-slide/index.js';
import type { CommonSlideData } from '../common-slide/index.js';
import { readColorMapping } from '../shared/color-map.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { type GuideListExtension, readMasterExtensions } from '../shared/guides.js';
import { readHeaderFooter } from '../shared/header-footer.js';
import type { SlideHeaderFooter } from '../shared/header-footer.js';
import { readSlideRootWithVariant } from '../shared/slide-root.js';
import { readTextListStyle } from '../shared/text-list-style.js';
import type { SlideTiming } from '../shared/timing.js';
import {
    type SlideTransition,
    type SlideTransitionAlternateContent,
    readSlideSequence,
} from '../shared/transition.js';

/** 母版根级扩展条目。 @public */
export type SlideMasterExtension = UnknownExtension | GuideListExtension<'sldGuideLst'>;

/** 母版中的版式引用（CT_SlideLayoutIdListEntry）。 @public */
export interface SlideLayoutIdEntry {
    readonly id: number | undefined;
    readonly rId: string;
    readonly extLst: readonly UnknownExtension[];
}

/** 母版的标题、正文和其他文本样式（CT_SlideMasterTextStyles）。 @public */
export interface SlideMasterTextStyles {
    readonly titleStyle: DrawingTextListStyle | undefined;
    readonly bodyStyle: DrawingTextListStyle | undefined;
    readonly otherStyle: DrawingTextListStyle | undefined;
    readonly extLst: readonly UnknownExtension[];
}

/** 幻灯片母版（CT_SlideMaster）的原始声明。 @public */
export interface SlideMasterPart extends XmlPartModel {
    readonly cSld: CommonSlideData;
    readonly timing: SlideTiming | undefined;
    readonly transition: SlideTransition | SlideTransitionAlternateContent | undefined;
    readonly clrMap: ColorMapping;
    readonly sldLayoutIds: readonly SlideLayoutIdEntry[];
    readonly hf: SlideHeaderFooter | undefined;
    readonly txStyles: SlideMasterTextStyles | undefined;
    readonly preserve: boolean | undefined;
    readonly extLst: readonly SlideMasterExtension[];
    readonly extLstMod: boolean | undefined;
}

function readLayoutIds(ctx: SlideContext): readonly SlideLayoutIdEntry[] {
    const entries: SlideLayoutIdEntry[] = [];
    const seen = new Set<number>();
    ctx.r.readChildren((entry) => {
        if (entry.namespace !== ctx.pmlNs) return;
        if (entry.name !== 'sldLayoutId')
            ctx.fail(`Unexpected <${entry.name}> in <sldLayoutIdLst>`);
        const raw = entry.attr('id');
        let id: number | undefined;
        if (raw !== undefined) {
            id = parseUnsignedInt(raw);
            if (id === undefined || id < 2147483648)
                ctx.fail(`Invalid sldLayoutId/@id ${JSON.stringify(raw)}`);
            if (seen.has(id)) ctx.fail(`Duplicate sldLayoutId/@id ${id}`);
            seen.add(id);
        }
        const rId = trimXmlWs(ctx.relId(entry));
        let extLst: readonly UnknownExtension[] = [];
        ctx.sequence(
            entry,
            ['extLst'],
            (child) => {
                if (child.attr('mod') !== undefined)
                    ctx.fail('Unexpected mod on sldLayoutId/extLst');
                extLst = ctx.extensions();
            },
            { pmlOnly: true },
        );
        entries.push({ id, rId, extLst });
    });
    return entries;
}

function readTextStyles(ctx: SlideContext, tag: XmlStartTag): SlideMasterTextStyles {
    let titleStyle: DrawingTextListStyle | undefined;
    let bodyStyle: DrawingTextListStyle | undefined;
    let otherStyle: DrawingTextListStyle | undefined;
    let extLst: readonly UnknownExtension[] = [];
    ctx.sequence(
        tag,
        ['titleStyle', 'bodyStyle', 'otherStyle', 'extLst'],
        (child) => {
            if (child.name === 'extLst') {
                if (child.attr('mod') !== undefined) ctx.fail('Unexpected mod on txStyles/extLst');
                extLst = ctx.extensions();
                return;
            }
            const style = readTextListStyle(ctx.r, child, ctx.dmlNs, ctx.code, ctx.path);
            if (child.name === 'titleStyle') titleStyle = style;
            else if (child.name === 'bodyStyle') bodyStyle = style;
            else otherStyle = style;
        },
        { pmlOnly: true },
    );
    return { titleStyle, bodyStyle, otherStyle, extLst };
}

const order = [
    'cSld',
    'clrMap',
    'sldLayoutIdLst',
    'transition',
    'timing',
    'hf',
    'txStyles',
    'extLst',
];

export function parseSlideMasterPart(part: Part): SlideMasterPart {
    return parseSlideMasterPartWithVariant(part).model;
}

export function parseSlideMasterPartWithVariant(part: Part): {
    model: SlideMasterPart;
    strict: boolean;
} {
    return readSlideRootWithVariant(part, 'sldMaster', (ctx, root) => {
        const { r, pmlNs, code, path } = ctx;
        const preserve = ctx.bool(root, 'preserve');
        let cSld: CommonSlideData | undefined;
        let clrMap: ColorMapping | undefined;
        let sldLayoutIds: readonly SlideLayoutIdEntry[] = [];
        let hf: SlideHeaderFooter | undefined;
        let txStyles: SlideMasterTextStyles | undefined;
        let extensions = readMasterExtensions(ctx, 'sldMaster');
        const sequence = readSlideSequence(ctx, root, order, ['cSld', 'clrMap'], (child) => {
            switch (child.name) {
                case 'cSld':
                    cSld = readCommonSlideData(ctx, child);
                    break;
                case 'clrMap':
                    clrMap = readColorMapping(r, child, ctx.dmlNs, code, path);
                    break;
                case 'sldLayoutIdLst':
                    sldLayoutIds = readLayoutIds(ctx);
                    break;
                case 'hf':
                    hf = readHeaderFooter(ctx, child);
                    break;
                case 'txStyles':
                    txStyles = readTextStyles(ctx, child);
                    break;
                case 'extLst':
                    extensions = readMasterExtensions(ctx, 'sldMaster', child);
                    break;
                default:
                    r.skipElement();
            }
        });
        return {
            cSld: ctx.required(cSld, '<cSld>'),
            ...sequence,
            clrMap: ctx.required(clrMap, '<clrMap>'),
            sldLayoutIds,
            hf,
            txStyles,
            preserve,
            ...extensions,
        };
    });
}
