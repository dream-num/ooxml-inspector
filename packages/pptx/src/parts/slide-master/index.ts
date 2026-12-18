import type { ColorMapping } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlPartModel } from '../../common/part-base.js';
import { parseUnsignedInt, trimXmlWs } from '../../common/xml-attr.js';
import type { SlideContext } from '../common-slide/context.js';
import { readCommonSlideData } from '../common-slide/index.js';
import type { CommonSlideData } from '../common-slide/index.js';
import { readColorMapping } from '../shared/color-map.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readHeaderFooter } from '../shared/header-footer.js';
import type { SlideHeaderFooter } from '../shared/header-footer.js';
import { readLayoutOrMaster } from '../shared/layout-master.js';

/** 母版根级与版式引用的扩展条目。 @public */
export type SlideMasterExtension = UnknownExtension;

/** 母版中的版式引用（CT_SlideLayoutIdListEntry）。 @public */
export interface SlideLayoutIdEntry {
    readonly id: number | undefined;
    readonly rId: string;
    readonly extLst: readonly SlideMasterExtension[];
}

/** 幻灯片母版（CT_SlideMaster）的原始声明。 @public */
export interface SlideMasterPart extends XmlPartModel {
    readonly cSld: CommonSlideData;
    readonly clrMap: ColorMapping;
    readonly sldLayoutIds: readonly SlideLayoutIdEntry[];
    readonly hf: SlideHeaderFooter | undefined;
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
        let extLst: readonly SlideMasterExtension[] = [];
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
    return readLayoutOrMaster(part, 'sldMaster', (ctx, root) => {
        const { r, pmlNs, code, path } = ctx;
        const preserve = ctx.bool(root, 'preserve');
        let cSld: CommonSlideData | undefined;
        let clrMap: ColorMapping | undefined;
        let sldLayoutIds: readonly SlideLayoutIdEntry[] = [];
        let hf: SlideHeaderFooter | undefined;
        let extensions = ctx.modifiedExtensions();
        ctx.sequence(
            root,
            order,
            (child) => {
                switch (child.name) {
                    case 'cSld':
                        cSld = readCommonSlideData(r, child, pmlNs, code, path);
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
                    case 'extLst':
                        extensions = ctx.modifiedExtensions(child);
                        break;
                    default:
                        r.skipElement();
                }
            },
            { pmlOnly: true, required: ['cSld', 'clrMap'] },
        );
        return {
            cSld: ctx.required(cSld, '<cSld>'),
            clrMap: ctx.required(clrMap, '<clrMap>'),
            sldLayoutIds,
            hf,
            preserve,
            ...extensions,
        };
    });
}
