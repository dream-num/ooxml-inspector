import type { ColorMapping } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlPartModel } from '../../common/part-base.js';
import { readCommonSlideData } from '../common-slide/index.js';
import type { CommonSlideData } from '../common-slide/index.js';
import { readColorMapping } from '../shared/color-map.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { type GuideListExtension, readMasterExtensions } from '../shared/guides.js';
import { readHeaderFooter } from '../shared/header-footer.js';
import type { SlideHeaderFooter } from '../shared/header-footer.js';
import { readSlideRoot } from '../shared/slide-root.js';

/** 讲义母版根级扩展条目。 @public */
export type HandoutMasterExtension = UnknownExtension | GuideListExtension<'sldGuideLst'>;

/** 讲义母版（CT_HandoutMaster）的原始声明。 @public */
export interface HandoutMasterPart extends XmlPartModel {
    readonly cSld: CommonSlideData;
    readonly clrMap: ColorMapping;
    readonly hf: SlideHeaderFooter | undefined;
    readonly extLst: readonly HandoutMasterExtension[];
    readonly extLstMod: boolean | undefined;
}

export function parseHandoutMasterPart(part: Part): HandoutMasterPart {
    return readSlideRoot(part, 'handoutMaster', (ctx, root) => {
        const { r, pmlNs, code, path } = ctx;
        let cSld: CommonSlideData | undefined;
        let clrMap: ColorMapping | undefined;
        let hf: SlideHeaderFooter | undefined;
        let extensions = readMasterExtensions(ctx, 'handoutMaster');
        ctx.sequence(
            root,
            ['cSld', 'clrMap', 'hf', 'extLst'],
            (child) => {
                switch (child.name) {
                    case 'cSld':
                        cSld = readCommonSlideData(ctx, child);
                        break;
                    case 'clrMap':
                        clrMap = readColorMapping(r, child, ctx.dmlNs, code, path);
                        break;
                    case 'hf':
                        hf = readHeaderFooter(ctx, child);
                        break;
                    case 'extLst':
                        extensions = readMasterExtensions(ctx, 'handoutMaster', child);
                        break;
                }
            },
            { pmlOnly: true, required: ['cSld', 'clrMap'] },
        );
        return {
            cSld: ctx.required(cSld, '<cSld>'),
            clrMap: ctx.required(clrMap, '<clrMap>'),
            hf,
            ...extensions,
        };
    });
}
