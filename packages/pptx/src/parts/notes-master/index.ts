import type { ColorMapping, DrawingTextListStyle } from '@ooxml-inspector/drawingml';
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
import { readTextListStyle } from '../shared/text-list-style.js';

/** 备注母版根级扩展条目。 @public */
export type NotesMasterExtension = UnknownExtension | GuideListExtension<'sldGuideLst'>;

/** 备注母版（CT_NotesMaster）的原始声明。 @public */
export interface NotesMasterPart extends XmlPartModel {
    readonly cSld: CommonSlideData;
    readonly clrMap: ColorMapping;
    readonly hf: SlideHeaderFooter | undefined;
    readonly notesStyle: DrawingTextListStyle | undefined;
    readonly extLst: readonly NotesMasterExtension[];
    readonly extLstMod: boolean | undefined;
}

export function parseNotesMasterPart(part: Part): NotesMasterPart {
    return readSlideRoot(part, 'notesMaster', (ctx, root) => {
        const { r, pmlNs, code, path } = ctx;
        let cSld: CommonSlideData | undefined;
        let clrMap: ColorMapping | undefined;
        let hf: SlideHeaderFooter | undefined;
        let notesStyle: DrawingTextListStyle | undefined;
        let extensions = readMasterExtensions(ctx, 'notesMaster');
        ctx.sequence(
            root,
            ['cSld', 'clrMap', 'hf', 'notesStyle', 'extLst'],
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
                    case 'notesStyle':
                        notesStyle = readTextListStyle(r, child, ctx.dmlNs, code, path);
                        break;
                    case 'extLst':
                        extensions = readMasterExtensions(ctx, 'notesMaster', child);
                        break;
                }
            },
            { pmlOnly: true, required: ['cSld', 'clrMap'] },
        );
        return {
            cSld: ctx.required(cSld, '<cSld>'),
            clrMap: ctx.required(clrMap, '<clrMap>'),
            hf,
            notesStyle,
            ...extensions,
        };
    });
}
