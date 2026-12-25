import type { Part } from '@ooxml-inspector/opc';
import type { XmlPartModel } from '../../common/part-base.js';
import { readCommonSlideData } from '../common-slide/index.js';
import type { CommonSlideData } from '../common-slide/index.js';
import { readColorMappingOverride } from '../shared/color-map.js';
import type { ColorMappingOverride } from '../shared/color-map.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readSlideRootWithVariant } from '../shared/slide-root.js';

/** 备注页根级扩展条目。 @public */
export type NotesSlideExtension = UnknownExtension;

/** 备注页（CT_NotesSlide）的原始声明。 @public */
export interface NotesSlidePart extends XmlPartModel {
    readonly cSld: CommonSlideData;
    readonly clrMapOvr: ColorMappingOverride | undefined;
    readonly showMasterSp: boolean | undefined;
    readonly showMasterPhAnim: boolean | undefined;
    readonly extLst: readonly NotesSlideExtension[];
    readonly extLstMod: boolean | undefined;
}

export function parseNotesSlidePart(part: Part): NotesSlidePart {
    return parseNotesSlidePartWithVariant(part).model;
}

export function parseNotesSlidePartWithVariant(part: Part): {
    model: NotesSlidePart;
    strict: boolean;
} {
    return readSlideRootWithVariant(part, 'notes', (ctx, root) => {
        const { r, pmlNs, code, path } = ctx;
        for (const attr of root.attrs()) {
            if (!attr.namespace && attr.name !== 'showMasterSp' && attr.name !== 'showMasterPhAnim')
                ctx.fail(`Unexpected attribute ${attr.name} on <notes>`);
        }
        const showMasterSp = ctx.bool(root, 'showMasterSp');
        const showMasterPhAnim = ctx.bool(root, 'showMasterPhAnim');
        let cSld: CommonSlideData | undefined;
        let clrMapOvr: ColorMappingOverride | undefined;
        let extensions = ctx.modifiedExtensions();
        ctx.sequence(
            root,
            ['cSld', 'clrMapOvr', 'extLst'],
            (child) => {
                switch (child.name) {
                    case 'cSld':
                        cSld = readCommonSlideData(ctx, child);
                        break;
                    case 'clrMapOvr':
                        clrMapOvr = readColorMappingOverride(r, child, ctx.dmlNs, code, path);
                        break;
                    case 'extLst':
                        extensions = ctx.modifiedExtensions(child);
                        break;
                }
            },
            { pmlOnly: true, required: ['cSld'] },
        );
        return {
            cSld: ctx.required(cSld, '<cSld>'),
            clrMapOvr,
            showMasterSp,
            showMasterPhAnim,
            ...extensions,
        };
    });
}
