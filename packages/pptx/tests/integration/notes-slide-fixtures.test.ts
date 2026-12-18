import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { openPresentation } from '../../src/index.js';

function openNative(path: string) {
    return openPresentation(
        readFileSync(new URL(`../fixtures/powerpoint-native/${path}`, import.meta.url)),
    );
}

describe('PowerPoint 原生备注页', () => {
    it('仅第 1 页含备注，保留图像、两段正文、页码字段与画布扩展', () => {
        const pres = openNative('notes-slide/speaker-notes.pptx');
        expect(pres.parts.presentation.notesMasterId?.rId).toBe('rId4');
        const [first, second] = pres.slides();
        if (!first || !second) expect.fail('缺少幻灯片');
        expect(second.parts.notesSlide()).toBeUndefined();
        const notes = first.parts.notesSlide();
        if (!notes) expect.fail('缺少第 1 页备注');
        expect(notes).toMatchObject({
            path: '/ppt/notesSlides/notesSlide1.xml',
            showMasterSp: undefined,
            showMasterPhAnim: undefined,
            clrMapOvr: { type: 'master' },
            extLst: [],
            extLstMod: undefined,
        });
        expect(notes.xmlDocument().root.name).toBe('notes');
        const [extension] = notes.cSld.extLst;
        expect(extension?.uri).toBe('{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}');
        expect(extension?.node.children()[0]).toMatchObject({
            name: 'creationId',
            namespace: 'http://schemas.microsoft.com/office/powerpoint/2010/main',
        });
        expect(notes.cSld.spTree.children).toMatchObject([
            { type: 'sp', nvPr: { ph: { type: 'sldImg' } }, txBody: undefined },
            {
                type: 'sp',
                nvPr: { ph: { type: 'body', idx: 1 } },
                txBody: {
                    paragraphs: [
                        { runs: [{ type: 'r', t: 'Speaker note line 1' }] },
                        { runs: [{ type: 'r', t: 'Speaker note line 2' }] },
                    ],
                },
            },
            {
                type: 'sp',
                nvPr: { ph: { type: 'sldNum', sz: 'quarter', idx: 5 } },
                txBody: {
                    paragraphs: [{ runs: [{ type: 'fld', fieldType: 'slidenum', t: '3' }] }],
                },
            },
        ]);
    });
    it.each([
        'common-slide/shapes-and-background.pptx',
        'presentation/empty-widescreen.pptx',
        'presentation/slides-and-size.pptx',
    ])('%s 所有幻灯片均无备注关系', (path) => {
        for (const slide of openNative(path).slides())
            expect(slide.parts.notesSlide()).toBeUndefined();
    });
});
