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
        expect(extension).toMatchObject({ type: 'creationId', val: 744189232 });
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
    it('演示文稿与第 1 页共用备注母版，第 2 页无备注母版', () => {
        const pres = openNative('notes-slide/speaker-notes.pptx');
        const master = pres.parts.notesMaster();
        if (!master) expect.fail('缺少备注母版');
        expect(pres.slideAt(0)?.parts.notesMaster()).toBe(master);
        expect(pres.slideAt(1)?.parts.notesMaster()).toBeUndefined();
        expect(pres.parts.handoutMaster()).toBeUndefined();
        const theme = pres.parts.notesMasterTheme();
        expect(theme?.path).toBe('/ppt/theme/theme2.xml');
        expect(pres.slideAt(0)?.parts.notesMasterTheme()).toBe(theme);
        expect(pres.slideAt(1)?.parts.notesMasterTheme()).toBeUndefined();
        expect(pres.parts.handoutMasterTheme()).toBeUndefined();
        expect(pres.slideAt(0)?.parts.theme()?.path).toBe('/ppt/theme/theme1.xml');
        expect(master.path).toBe('/ppt/notesMasters/notesMaster1.xml');
        expect(master.xmlDocument().root.name).toBe('notesMaster');
        expect(master.cSld.bg).toMatchObject({ type: 'bgRef', idx: 1001 });
        expect(master.cSld.spTree.children).toMatchObject(
            ['hdr', 'dt', 'sldImg', 'body', 'ftr', 'sldNum'].map((type) => ({
                type: 'sp',
                nvPr: { ph: { type } },
            })),
        );
        expect(master.clrMap).toMatchObject({
            bg1: 'lt1',
            tx1: 'dk1',
            bg2: 'lt2',
            tx2: 'dk2',
            accent1: 'accent1',
            accent2: 'accent2',
            accent3: 'accent3',
            accent4: 'accent4',
            accent5: 'accent5',
            accent6: 'accent6',
            hlink: 'hlink',
            folHlink: 'folHlink',
        });
        expect(master.notesStyle?.lvl1pPr?.defRPr?.sz).toBe(1200);
        expect(master.notesStyle?.lvl9pPr?.marL).toBe(3657600);
        expect(master.hf).toBeUndefined();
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
