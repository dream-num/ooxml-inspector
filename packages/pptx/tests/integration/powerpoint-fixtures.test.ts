import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { openPresentation } from '../../src/index.js';

function loadFixture(relativePath: string): Uint8Array {
    return readFileSync(new URL(`../fixtures/${relativePath}`, import.meta.url));
}

describe('PowerPoint native fixtures: presentation.xml', () => {
    it('reads empty 0-slide widescreen presentation', () => {
        const pres = openPresentation(
            loadFixture('powerpoint-native/presentation/empty-widescreen.pptx'),
        );

        expect(pres.rawPart.path).toBe('/ppt/presentation.xml');
        expect(pres.slideCount).toBe(0);
        expect(pres.slideEntries).toEqual([]);
        expect(pres.firstSlideNum).toBe(1);
        expect(pres.parts.presentation.firstSlideNum).toBeUndefined();
        expect(pres.slideSize).toEqual({ cx: 12192000, cy: 6858000, type: undefined });
        expect(pres.notesSize).toEqual({ cx: 6858000, cy: 9144000 });
        expect(pres.parts.presentation.saveSubsetFonts).toBe(true);
        expect(pres.parts.presentation.autoCompressPictures).toBe(false);
        expect(pres.parts.presentation.sldMasterIds).toEqual([
            { id: 2147483648, rId: 'rId1', extLst: [] },
        ]);
        expect(pres.parts.coreProperties()?.creator).toBe('fixture');
        expect(pres.xmlDocument().findFirst('defaultTextStyle')).toBeDefined();
    });

    it('reads 2-slide 4:3 presentation with custom firstSlideNum', () => {
        const pres = openPresentation(
            loadFixture('powerpoint-native/presentation/slides-and-size.pptx'),
        );

        expect(pres.slideCount).toBe(2);
        expect(pres.slideEntries).toEqual([
            { index: 0, id: 256, rId: 'rId2' },
            { index: 1, id: 257, rId: 'rId3' },
        ]);
        expect(pres.firstSlideNum).toBe(3);
        expect(pres.parts.presentation.firstSlideNum).toBe(3);
        expect(pres.slideSize).toEqual({ cx: 9144000, cy: 6858000, type: 'screen4x3' });
        expect(pres.notesSize).toEqual({ cx: 6858000, cy: 9144000 });
        expect(pres.parts.coreProperties()?.creator).toBe('fixture');
    });
});
