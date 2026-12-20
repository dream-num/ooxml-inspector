import { readFileSync } from 'node:fs';
import { expect, it } from 'vitest';
import { openPresentation } from '../../src/index.js';

it('读取 PowerPoint 基本列表的四个图示关系', () => {
    const pres = openPresentation(
        readFileSync(
            new URL('../fixtures/powerpoint-native/common-slide/basic-list.pptx', import.meta.url),
        ),
    );
    const frame = pres
        .slideAt(0)
        ?.parts.slide.cSld.spTree.children.find((o) => o.type === 'graphicFrame');
    expect(frame?.graphic.diagramRelIds).toEqual([
        { dm: 'rId2', lo: 'rId3', qs: 'rId4', cs: 'rId5' },
    ]);
    expect(pres.diagnostics()).toEqual([]);
});
