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
    const data = pres.slideAt(0)?.parts.diagramData()[0];
    expect(data?.path).toBe('/ppt/diagrams/data1.xml');
    expect(data?.ptLst).toHaveLength(26);
    expect(data?.ptLst[1]?.prSet).toMatchObject({ phldr: true, phldrT: '[文本]' });
    expect(data?.cxnLst).toHaveLength(20);
    expect(data?.cxnLst?.[1]?.srcId).toBe(data?.ptLst[0]?.modelId);
    expect(data?.extLst?.[0]?.uri).toBe('http://schemas.microsoft.com/office/drawing/2008/diagram');
    expect(pres.diagnostics()).toEqual([]);
});
