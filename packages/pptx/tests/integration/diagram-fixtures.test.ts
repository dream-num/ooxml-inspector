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
    const colors = pres.slideAt(0)?.parts.diagramColors()[0];
    expect(colors?.styleLbl).toHaveLength(49);
    expect(colors?.styleLbl[0]?.fillClrLst).toMatchObject({
        meth: 'repeat',
        colors: [{ type: 'schemeClr', val: 'accent1' }],
    });
    const style = pres.slideAt(0)?.parts.diagramQuickStyles()[0];
    expect(style?.styleLbl).toHaveLength(49);
    expect(style?.scene3d?.camera.prst).toBe('orthographicFront');
    expect(style?.styleLbl[0]?.style?.lnRef.idx).toBe(2);
    const layout = pres.slideAt(0)?.parts.diagramLayouts()[0];
    expect(layout?.sampData?.dataModel?.ptLst).toHaveLength(6);
    expect(layout?.layoutNode.children.map((e) => e.kind)).toEqual([
        'varLst',
        'choose',
        'shape',
        'presOf',
        'constrLst',
        'ruleLst',
        'forEach',
    ]);
    expect(layout?.layoutNode.children[2]).toMatchObject({ blip: '', adjLst: [] });
    expect(data?.extLst?.[0]).toMatchObject({ type: 'dataModelExt', relId: 'rId6' });
    const drawing = pres.slideAt(0)?.parts.diagramDrawings()[0];
    expect(drawing?.path).toBe('/ppt/diagrams/drawing1.xml');
    expect(drawing?.spTree.children).toHaveLength(5);
    expect(drawing?.spTree.children[0]).toMatchObject({
        type: 'sp',
        modelId: '{7FC2A42B-3A54-7942-8740-758ADCB8F993}',
        cNvPr: { id: 0 },
    });
    expect(pres.diagnostics()).toEqual([]);
});
