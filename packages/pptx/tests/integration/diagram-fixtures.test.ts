import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { openPresentation } from '../../src/index.js';

const fixture = readFileSync(
    new URL('../fixtures/powerpoint-native/common-slide/basic-list.pptx', import.meta.url),
);

it('打开时聚合关系诊断，按需加载幻灯片后追加其诊断，解引用缺失目标时仍报错', () => {
    const files = unzipSync(fixture);
    const rels = 'ppt/slides/_rels/slide1.xml.rels';
    const slide = 'ppt/slides/slide1.xml';
    const relationships = files[rels];
    const content = files[slide];
    if (!relationships || !content) throw new Error('缺少第一页或关系文件');
    files[rels] = strToU8(strFromU8(relationships).replace(' Target="../diagrams/data1.xml"', ''));
    files[slide] = strToU8(strFromU8(content).replace(' r:lo="rId3"', ''));

    const pres = openPresentation(zipSync(files));
    const opc = pres.rawPackage.diagnostics();
    expect(opc).toMatchObject([
        {
            code: 'MISSING_REQUIRED_ATTRIBUTE',
            path: `/${rels}`,
            element: 'Relationship',
            attribute: 'Target',
        },
    ]);
    expect(pres.diagnostics()).toEqual(opc);
    const parts = pres.slideAt(0)?.parts;
    expect(parts?.slide.diagnostics).toMatchObject([{ element: 'relIds', attribute: 'lo' }]);
    expect(() => parts?.diagramData()).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING', path: `/${slide}` }),
    );
    expect(pres.diagnostics()).toEqual([...opc, ...(parts?.slide.diagnostics ?? [])]);
});

it('读取 PowerPoint 基本列表的四个图示关系', () => {
    const pres = openPresentation(fixture);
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

it.each([
    { missing: ['lo', 'qs'] },
    { missing: ['lo', 'cs'] },
    { missing: ['qs', 'cs'] },
    { missing: ['lo', 'qs', 'cs'] },
])('缺少 $missing 时逐项诊断，不从关系表推断引用', ({ missing }) => {
    const files = unzipSync(fixture);
    const path = 'ppt/slides/slide1.xml';
    const slide = files[path];
    if (!slide) throw new Error('缺少第一页');
    const xml = strFromU8(slide);
    files[path] = strToU8(
        xml.replace(/ r:(lo|qs|cs)="[^"]*"/g, (attr, key) => (missing.includes(key) ? '' : attr)),
    );
    const pres = openPresentation(zipSync(files));
    const parts = pres.slideAt(0)?.parts;
    expect(parts?.diagramData()).toHaveLength(1);
    expect(parts?.diagramDrawings()).toHaveLength(1);
    expect(parts?.diagramLayouts()).toHaveLength(missing.includes('lo') ? 0 : 1);
    expect(parts?.diagramQuickStyles()).toHaveLength(missing.includes('qs') ? 0 : 1);
    expect(parts?.diagramColors()).toHaveLength(missing.includes('cs') ? 0 : 1);
    const frame = parts?.slide.cSld.spTree.children.find((o) => o.type === 'graphicFrame');
    expect(frame?.graphic.diagramRelIds).toStrictEqual([
        {
            dm: 'rId2',
            lo: missing.includes('lo') ? undefined : 'rId3',
            qs: missing.includes('qs') ? undefined : 'rId4',
            cs: missing.includes('cs') ? undefined : 'rId5',
        },
    ]);
    expect(pres.diagnostics()).toMatchObject(
        missing.map((attribute) => ({
            code: 'MISSING_REQUIRED_ATTRIBUTE',
            element: 'relIds',
            path: `/${path}`,
            attribute,
        })),
    );
    for (const diagnostic of pres.diagnostics()) expect(diagnostic).not.toHaveProperty('rawValue');
});
