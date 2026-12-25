import { readFileSync } from 'node:fs';
import { drawingTextBodyToPlainText } from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { PRESENTATION_NS } from '../../src/common/namespace.js';
import { openPresentation } from '../../src/index.js';
import { SlideContext } from '../../src/parts/common-slide/context.js';
import { readCommonSlideData } from '../../src/parts/common-slide/index.js';
import type { CommonSlideData, ShapeTreeObject } from '../../src/parts/common-slide/index.js';

const pkg = openPackage(
    readFileSync(
        new URL(
            '../fixtures/powerpoint-native/common-slide/shapes-and-background.pptx',
            import.meta.url,
        ),
    ),
);
function canvas(path: string): CommonSlideData {
    const part = pkg.part(path);
    if (!part) throw new Error(`找不到 ${path}`);
    return readXmlBytes(part.bytes(), (r) => {
        r.readRoot();
        let slide: CommonSlideData | undefined;
        r.readChildren((tag) => {
            if (tag.namespace === PRESENTATION_NS && tag.name === 'cSld')
                slide = readCommonSlideData(
                    new SlideContext(r, PRESENTATION_NS, 'INVALID_PRESENTATION', path),
                    tag,
                );
        });
        if (!slide) throw new Error(`${path} 缺少公共画布`);
        return slide;
    });
}
function text(item: ShapeTreeObject | undefined) {
    return item?.type === 'sp' && item.txBody ? drawingTextBodyToPlainText(item.txBody) : undefined;
}

describe('PowerPoint 原生画布', () => {
    it('第一页保留标题、副标题、自选形状、连接线和创建标识', () => {
        const slide = canvas('/ppt/slides/slide1.xml');
        expect(slide.spTree.children).toMatchObject([
            {
                type: 'sp',
                cNvSpPr: { spLocks: { noGrp: true } },
                nvPr: { ph: { type: 'ctrTitle', idx: undefined } },
            },
            {
                type: 'sp',
                cNvSpPr: { spLocks: { noGrp: true } },
                nvPr: { ph: { type: 'subTitle', idx: 1 } },
            },
            {
                type: 'sp',
                cNvPr: { name: 'Shape_0' },
                cNvSpPr: { txBox: undefined },
                spPr: { prstGeom: { prst: 'roundRect' } },
            },
            {
                type: 'cxnSp',
                cNvPr: { name: '直线箭头连接符 6' },
                cNvCxnSpPr: {
                    cxnSpLocks: undefined,
                    stCxn: undefined,
                    endCxn: undefined,
                    extLst: [],
                },
                spPr: { prstGeom: { prst: 'straightConnector1' } },
            },
        ]);
        const [, , rect, line] = slide.spTree.children;
        if (rect?.type !== 'sp' || line?.type !== 'cxnSp') expect.fail('缺少圆角矩形或连接符');
        const accent = { type: 'schemeClr', val: 'accent1', transforms: [] };
        expect(rect.style).toStrictEqual({
            lnRef: { idx: 2, color: { ...accent, transforms: [{ type: 'shade', val: 15000 }] } },
            fillRef: { idx: 1, color: accent },
            effectRef: { idx: 0, color: accent },
            fontRef: { idx: 'minor', color: { type: 'schemeClr', val: 'lt1', transforms: [] } },
        });
        expect(line.style).toStrictEqual({
            lnRef: { idx: 2, color: accent },
            fillRef: { idx: 0, color: accent },
            effectRef: { idx: 1, color: accent },
            fontRef: { idx: 'minor', color: { type: 'schemeClr', val: 'tx1', transforms: [] } },
        });
        expect(text(rect)).toBe('AutoShape');
        expect(slide.extLst[0]?.uri).toBe('{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}');
        expect(slide.extLst[0]).toMatchObject({ type: 'creationId', val: 2002094598 });
    });
    it('第二页读取纯色背景、独立文本框与表格框架', () => {
        const slide = canvas('/ppt/slides/slide2.xml');
        expect(slide.bg).toMatchObject({
            type: 'bgPr',
            bwMode: undefined,
            shadeToTitle: undefined,
            effectLst: { glow: undefined, outerShdw: undefined, softEdge: undefined },
            fill: { type: 'solidFill', color: { type: 'srgbClr', val: 'F0F8FF' } },
        });
        const [box, frame] = slide.spTree.children;
        expect(box).toMatchObject({
            type: 'sp',
            cNvPr: { name: '文本框 1' },
            cNvSpPr: { txBox: true },
        });
        expect(text(box)).toBe('Standalone TextBox');
        expect(frame).toMatchObject({
            type: 'graphicFrame',
            cNvPr: { name: '表格 2' },
            cNvGraphicFramePr: { graphicFrameLocks: { noGrp: true } },
            graphic: {
                uri: 'http://schemas.openxmlformats.org/drawingml/2006/table',
                chartRId: undefined,
                chartExRId: undefined,
            },
        });
        if (frame?.type !== 'graphicFrame') expect.fail('缺少表格框架');
        const table = frame.graphic.table;
        expect(table?.tblPr).toMatchObject({
            firstRow: true,
            bandRow: true,
            firstCol: undefined,
            tableStyleId: '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}',
        });
        expect(table?.tblGrid.map((col) => col.w)).toEqual([2540000, 2540000]);
        expect(table?.tr.map((row) => [row.h, row.tc.length])).toEqual([
            [762000, 2],
            [762000, 2],
        ]);
        expect(table?.tblGrid[0]?.extLst[0]).toMatchObject({ type: 'colId', val: 3550810908 });
        expect(table?.tr[0]?.extLst[0]).toMatchObject({ type: 'rowId', val: 34646962 });
        expect(table?.tr[0]?.tc[0]?.tcPr?.anchor).toBeUndefined();
        expect(table?.tr[0]?.tc[0]?.txBody?.paragraphs).toHaveLength(1);
        const mod = frame.nvPr.extLst[0];
        expect(mod).toStrictEqual({
            type: 'modId',
            uri: '{D42A27DB-BD31-4B8C-83A1-F6EECF244321}',
            val: 1845999949,
        });
    });
    it('母版保留主题背景引用和标题占位符', () => {
        const slide = canvas('/ppt/slideMasters/slideMaster1.xml');
        expect(slide.bg).toMatchObject({
            type: 'bgRef',
            idx: 1001,
            color: { type: 'schemeClr', val: 'bg1' },
        });
        expect(slide.spTree.children[0]).toMatchObject({
            type: 'sp',
            nvPr: { ph: { type: 'title' } },
        });
    });
    it('版式保留本地化名称和居中标题变换', () => {
        const slide = canvas('/ppt/slideLayouts/slideLayout1.xml');
        expect(slide.name).toBe('标题幻灯片');
        expect(slide.spTree.children[0]).toMatchObject({
            type: 'sp',
            nvPr: { ph: { type: 'ctrTitle' } },
            spPr: { xfrm: expect.any(Object) },
        });
    });
    it('遍历全部原生样张的所有幻灯片、版式和母版画布均可无错解析', () => {
        const fixtures = [
            '../fixtures/powerpoint-native/common-slide/shapes-and-background.pptx',
            '../fixtures/powerpoint-native/presentation/empty-widescreen.pptx',
            '../fixtures/powerpoint-native/presentation/slides-and-size.pptx',
        ];
        let parsedCount = 0;
        for (const rel of fixtures) {
            const archive = openPackage(readFileSync(new URL(rel, import.meta.url)));
            for (const part of archive.parts()) {
                if (!/^\/ppt\/(slides|slideLayouts|slideMasters)\/[^/]+\.xml$/i.test(part.path)) {
                    continue;
                }
                const cSld = readXmlBytes(part.bytes(), (r) => {
                    r.readRoot();
                    let found: CommonSlideData | undefined;
                    r.readChildren((tag) => {
                        if (tag.namespace === PRESENTATION_NS && tag.name === 'cSld') {
                            found = readCommonSlideData(
                                new SlideContext(
                                    r,
                                    PRESENTATION_NS,
                                    'INVALID_PRESENTATION',
                                    part.path,
                                ),
                                tag,
                            );
                        }
                    });
                    return found;
                });
                expect(cSld, `${rel} :: ${part.path}`).toBeDefined();
                expect(cSld?.spTree.type).toBe('grpSp');
                parsedCount += 1;
            }
        }
        expect(parsedCount).toBe(41);
    });
});

it.each([
    ['synthetic', 'rId102', 'rId103'],
    ['powerpoint-resaved', 'rId2', 'rId1'],
])('保留 %s 音频文件和扩展的独立关系 ID', (source, link, embed) => {
    const data = readFileSync(
        new URL(`../fixtures/${source}/media/audio-relationships.pptx`, import.meta.url),
    );
    const page = openPresentation(data).slideAt(0);
    const images = page?.parts.embeddedPictures();
    expect(images?.map((p) => p.path)).toEqual([
        source === 'synthetic' ? '/ppt/media/icon.png' : '/ppt/media/image1.png',
    ]);
    expect(images?.[0]).toBe(page?.pictures().at(-1)?.imagePart());
    const action = page?.pictures().at(-1)?.hlinkClick();
    expect(action).toMatchObject({
        action: 'ppaction://media',
        partModel: { rId: '' },
        isExternal: false,
        target: undefined,
    });
    expect(action?.targetSlide()).toBeUndefined();
    const targets = page?.parts.shapeMedia();
    expect(targets).toHaveLength(2);
    expect(targets?.[0]).toBe(page?.rawPart.resolveRel(link));
    expect(targets?.[1]).toBe(page?.rawPart.resolveRel(embed));
    expect(targets?.[0]).toBe(targets?.[1]);
    expect(targets?.[0]?.path).toBe(
        source === 'synthetic' ? '/ppt/media/silence.wav' : '/ppt/media/media1.wav',
    );
    const pic = page?.parts.slide.cSld.spTree.children.at(-1);
    expect(pic).toMatchObject({
        type: 'pic',
        nvPr: {
            media: { type: 'audioFile', link },
            extLst: [
                {
                    type: 'media',
                    embed,
                    link: undefined,
                    uri: '{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}',
                },
            ],
        },
    });
});

it('形状的直接格式与隐藏格式分别保留', () => {
    const bytes = readFileSync(
        new URL('../fixtures/synthetic/common-slide/hidden-formatting.pptx', import.meta.url),
    );
    const slide = openPresentation(bytes).slideAt(0)?.parts.slide;
    expect(slide?.cSld.spTree.children[2]).toMatchObject({
        type: 'sp',
        spPr: {
            fill: { type: 'noFill' },
            ln: { fill: { type: 'noFill' } },
            extLst: [
                {
                    type: 'hiddenFill',
                    fill: { type: 'solidFill', color: { type: 'srgbClr', val: 'D16D28' } },
                },
                {
                    type: 'hiddenLine',
                    ln: {
                        w: 25400,
                        fill: { type: 'solidFill', color: { type: 'schemeClr', val: 'accent2' } },
                        join: { type: 'round' },
                    },
                },
            ],
        },
    });
});

it('原生嵌入工作簿在 VML 分支省略预览，在回退分支独立引用图片', () => {
    const bytes = readFileSync(
        new URL(
            '../fixtures/powerpoint-native/common-slide/embedded-workbook.pptx',
            import.meta.url,
        ),
    );
    const pres = openPresentation(bytes);
    const page = pres.slideAt(0);
    const images = page?.parts.embeddedPictures();
    expect(images?.map((p) => p.path)).toEqual(['/ppt/media/image1.emf']);
    expect(images?.[0]).toBe(page?.rawPart.resolveRel('rId3'));
    const targets = page?.parts.embeddedObjects();
    expect(targets).toHaveLength(2);
    expect(targets?.[0]).toBe(targets?.[1]);
    expect(targets?.[0]?.contentType).toBe(
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    );
    expect(targets?.[0]?.path).toMatch(/^\/ppt\/embeddings\/.*\.xlsx$/);
    expect(targets?.[0]).toBe(page?.rawPart.resolveRel('rId2'));
    expect(pres.slideAt(1)?.parts.embeddedObjects()).toEqual([]);
    const slide = page?.parts.slide;
    const frame = slide?.cSld.spTree.children.find((item) => item.type === 'graphicFrame');
    const shared = {
        type: 'oleObj',
        name: '工作表',
        progId: 'Excel.Sheet.12',
        showAsIcon: true,
        rId: 'rId2',
        imgW: 965200,
        imgH: 609600,
        source: { type: 'embed', followColorScheme: undefined },
    };
    expect(frame?.graphic.oleObjects).toMatchObject([
        {
            type: 'alternateContent',
            choices: [
                {
                    requires: 'v',
                    requiresNamespaces: ['urn:schemas-microsoft-com:vml'],
                    oleObjects: [{ ...shared, pic: undefined }],
                },
            ],
            fallback: {
                oleObjects: [
                    { ...shared, pic: { cNvPr: { id: 0 }, blipFill: { blip: { embed: 'rId3' } } } },
                ],
            },
        },
    ]);
});
