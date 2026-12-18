import { readFileSync } from 'node:fs';
import { drawingTextBodyToPlainText } from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import { readXmlBytes } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { PRESENTATION_NS } from '../../src/common/namespace.js';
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
                slide = readCommonSlideData(r, tag, PRESENTATION_NS, 'INVALID_PRESENTATION', path);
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
            { type: 'sp', nvPr: { ph: { type: 'ctrTitle', idx: undefined } } },
            { type: 'sp', nvPr: { ph: { type: 'subTitle', idx: 1 } } },
            { type: 'sp', txBox: undefined, spPr: { prstGeom: { prst: 'roundRect' } } },
            { type: 'cxnSp', spPr: { prstGeom: { prst: 'straightConnector1' } } },
        ]);
        expect(text(slide.spTree.children[2])).toBe('AutoShape');
        expect(slide.extLst[0]?.uri).toBe('{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}');
        expect(slide.extLst[0]?.node.children()[0]?.name).toBe('creationId');
    });
    it('第二页读取纯色背景、独立文本框与表格框架', () => {
        const slide = canvas('/ppt/slides/slide2.xml');
        expect(slide.bg).toMatchObject({
            type: 'bgPr',
            bwMode: undefined,
            shadeToTitle: undefined,
            fill: { type: 'solidFill', color: { type: 'srgbClr', val: 'F0F8FF' } },
        });
        const [box, frame] = slide.spTree.children;
        expect(box).toMatchObject({ type: 'sp', txBox: true });
        expect(text(box)).toBe('Standalone TextBox');
        expect(frame).toMatchObject({
            type: 'graphicFrame',
            graphic: {
                uri: 'http://schemas.openxmlformats.org/drawingml/2006/table',
                chartRId: undefined,
                chartExRId: undefined,
            },
        });
        if (frame?.type !== 'graphicFrame') expect.fail('缺少表格框架');
        expect(frame.nvPr.extLst[0]?.node.children()[0]?.name).toBe('modId');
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
                                r,
                                tag,
                                PRESENTATION_NS,
                                'INVALID_PRESENTATION',
                                part.path,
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
