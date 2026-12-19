import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { drawingTextBodyToPlainText, openPresentation } from '../../src/index.js';

function openNative(path: string) {
    return openPresentation(
        readFileSync(new URL(`../fixtures/powerpoint-native/${path}.pptx`, import.meta.url)),
    );
}

describe('PowerPoint 原生画布门面', () => {
    it('空白宽屏文稿无幻灯片', () => {
        expect(openNative('presentation/empty-widescreen').slides()).toEqual([]);
    });

    it.each(['presentation/slides-and-size', 'notes-slide/speaker-notes'])(
        '%s 保留起始页码和形状文本',
        (path) => {
            const slides = openNative(path).slides();
            expect(slides.map((s) => [s.slideNumber, s.hidden])).toEqual([
                [3, false],
                [4, false],
            ]);
            for (const slide of slides) {
                expect(slide.objects().map((o) => o.kind)).toEqual(['shape', 'shape']);
                expect(slide.pictures()).toEqual([]);
            }
            expect(slides.map((s) => s.shapes().map((shape) => shape.text()))).toEqual([
                ['Hello OOXML', 'Subtitle text'],
                ['Second Slide', ''],
            ]);
        },
    );

    it('区分形状、连接符与表格框架', () => {
        const slides = openNative('common-slide/shapes-and-background').slides();
        expect(slides.map((s) => [s.slideNumber, s.hidden, s.pictures().length])).toEqual([
            [1, false, 0],
            [2, false, 0],
        ]);
        const [first, second] = slides;
        if (!first || !second) expect.fail('缺少幻灯片');
        expect(first.objects().map((o) => o.kind)).toEqual([
            'shape',
            'shape',
            'shape',
            'connector',
        ]);
        expect(first.shapes().map((s) => s.text())).toEqual([
            'Canvas Title',
            'Canvas Subtitle',
            'AutoShape',
        ]);
        expect(second.shapes().map((s) => [s.isTextBox, s.text()])).toEqual([
            [true, 'Standalone TextBox'],
        ]);
        expect(second.objects().map((o) => o.kind)).toEqual(['shape', 'graphicFrame']);
        const table = second.objects()[1];
        if (table?.kind !== 'graphicFrame') expect.fail('缺少表格框架');
        expect(table.graphicUri).toBe('http://schemas.openxmlformats.org/drawingml/2006/table');
        expect(table.partModel.graphic.table?.tr).toHaveLength(2);
        expect(table.chart()).toBeUndefined();
    });

    it('按备注正文占位符读取两段文本', () => {
        const notes = openNative('notes-slide/speaker-notes').slideAt(0)?.parts.notesSlide();
        const body = notes?.cSld.spTree.children.find(
            (o) => o.type === 'sp' && o.nvPr.ph?.type === 'body',
        );
        if (body?.type !== 'sp' || !body.txBody) expect.fail('缺少备注正文');
        expect(drawingTextBodyToPlainText(body.txBody)).toBe(
            'Speaker note line 1\nSpeaker note line 2',
        );
    });
});
