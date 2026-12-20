import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

const fixture = (name: string) =>
    readFileSync(new URL(`../fixtures/${name}.xlsx`, import.meta.url));
const comments = fixture('excel-native/tables/comments-and-totals');

describe('Excel 工作表 VML', () => {
    it('批注正文与形状各自按需读取，保留两条 Note 声明', () => {
        const ws = openWorkbook(comments).worksheet('Sheet1');
        const part = ws?.parts.legacyDrawing();
        expect(part?.shapes.map((shape) => shape.id)).toEqual(['_x0000_s1025', '_x0000_s1026']);
        expect(part?.shapes[0]?.style).toContain('width:124pt;height:76pt');
        expect(part?.shapes[0]?.style).toContain('visibility:hidden');
        expect(part?.shapes.map((shape) => shape.clientData[0])).toEqual(
            ['0', '1'].map((value, i) => ({
                objectType: 'Note',
                items: [
                    { type: 'moveWithCells', value: '' },
                    { type: 'sizeWithCells', value: '' },
                    {
                        type: 'anchor',
                        value: expect.stringContaining(
                            i ? '2, 15, 0, 6, 4, 9, 5, 2' : '1, 15, 0, 2, 3, 9, 4, 14',
                        ),
                    },
                    { type: 'row', value },
                    { type: 'column', value },
                ],
            })),
        );
        expect(ws?.parts.comments()?.commentList.map((c) => c.ref)).toEqual(['A1', 'B2']);
    });

    it('删除首个锚点的副本不借用第二个形状的位置', () => {
        const files = unzipSync(comments);
        const key = 'xl/drawings/vmlDrawing1.vml';
        files[key] = strToU8(
            strFromU8(files[key] ?? new Uint8Array()).replace(/<x:Anchor>[\s\S]*?<\/x:Anchor>/, ''),
        );
        const shapes = openWorkbook(zipSync(files))
            .worksheet('Sheet1')
            ?.parts.legacyDrawing()?.shapes;
        expect(
            shapes?.map((shape) =>
                shape.clientData.some(
                    (c) =>
                        c.objectType === 'Note' && c.items.some((item) => item.type === 'anchor'),
                ),
            ),
        ).toEqual([false, true]);
    });

    it('复选框工作表没有 Note，也能读取 VML', () => {
        const ws = openWorkbook(fixture('excel-native/drawing/checkbox-anchors')).worksheet(
            'Empty',
        );
        expect(
            ws?.parts.legacyDrawing()?.shapes.map((shape) => shape.clientData[0]?.objectType),
        ).toEqual(['Checkbox', 'Checkbox', 'Checkbox']);
    });
});
