import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { openWorkbook } from '../../src/index.js';

const fixture = (name: string) =>
    readFileSync(new URL(`../fixtures/${name}.xlsx`, import.meta.url));
function emptySheetParts(bytes: Uint8Array) {
    const ws = openWorkbook(bytes).worksheet('Empty');
    if (!ws) throw new Error('Missing worksheet Empty');
    return ws.parts;
}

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
                    { type: 'autoFill', value: 'False' },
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
    it('分别保留 VML 与表单属性中的选择和重复项', () => {
        const parts = emptySheetParts(fixture('excel-native/worksheet/form-control-properties'));
        expect(parts.legacyDrawing()?.shapes[7]).toMatchObject({ elementName: 'rect', id: 'Menu' });
        const objects = parts.legacyDrawing()?.shapes.flatMap((shape) => shape.clientData);
        expect(objects?.map((o) => o.objectType)).toEqual([
            'List',
            'Scroll',
            'Radio',
            'Radio',
            'Label',
            'GBox',
            'Button',
            'Drop',
        ]);
        expect(objects?.[0]?.items).toEqual(
            expect.arrayContaining([
                { type: 'fmlaRange', value: '$G$1:$G$3' },
                { type: 'sel', value: '2' },
                { type: 'multiSel', value: '\n    3' },
                { type: 'selType', value: 'Extend' },
                { type: 'lct', value: 'Normal' },
            ]),
        );
        expect(
            objects?.[7]?.items.filter((i) => i.type === 'listItem').map((i) => i.value),
        ).toEqual(['Tea & Coffee', 'L_x0041_', 'Tea & Coffee']);
        expect(parts.formControlProperties()[0]).toMatchObject({
            sel: 2,
            seltype: 'extended',
            multiSel: '3',
        });
    });

    it('保留复选框的显式取值、链接与省略态', () => {
        const shapes = emptySheetParts(
            fixture('excel-native/worksheet/form-controls'),
        ).legacyDrawing()?.shapes;
        expect(shapes?.slice(0, 3).map((s) => s.clientData[0]?.objectType)).toEqual([
            'Checkbox',
            'Checkbox',
            'Checkbox',
        ]);
        expect(shapes?.[2]?.clientData[0]?.items.some((i) => i.type === 'checked')).toBe(false);
        expect(
            shapes
                ?.slice(0, 3)
                .map((s) => s.clientData[0]?.items.find((i) => i.type === 'checked')?.value),
        ).toEqual(['1', '2', undefined]);
        expect(shapes?.[0]?.clientData[0]?.items).toContainEqual({
            type: 'fmlaLink',
            value: '$A$2',
        });
        expect(shapes?.[4]?.clientData[0]?.items).toContainEqual({ type: 'inc', value: '2' });
    });

    it('分别读取滚动条上限，VML 结构损坏不影响现代控件属性', () => {
        const bytes = fixture('excel-resaved/worksheet/scroll-maximum');
        const parts = emptySheetParts(bytes);
        expect(parts.legacyDrawing()?.shapes[1]?.clientData[0]?.items).toContainEqual({
            type: 'max',
            value: '30001',
        });
        const files = unzipSync(bytes);
        const key = 'xl/drawings/vmlDrawing1.vml';
        const raw = files[key];
        if (!raw) throw new Error('Missing VML');
        files[key] = strToU8(strFromU8(raw).replace('<x:Max>30001</x:Max>', '<x:Max>1.5</x:Max>'));
        const copy = emptySheetParts(zipSync(files));
        expect(copy.formControlProperties()[1]?.max).toBe(30001);
        expect(() => copy.legacyDrawing()).toThrowError(
            expect.objectContaining({ code: 'INVALID_VML_DRAWING', path: `/${key}` }),
        );
        expect(copy.formControlProperties()[1]?.max).toBe(30001);
    });
});

it('同表的批注与页眉图片按各自关系加载，单侧损坏不影响另一侧', () => {
    const files = unzipSync(comments);
    const sheet = 'xl/worksheets/sheet1.xml';
    const rels = 'xl/worksheets/_rels/sheet1.xml.rels';
    const print = 'xl/drawings/print.vml';
    const note = 'xl/drawings/vmlDrawing1.vml';
    const sheetXml = files[sheet];
    const relXml = files[rels];
    if (!sheetXml || !relXml) throw new Error('missing sheet or relationships');
    files[sheet] = strToU8(
        strFromU8(sheetXml).replace(
            '<legacyDrawing r:id="rId1"/>',
            '<legacyDrawing r:id="rId1"/><legacyDrawingHF r:id="print"/>',
        ),
    );
    files[rels] = strToU8(
        strFromU8(relXml).replace(
            '</Relationships>',
            '<Relationship Id="print" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing" Target="../drawings/print.vml"/></Relationships>',
        ),
    );
    files[print] = strToU8(
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="LH"><v:imagedata o:relid="rId1"/></v:shape></xml>',
    );
    const read = (bad?: string) =>
        openWorkbook(zipSync(bad ? { ...files, [bad]: strToU8('<bad/>') } : files)).worksheet(
            'Sheet1',
        )?.parts;
    const p = read();
    const a = p?.legacyDrawing();
    const b = p?.legacyDrawingHF();
    expect(a?.path).toBe(`/${note}`);
    expect(b?.path).toBe(`/${print}`);
    expect(a).toBe(p?.legacyDrawing());
    expect(b).toBe(p?.legacyDrawingHF());
    expect(a?.shapes[0]?.clientData[0]?.objectType).toBe('Note');
    expect(b?.shapes[0]?.imagedata[0]?.relid).toBe('rId1');
    const badNote = read(note);
    expect(badNote?.legacyDrawingHF()?.path).toBe(`/${print}`);
    expect(() => badNote?.legacyDrawing()).toThrowError(
        expect.objectContaining({ code: 'INVALID_VML_DRAWING' }),
    );
    const badPrint = read(print);
    expect(badPrint?.legacyDrawing()?.path).toBe(`/${note}`);
    expect(() => badPrint?.legacyDrawingHF()).toThrowError(
        expect.objectContaining({ code: 'INVALID_VML_DRAWING' }),
    );
});
