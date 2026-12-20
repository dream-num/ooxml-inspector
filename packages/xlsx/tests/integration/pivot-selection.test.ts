import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { type PivotSelection, openWorkbook } from '../../src/index.js';

it('工作表独立保留透视选区与原有普通选区，不需要解析透视表目标', () => {
    const files = unzipSync(
        readFileSync(
            new URL('../fixtures/excel-native/worksheet/pivot-table-percent.xlsx', import.meta.url),
        ),
    );
    const path = 'xl/worksheets/sheet1.xml';
    const xml = files[path];
    if (!xml) throw new Error('缺少工作表');
    const selection =
        '<pivotSelection pane="bottomRight" showHeader="1" activeRow="4" activeCol="1" click="1" r:id="rId1"><pivotArea dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"><references count="1"><reference field="0" count="0"/></references></pivotArea></pivotSelection>';
    files[path] = strToU8(strFromU8(xml).replace('</sheetView>', `${selection}</sheetView>`));
    files['xl/pivotTables/pivotTable1.xml'] = strToU8('<bad/>');
    const ws = openWorkbook(zipSync(files)).worksheet('Sales');
    const view = ws?.parts.worksheet.sheetViews[0];
    const item: PivotSelection | undefined = view?.pivotSelections[0];
    expect(view?.selections[0]?.sqref).toBe('A9');
    expect(item).toMatchObject({
        rId: 'rId1',
        activeRow: 4,
        activeCol: 1,
        click: 1,
        showHeader: true,
        pivotArea: { outline: false, fieldPosition: 0 },
    });
    expect(() => ws?.parts.pivotTables()).toThrowError(
        expect.objectContaining({ code: 'INVALID_PIVOT_TABLE' }),
    );
});
