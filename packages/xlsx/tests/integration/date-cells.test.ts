import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../src/common/namespace.js';
import { openWorkbook, resolveCellValue } from '../../src/index.js';

function dateSheet(date1904?: boolean, strict = false) {
    const ns = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const settings = date1904 === undefined ? '' : `<workbookPr date1904="${Number(date1904)}"/>`;
    const relationship = (type: string, target: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="rId1" Type="${rel}/${type}" Target="${target}"/>
        </Relationships>`,
        );
    const wb = openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
            <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
            <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
        </Types>`),
            '_rels/.rels': relationship('officeDocument', 'xl/workbook.xml'),
            'xl/_rels/workbook.xml.rels': relationship('worksheet', 'worksheets/sheet1.xml'),
            'xl/workbook.xml': strToU8(`<workbook xmlns="${ns}" xmlns:r="${rel}">${settings}
            <sheets><sheet name="Dates" sheetId="1" r:id="rId1"/></sheets>
        </workbook>`),
            'xl/worksheets/sheet1.xml': strToU8(`<worksheet xmlns="${ns}"><sheetData><row r="1">
            <c r="A1" t="d"><v>2024-03-15</v></c>
            <c r="B1" t="d"><v>2024-03-15T12:30:00.5Z</v></c>
            <c r="C1" t="d"><v>12:30:00</v></c>
            <c r="D1" t="d"><v>1900-02-29</v></c>
            <c r="E1" t="n"><v>45366</v></c>
            <c r="F1" t="str"><v>2024-03-15</v></c>
            <c r="G1" t="d"><v/></c>
            <c r="H1" t="d"/>
            <c r="I1" t="d"><v>not-a-date</v></c>
            <c r="J1" t="d"><v>2024-03-15T12:30:00+08:00</v></c>
        </row></sheetData></worksheet>`),
        }),
    );
    const ws = wb.worksheetAt(0);
    if (!ws) throw new Error('缺少日期工作表');
    return ws;
}

it.each([false, true])(
    '读取日期时保留原始声明，工作簿之间的日期系统相互独立（Strict=%s）',
    (strict) => {
        const sheet1900 = dateSheet(false, strict);
        const sheet1904 = dateSheet(true, strict);
        for (const [sheet, serial] of [
            [sheet1900, 45366],
            [sheet1904, 43904],
        ] as const) {
            const cell = sheet.cell('A1');
            expect(cell.valueType).toBe('number');
            expect(cell.value).toBe(serial);
            expect(cell.partModel).toMatchObject({ t: 'd', v: '2024-03-15' });
            expect(sheet.cell('B1').partModel?.v).toBe('2024-03-15T12:30:00.5Z');
            expect(sheet.range('A1:H1').values()).toEqual([
                [
                    serial,
                    serial + 45000.5 / 86400,
                    45000 / 86400,
                    sheet === sheet1900 ? 60 : '#VALUE!',
                    45366,
                    '2024-03-15',
                    null,
                    null,
                ],
            ]);
        }
        expect(sheet1904.cell('D1').valueType).toBe('error');
        expect(sheet1900.cell('D1').valueType).toBe('number');
    },
);

it('省略日期基准时默认使用 1900 系统，非法值仅在查询时抛错并定位到单元格', () => {
    const ws = dateSheet();
    expect(ws.cell('A1').value).toBe(45366);
    for (const cellRef of ['I1', 'J1']) {
        const cell = ws.cell(cellRef);
        const model = cell.partModel;
        if (!model) throw new Error('缺少原始单元格');
        expect(model.t).toBe('d');
        expect(model.v).toBe(cellRef === 'I1' ? 'not-a-date' : '2024-03-15T12:30:00+08:00');
        const error = expect.objectContaining({
            name: 'XlsxError',
            code: 'INVALID_CELL_VALUE',
            cellRef,
            path: '/xl/worksheets/sheet1.xml',
        });
        expect(() => cell.value).toThrow(error);
        expect(() => cell.valueType).toThrow(error);
        expect(() => ws.range(cellRef).values()).toThrow(error);
        expect(() => resolveCellValue(model, { partPath: ws.path })).toThrow(error);
    }
});
