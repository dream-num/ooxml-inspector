import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS } from '../../src/common/namespace.js';
import { openWorkbook } from '../../src/index.js';

const original = readFileSync(
    new URL('../fixtures/excel-native/worksheet/cross-sheet-validation.xlsx', import.meta.url),
);
const payload = new Uint8Array([0xff, 0, 0x42, 0xfe]);
const edge = (id: string, target: string, type = 'customProperty', mode = 'Internal') =>
    `<Relationship Id="${id}" Type="${OFFICE_REL_NS}/${type}" Target="${target}" TargetMode="${mode}"/>`;
const binary = edge('bin', '../values/data.bin');
const xml = edge('xml', '../values/value.xml');
function workbook(edges: string, declared = true) {
    const parts = unzipSync(original);
    const worksheet = 'xl/worksheets/sheet2.xml';
    const types = '[Content_Types].xml';
    const sheet = parts[worksheet];
    const contentTypes = parts[types];
    if (!sheet || !contentTypes) throw new Error('样张不完整');
    const group =
        '<customProperties><customPr name="Market" r:id="bin"/><customPr name="Region" r:id="xml"/><customPr name="Copy" r:id="bin"/></customProperties>';
    if (declared)
        parts[worksheet] = strToU8(strFromU8(sheet).replace('<extLst>', `${group}<extLst>`));
    parts[types] = strToU8(
        strFromU8(contentTypes).replace(
            '</Types>',
            '<Override PartName="/xl/values/data.bin" ContentType="application/octet-stream"/></Types>',
        ),
    );
    parts['xl/worksheets/_rels/sheet2.xml.rels'] = strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${edges}</Relationships>`,
    );
    parts['xl/values/data.bin'] = payload;
    parts['xl/values/value.xml'] = strToU8('<region/>');
    return openWorkbook(zipSync(parts));
}
it('按工作表声明排列原始载荷，不按关系顺序或后缀推测格式', () => {
    const wb = workbook(xml + binary + edge('unlisted', 'missing.bin'));
    expect(wb.parts.customProperties()).toBeUndefined();
    expect(wb.worksheetAt(0)?.parts.customProperties()).toEqual([]);
    const parts = wb.worksheetAt(1)?.parts;
    if (!parts) throw new Error('缺少第二张表');
    expect(parts.worksheet.customProperties.map((p) => p.name)).toEqual([
        'Market',
        'Region',
        'Copy',
    ]);
    const targets = parts.customProperties();
    expect(targets.map((t) => t.path)).toEqual([
        '/xl/values/data.bin',
        '/xl/values/value.xml',
        '/xl/values/data.bin',
    ]);
    expect(targets[0]?.bytes()).toEqual(payload);
    expect(targets[1]?.text()).toBe('<region/>');
    expect(targets[0]).toBe(targets[2]);
    expect(parts.customProperties()[0]).toBe(targets[0]);
    expect(
        workbook(xml + binary, false)
            .worksheetAt(1)
            ?.parts.customProperties(),
    ).toEqual([]);
});
it.each([
    ['', '/xl/worksheets/sheet2.xml'],
    [edge('bin', '../values/data.bin', 'customProperties'), '/xl/worksheets/sheet2.xml'],
    [
        edge('bin', 'https://example.org/value', 'customProperty', 'External'),
        '/xl/worksheets/sheet2.xml',
    ],
    [edge('bin', '../values/lost.bin'), '/xl/values/lost.bin'],
])('只在下钻时报告损坏引用，失败可重试 %#', (bad, path) => {
    const parts = workbook(xml + bad).worksheetAt(1)?.parts;
    if (!parts) throw new Error('缺少第二张表');
    expect(parts.worksheet.customProperties[0]?.rId).toBe('bin');
    for (let i = 0; i < 2; i++)
        expect(parts.customProperties).toThrowError(
            expect.objectContaining({ code: 'INVALID_WORKSHEET_CUSTOM_PROPERTY', path }),
        );
});
