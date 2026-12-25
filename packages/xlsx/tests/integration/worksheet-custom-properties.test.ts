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

it('保留工作表自定义属性声明顺序，并可通过 ws.rawPart.resolveRel 读取原始载荷', () => {
    const wb = workbook(xml + binary + edge('unlisted', 'missing.bin'));
    expect(wb.parts.customProperties()).toBeUndefined();
    expect(wb.worksheetAt(0)?.parts.worksheet.customProperties).toEqual([]);
    const ws = wb.worksheetAt(1);
    if (!ws) throw new Error('缺少第二张表');
    expect(ws.parts.worksheet.customProperties).toEqual([
        { name: 'Market', rId: 'bin' },
        { name: 'Region', rId: 'xml' },
        { name: 'Copy', rId: 'bin' },
    ]);
    const targets = ws.parts.worksheet.customProperties.map((p) => ws.rawPart.resolveRel(p.rId));
    expect(targets.map((t) => t?.path)).toEqual([
        '/xl/values/data.bin',
        '/xl/values/value.xml',
        '/xl/values/data.bin',
    ]);
    expect(targets[0]?.bytes()).toEqual(payload);
    expect(targets[1]?.text()).toBe('<region/>');
    expect(targets[0]).toBe(targets[2]);
    expect(workbook(xml + binary, false).worksheetAt(1)?.parts.worksheet.customProperties).toEqual(
        [],
    );
});
