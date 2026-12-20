import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS, SPREADSHEET_NS } from '../../src/common/namespace.js';
import { openWorkbook } from '../../src/index.js';

const original = readFileSync(
    new URL('../fixtures/excel-native/worksheet/cross-sheet-validation.xlsx', import.meta.url),
);

it('在双表样张副本中只给第二张表添加单格映射，保留 XSD，不改变工作表内容', () => {
    const parts = unzipSync(original);
    const rel = 'xl/_rels/workbook.xml.rels';
    const types = '[Content_Types].xml';
    const originalRels = parts[rel];
    const originalTypes = parts[types];
    if (!originalRels || !originalTypes) throw new Error('缺少样张的关系或内容类型');
    parts[types] = strToU8(
        strFromU8(originalTypes).replace(
            '</Types>',
            '<Override PartName="/xl/xmlMaps.xml" ContentType="application/xml"/><Override PartName="/xl/tables/tableSingleCells1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.tableSingleCells+xml"/></Types>',
        ),
    );
    parts[rel] = strToU8(
        strFromU8(originalRels).replace(
            '</Relationships>',
            `<Relationship Id="maps" Type="${OFFICE_REL_NS}/xmlMaps" Target="xmlMaps.xml"/></Relationships>`,
        ),
    );
    parts['xl/worksheets/_rels/sheet2.xml.rels'] = strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="cells" Type="${OFFICE_REL_NS}/tableSingleCells" Target="../tables/tableSingleCells1.xml"/></Relationships>`,
    );
    parts['xl/xmlMaps.xml'] =
        strToU8(`<MapInfo xmlns="${SPREADSHEET_NS}" SelectionNamespaces="xmlns:p='urn:example'">
        <Schema ID="s" Namespace="urn:example"><xs:schema xmlns:xs="http://www.w3.org/2001/XMLSchema" targetNamespace="urn:example"><xs:element name="entry" type="xs:string"/></xs:schema></Schema>
        <Map ID="2" Name="Entry" RootElement="entry" SchemaID="s" ShowImportExportValidationErrors="false" AutoFit="true" Append="false" PreserveSortAFLayout="true" PreserveFormat="true"/>
    </MapInfo>`);
    parts['xl/tables/tableSingleCells1.xml'] = strToU8(
        `<singleXmlCells xmlns="${SPREADSHEET_NS}"><singleXmlCell id="3" r="H3" connectionId="0"><xmlCellPr id="1" uniqueName="entry"><xmlPr mapId="2" xpath="/p:entry" xmlDataType="string"/></xmlCellPr></singleXmlCell></singleXmlCells>`,
    );
    const wb = openWorkbook(zipSync(parts));
    expect(wb.worksheetAt(0)?.parts.singleXmlCells()).toBeUndefined();
    const sheet = wb.worksheetAt(1)?.parts;
    const cell = sheet?.singleXmlCells()?.singleXmlCells[0];
    expect(cell).toMatchObject({
        id: 3,
        r: 'H3',
        xmlCellPr: { xmlPr: { mapId: 2, xpath: '/p:entry' } },
    });
    const root = wb.parts.xmlMaps();
    expect(root?.SelectionNamespaces).toBe("xmlns:p='urn:example'");
    expect(root?.maps[0]?.ID).toBe(2);
    expect(root?.xmlDocument().root.rawStr()).toContain('type="xs:string"');
    expect(sheet?.worksheet.xmlDocument().root.rawStr()).toBe(
        openWorkbook(original).worksheetAt(1)?.parts.worksheet.xmlDocument().root.rawStr(),
    );
    expect(sheet?.tables()).toEqual([]);

    // 在另一份副本上让两个宿主共同指向一个目标。
    parts['xl/worksheets/_rels/sheet1.xml.rels'] = parts['xl/worksheets/_rels/sheet2.xml.rels'];
    const shared = openWorkbook(zipSync(parts));
    const first = shared.worksheetAt(0)?.parts.singleXmlCells();
    expect(first).toBeDefined();
    expect(shared.worksheetAt(1)?.parts.singleXmlCells()).toBe(first);
});
