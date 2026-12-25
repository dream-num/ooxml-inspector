import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
    X15,
} from '../../../src/common/namespace.js';
import { FChartsheet, FWorkbook, FWorksheet, XlsxError, openWorkbook } from '../../../src/index.js';
import { PERSON_REL_TYPE } from '../../../src/parts/persons/index.js';

const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

function zipFiles(files: Record<string, string>): Uint8Array {
    const entries: Record<string, Uint8Array> = {};
    for (const [k, v] of Object.entries(files)) {
        entries[k] = strToU8(v);
    }
    return zipSync(entries);
}

describe('工作簿透视表的显式关系', () => {
    const refs = (...ids: string[]) =>
        `<ext uri="{983426D0-5260-488C-9760-48F4B6AC55F4}"><x15:pivotTableReferences>
            ${ids.map((id) => `<x15:pivotTableReference r:id="${id}"/>`).join('')}
        </x15:pivotTableReferences></ext>`;
    const table = (name: string) => `<pivotTableDefinition xmlns="${SPREADSHEET_STRICT_NS}"
        name="${name}" dataCaption="" cacheId="1">
        <location ref="A1:C4" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/>
    </pivotTableDefinition>`;
    const second = `<Relationship Id="b" Type="${OFFICE_REL_STRICT_NS}/pivotTable" Target="b.xml"/>`;
    function workbook(extensions: string, rel = second, xml = table('B')) {
        return openWorkbook(
            zipFiles({
                '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/></Types>`,
                '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="book" Type="${OFFICE_REL_STRICT_NS}/officeDocument" Target="xl/book.xml"/>
            </Relationships>`,
                'xl/book.xml': `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}" xmlns:x15="${X15}">
                <extLst>${extensions}</extLst></workbook>`,
                'xl/_rels/book.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="a" Type="${OFFICE_REL_STRICT_NS}/pivotTable" Target="a.xml"/>
                <Relationship Id="alias" Type="${OFFICE_REL_STRICT_NS}/pivotTable" Target="./a.xml"/>
                ${rel}
            </Relationships>`,
                'xl/a.xml': table('A'),
                'xl/b.xml': xml,
            }),
        ).parts;
    }

    it('按扩展及容器内顺序加载，重复标识与同路径的不同标识复用同一实例', () => {
        const parts = workbook(refs('b', 'a', 'b') + refs('alias', 'a'));
        const tables = parts.pivotTables();
        expect(tables.map((table) => table.name)).toEqual(['B', 'A', 'B', 'A', 'A']);
        expect(tables[2]).toBe(tables[0]);
        expect(tables[3]).toBe(tables[1]);
        expect(tables[4]).toBe(tables[1]);
        expect(parts.pivotTables()).toBe(tables);
    });

    it('只加载已声明的目标，忽略未引用的损坏透视表', () => {
        const parts = workbook(refs('a'), second, '<broken');
        expect(parts.pivotTables()).toMatchObject([{ path: '/xl/a.xml' }]);
    });

    it.each([
        ['关系缺失', '', '/xl/book.xml'],
        ['关系类型错误', second.replace('/pivotTable"', '/table"'), '/xl/book.xml'],
        ['外部关系', second.replace('Target=', 'TargetMode="External" Target='), '/xl/book.xml'],
        ['目标缺失', second.replace('b.xml', 'absent.xml'), '/xl/absent.xml'],
        ['根元素错误', second, '/xl/b.xml', '<other/>'],
    ])('%s 时按需报错，重试仍校验后续引用', (_, rel, path, xml?: string) => {
        const parts = workbook(refs('a', 'b'), rel, xml);
        expect(parts.workbook.extLst[0]?.type).toBe('pivotTableReferences');
        const error = expect.objectContaining({ code: 'INVALID_PIVOT_TABLE', path });
        expect(() => parts.pivotTables()).toThrowError(error);
        expect(() => parts.pivotTables()).toThrowError(error);
    });

    it('目标 XML 语法损坏时按需透出 XmlError，重试仍校验后续引用', () => {
        const parts = workbook(refs('a', 'b'), second, '<broken');
        expect(() => parts.pivotTables()).toThrowError(XmlError);
        expect(() => parts.pivotTables()).toThrowError(XmlError);
    });
});

function nameWorkbook(
    first: string,
    second: string,
    names: string,
    kind: 'worksheet' | 'chartsheet' = 'worksheet',
) {
    const worksheet = `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`;
    return openWorkbook(
        zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="r" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
            <sheets><sheet name="${first}" sheetId="1" r:id="a"/><sheet name="${second}" sheetId="2" r:id="b"/></sheets>
            <definedNames>${names}</definedNames></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
            <Relationship Id="a" Type="${OFFICE_REL_NS}/worksheet" Target="a.xml"/>
            <Relationship Id="b" Type="${OFFICE_REL_NS}/${kind}" Target="b.xml"/></Relationships>`,
            'xl/a.xml': worksheet,
            'xl/b.xml':
                kind === 'worksheet'
                    ? worksheet
                    : `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
        }),
    );
}

describe('facade/workbook, worksheet & chartsheet (synthetic unit tests)', () => {
    it('opens Strict OOXML workbooks, separates tabs/worksheets/chartsheets, matches names case-insensitively, and exposes wb.parts', () => {
        const archive = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/officeDocument" Target="xl/custom-book.xml"/>
            </Relationships>`,
            'xl/custom-book.xml': `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}">
                <workbookPr date1904="true"/>
                <bookViews><workbookView activeTab="1"/></bookViews>
                <sheets>
                    <sheet name="First" sheetId="10" r:id="rId1"/>
                    <sheet name="ChartTab" sheetId="20" r:id="rId2"/>
                    <sheet name="BrokenLazy" sheetId="2" state="veryHidden" r:id="rId3"/>
                </sheets>
            </workbook>`,
            'xl/_rels/custom-book.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/worksheet" Target="worksheets/alpha.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_STRICT_NS}/chartsheet" Target="chartsheets/c1.xml"/>
                <Relationship Id="rId3" Type="${OFFICE_REL_STRICT_NS}/worksheet" Target="worksheets/broken.xml"/>
                <Relationship Id="rId4" Type="${OFFICE_REL_STRICT_NS}/sharedStrings" Target="sharedStrings.xml"/>
            </Relationships>`,
            'xl/sharedStrings.xml': `<sst xmlns="${SPREADSHEET_STRICT_NS}" count="1" uniqueCount="1"><si><t>StrictVal</t></si></sst>`,
            'xl/worksheets/alpha.xml': `<worksheet xmlns="${SPREADSHEET_STRICT_NS}">
                <dimension ref="A1:B2"/>
                <sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData>
                <mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>
            </worksheet>`,
            'xl/chartsheets/c1.xml': `<chartsheet xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
            // 故意损坏第 3 张表 XML，验证未访问该表时 openWorkbook 与访问其他表均不受影响
            'xl/worksheets/broken.xml': '<worksheet><unclosed>',
        });

        const wb = openWorkbook(archive);
        expect(wb).toBeInstanceOf(FWorkbook);
        expect(wb.date1904).toBe(true);
        // WorkbookPart 忠实保留全部 3 条 <sheet>（含 ChartTab）
        expect(wb.parts.workbook.sheets).toHaveLength(3);
        expect(wb.parts.workbook.sheets[0]?.state).toBeUndefined();
        expect(wb.xmlDocument().root.name).toBe('workbook');

        // 零解析元数据与投影名单
        expect(wb.tabs).toEqual([
            { tabIndex: 0, kind: 'worksheet', name: 'First', sheetId: 10, state: 'visible' },
            { tabIndex: 1, kind: 'chartsheet', name: 'ChartTab', sheetId: 20, state: 'visible' },
            {
                tabIndex: 2,
                kind: 'worksheet',
                name: 'BrokenLazy',
                sheetId: 2,
                state: 'veryHidden',
            },
        ]);
        expect(wb.worksheetNames).toEqual(['First', 'BrokenLazy']);
        expect(wb.chartsheetNames).toEqual(['ChartTab']);
        expect(wb.hasSheet('first')).toBe(true);
        expect(wb.hasSheet('CHARTTAB')).toBe(true);
        expect(wb.hasWorksheet('FIRST')).toBe(true);
        expect(wb.hasWorksheet('ChartTab')).toBe(false);
        expect(wb.hasChartsheet('charttab')).toBe(true);
        expect(wb.hasChartsheet('First')).toBe(false);

        const sstPart = wb.parts.sharedStrings();
        expect(sstPart?.si).toEqual([{ t: 'StrictVal', r: [], rPh: [], phoneticPr: undefined }]);
        expect(sstPart?.xmlDocument().root.name).toBe('sst');
        expect(wb.sharedStrings()).toEqual(['StrictVal']);

        // 普通工作表过滤投影（大小写不敏感）
        const first = wb.worksheet('first');
        expect(first).toBeInstanceOf(FWorksheet);
        expect(first?.kind).toBe('worksheet');
        expect(first?.tabIndex).toBe(0);
        expect(first?.name).toBe('First');
        expect(first?.sheetId).toBe(10);
        expect(first?.state).toBe('visible');
        expect(first?.path).toBe('/xl/worksheets/alpha.xml');
        expect(first?.dimension()?.ref).toBe('A1:B2');
        expect(first?.usedRange()?.ref).toBe('A1');
        expect(first?.mergedRanges().map((m) => m.ref)).toEqual(['A1:B2']);
        expect(first?.cell('a1').partModel).toMatchObject({ ref: 'A1', t: 's', v: '0' });
        expect(first?.cell(1, 1).ref).toBe('A1');
        expect(first?.cell('A1').value).toBe('StrictVal');
        expect(first?.cell('A1').valueType).toBe('string');
        expect(first?.cell(1, 1).value).toBe('StrictVal');
        expectErrorCode(() => first?.cell(0, 1), 'INVALID_CELL_REF');
        expect(first?.xmlDocument().root.name).toBe('worksheet');

        const visitedRefs = [...(first?.iterCells() ?? [])].map((c) => c.ref);
        expect(visitedRefs).toEqual(['A1']);

        // 全页签视图与投影共享同一缓存实例
        expect(wb.worksheetAt(0)).toBe(first);
        expect(wb.sheet('FIRST')).toBe(first);
        expect(wb.sheetAt(0)).toBe(first);
        expect(wb.worksheet('ChartTab')).toBeUndefined();
        expect(wb.worksheetAt(99)).toBeUndefined();
        expect(wb.sheetAt(-1)).toBeUndefined();
        expect(wb.sheetAt(1.5)).toBeUndefined();

        // activeTab="1" 精确命中 ChartTab（FChartsheet）
        const active = wb.activeSheet();
        expect(active).toBeInstanceOf(FChartsheet);
        expect(active?.kind).toBe('chartsheet');
        expect(active?.tabIndex).toBe(1);
        expect(active?.name).toBe('ChartTab');
        expect(wb.chartsheet('charttab')).toBe(active);
        expect(wb.chartsheetAt(0)).toBe(active);
        expect(wb.sheet('CHARTTAB')).toBe(active);
        expect(wb.sheetAt(1)).toBe(active);
        expect(wb.chartsheets()).toEqual([active]);

        // 访问 BrokenLazy 时立即触发流式解析并抛出底层 XmlError
        expect(() => wb.worksheet('brokenlazy')).toThrow();
        expect(() => wb.worksheets()).toThrow();
        expect(() => wb.sheets()).toThrow();
    });

    it('resolves definedName/definedNames scopes, cross-sheet tables, persons, and activeSheet defaults', () => {
        const P1 = '{11111111-1111-1111-1111-111111111111}';
        const archive = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheets>
                    <sheet name="Summary" sheetId="1" r:id="rId1"/>
                    <sheet name="Chart1" sheetId="2" r:id="rId2"/>
                    <sheet name="Detail" sheetId="3" r:id="rId3"/>
                </sheets>
                <definedNames>
                    <definedName name="TaxRate">0.1</definedName>
                    <definedName name="SharedFlag">1</definedName>
                    <definedName name="TaxRate" localSheetId="2">0.2</definedName>
                    <definedName name="DetailOnly" localSheetId="2">Detail!$A$1</definedName>
                </definedNames>
            </workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/chartsheet" Target="chartsheets/sheet1.xml"/>
                <Relationship Id="rId3" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>
                <Relationship Id="rId4" Type="${PERSON_REL_TYPE}" Target="persons/person.xml"/>
            </Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetData/><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`,
            'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/table" Target="../tables/table1.xml"/></Relationships>`,
            'xl/tables/table1.xml': `<table xmlns="${SPREADSHEET_NS}" id="1" name="T_Sales" displayName="SalesTable" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Amount"/></tableColumns></table>`,
            'xl/chartsheets/sheet1.xml': `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheetViews><sheetView workbookViewId="0"/></sheetViews><drawing r:id="rId1"/></chartsheet>`,
            'xl/worksheets/sheet2.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
            'xl/persons/person.xml': `<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><person displayName="Alice" id="${P1}"/></personList>`,
        });

        const wb = openWorkbook(archive);

        // Omitted bookViews defaults activeTab to 0 -> Summary
        expect(wb.activeSheet()?.name).toBe('Summary');
        expect(wb.sheets().map((s) => `${s.kind}:${s.name}:${s.tabIndex}`)).toEqual([
            'worksheet:Summary:0',
            'chartsheet:Chart1:1',
            'worksheet:Detail:2',
        ]);

        // Defined names (case-insensitive, local shadowing global, localSheetId uses <sheets> tabIndex=2!)
        expect(wb.definedName('taxrate')?.text).toBe('0.1');
        expect(wb.definedName('taxrate', { sheet: 'summary' })?.text).toBe('0.1');
        expect(wb.definedName('taxrate', { sheet: 'summary', localOnly: true })).toBeUndefined();
        expect(wb.definedName('taxrate', { sheet: 'detail' })?.text).toBe('0.2');
        expect(wb.definedName('sharedflag', { sheet: 'detail' })?.text).toBe('1');
        expect(wb.definedName('detailonly')).toBeUndefined();
        expect(wb.definedName('detailonly', { sheet: 'DETAIL', localOnly: true })?.text).toBe(
            'Detail!$A$1',
        );
        expect(wb.definedName('taxrate', { sheet: 'NoSuchSheet' })).toBeUndefined();

        const detailSheet = wb.worksheet('detail');
        expect(detailSheet).toBeDefined();
        if (detailSheet) {
            expect(wb.definedName('TAXRATE', { sheet: detailSheet })?.text).toBe('0.2');
            expect(
                wb.definedNames({ sheet: detailSheet }).map((d) => `${d.name}=${d.text}`),
            ).toEqual(['TaxRate=0.2', 'DetailOnly=Detail!$A$1', 'SharedFlag=1']);
            expect(
                wb.definedNames({ sheet: detailSheet, localOnly: true }).map((d) => d.name),
            ).toEqual(['TaxRate', 'DetailOnly']);
        }
        expect(wb.definedNames().map((d) => d.name)).toEqual(['TaxRate', 'SharedFlag']);
        expect(wb.definedNames({ localOnly: true })).toEqual([]);
        expect(wb.definedNames({ sheet: 'NoSuchSheet' })).toEqual([]);

        // Cross-workbook Sheet scope must be rejected
        const otherWb = openWorkbook(archive);
        const otherSheet = otherWb.worksheet('detail');
        if (otherSheet) {
            expectErrorCode(
                () => wb.definedName('TaxRate', { sheet: otherSheet }),
                'INVALID_WORKBOOK',
            );
        }

        // Cross-sheet table lookup (by displayName & internal name, case-insensitive)
        const byDisplay = wb.table('salestable');
        const byName = wb.table('t_sales');
        expect(byDisplay?.worksheet.name).toBe('Summary');
        expect(byDisplay?.table.ref).toBe('A1:B3');
        expect(byName).toBe(byDisplay);
        expect(wb.table('missing')).toBeUndefined();
        expect(wb.tables()).toEqual([byDisplay]);

        // Person lookup (case-insensitive GUID)
        expect(wb.person(P1.toLowerCase())?.displayName).toBe('Alice');
        expect(wb.person('{00000000-0000-0000-0000-000000000000}')).toBeUndefined();
    });

    it('lazily defers sharedStrings.xml parsing until requested and throws INVALID_SHARED_STRINGS when target missing', () => {
        const missingSst = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/sharedStrings" Target="missing-sst.xml"/>
            </Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData><row r="1"><c r="A1"><v>7</v></c><c r="B1" t="s"/><c r="C1" t="s"><v/></c></row></sheetData></worksheet>`,
        });

        const wb = openWorkbook(missingSst);
        expect(wb.worksheet('S1')?.cell('A1').value).toBe(7);
        expect(wb.worksheet('S1')?.cell('B1').value).toBeNull();
        expect(wb.worksheet('S1')?.cell('B1').valueType).toBe('empty');
        expect(wb.worksheet('S1')?.cell('C1').value).toBeNull();
        expect(wb.worksheet('S1')?.cell('C1').valueType).toBe('empty');
        expectErrorCode(() => wb.parts.sharedStrings(), 'INVALID_SHARED_STRINGS');
        expect(wb.parts.styles()).toBeUndefined();
        expect(wb.parts.styles()).toBeUndefined();

        const multipleSst = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets/></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/sharedStrings" Target="sst1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/sharedStrings" Target="sst2.xml"/>
            </Relationships>`,
            'xl/sst1.xml': `<sst xmlns="${SPREADSHEET_NS}"/>`,
            'xl/sst2.xml': `<sst xmlns="${SPREADSHEET_NS}"/>`,
        });
        expectErrorCode(
            () => openWorkbook(multipleSst).parts.sharedStrings(),
            'INVALID_SHARED_STRINGS',
        );
    });

    it('lazily loads styles.xml, caches result, and throws INVALID_STYLES when styles target is missing', () => {
        const withStyles = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_STRICT_NS}" xmlns:r="${OFFICE_REL_STRICT_NS}"><sheets/></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_STRICT_NS}/styles" Target="styles.xml"/>
            </Relationships>`,
            'xl/styles.xml': `<styleSheet xmlns="${SPREADSHEET_STRICT_NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts></styleSheet>`,
        });
        const wb = openWorkbook(withStyles);
        const styles = wb.parts.styles();
        expect(styles?.path).toBe('/xl/styles.xml');
        expect(styles?.numFmts).toEqual([{ numFmtId: 164, formatCode: '0.00' }]);
        expect(wb.parts.styles()).toBe(styles);
        expect(styles?.xmlDocument().root.name).toBe('styleSheet');

        const missingStyles = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets/></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/styles" Target="missing-styles.xml"/>
            </Relationships>`,
        });
        const brokenWb = openWorkbook(missingStyles);
        expectErrorCode(() => brokenWb.parts.styles(), 'INVALID_STYLES');
        expectErrorCode(() => brokenWb.parts.styles(), 'INVALID_STYLES');

        const multipleStyles = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets/></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/styles" Target="styles1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/styles" Target="styles2.xml"/>
            </Relationships>`,
            'xl/styles1.xml': `<styleSheet xmlns="${SPREADSHEET_NS}"/>`,
            'xl/styles2.xml': `<styleSheet xmlns="${SPREADSHEET_NS}"/>`,
        });
        expectErrorCode(() => openWorkbook(multipleStyles).parts.styles(), 'INVALID_STYLES');
    });

    it('仅为空关系标识保留原位页签，后续页签和局部名称沿用原始索引', () => {
        const open = (attribute: string, id = 2, activeTab = 2) =>
            openWorkbook(
                zipFiles({
                    '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
                    '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="r" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
                    'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                    <bookViews><workbookView activeTab="${activeTab}"/></bookViews>
                    <sheets>
                        <sheet name="First" sheetId="1" r:id="a"/>
                        <sheet name="Module" sheetId="${id}" ${attribute}/>
                        <sheet name="Last" sheetId="3" r:id="c"/>
                    </sheets>
                    <definedNames><definedName name="Local" localSheetId="2">Last!$A$1</definedName></definedNames>
                </workbook>`,
                    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                    <Relationship Id="a" Type="${OFFICE_REL_NS}/worksheet" Target="a.xml"/>
                    <Relationship Id="c" Type="${OFFICE_REL_NS}/worksheet" Target="c.xml"/>
                </Relationships>`,
                    'xl/a.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                    'xl/c.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
                }),
            );
        const wb = open('r:id=""');
        expect(wb.parts.workbook.sheets[1]?.rId).toBe('');
        expect(wb.diagnostics()).toMatchObject([
            {
                code: 'INVALID_VALUE',
                path: '/xl/workbook.xml',
                element: 'sheet',
                attribute: 'id',
                rawValue: '',
            },
        ]);
        expect(wb.tabs[1]).toEqual({
            name: 'Module',
            sheetId: 2,
            tabIndex: 1,
            kind: 'other',
            state: 'visible',
        });
        expect(wb.sheetAt(1)).toBeUndefined();
        expect(wb.sheet('Module')).toBeUndefined();
        expect(wb.worksheetNames).toEqual(['First', 'Last']);
        expect(wb.sheets().map((sheet) => sheet.tabIndex)).toEqual([0, 2]);
        expect(wb.activeSheet()?.name).toBe('Last');
        expect(open('r:id=""', 2, 1).activeSheet()).toBeUndefined();
        expect(wb.definedName('Local', { sheet: 'Last' })?.localSheetId).toBe(2);

        expectErrorCode(() => open(''), 'INVALID_WORKBOOK');
        expectErrorCode(() => open('r:id=""', 0), 'INVALID_WORKBOOK');
        expectErrorCode(() => open('r:id="missing"'), 'MISSING_SHEET_PART');
        expectErrorCode(() => open('r:id=" "'), 'MISSING_SHEET_PART');
    });

    it('throws typed XlsxError on missing workbook, invalid workbook, and missing sheet parts', () => {
        const noWb = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="xml" ContentType="application/xml"/></Types>`,
        });
        expectErrorCode(() => openWorkbook(noWb), 'MISSING_WORKBOOK');

        const wrongRoot = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<notWorkbook xmlns="${SPREADSHEET_NS}"/>`,
        });
        expectErrorCode(() => openWorkbook(wrongRoot), 'INVALID_WORKBOOK');

        const missingSheetPart = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/missing.xml"/></Relationships>`,
        });
        expectErrorCode(() => openWorkbook(missingSheetPart), 'MISSING_SHEET_PART');
    });

    it.each([
        ['Kısa', 'Kisa'],
        ['Kisa', 'Kısa'],
        ['İ', 'I'],
    ])('全局定义名称与页签区分 %s 和 %s', (first, second) => {
        const wb = nameWorkbook(
            first,
            second,
            `<definedName name="${first}">11</definedName>
            <definedName name="${second}">12</definedName>`,
        );
        expect(wb.definedName(first)?.text).toBe('11');
        expect(wb.definedName(second)?.text).toBe('12');
        for (const name of [first, second]) {
            expect(wb.hasSheet(name)).toBe(true);
            expect(wb.hasWorksheet(name)).toBe(true);
            expect(wb.worksheet(name)?.name).toBe(name);
            expect(wb.sheet(name)).toBe(wb.worksheet(name));
        }
        const ascii = second === 'I' ? 'I' : 'Kisa';
        expect(wb.worksheet(ascii.toUpperCase())?.name).toBe(ascii);
        expect(wb.definedName(ascii.toLowerCase())?.name).toBe(ascii);
    });

    it('Data 的局部 Kisa 不遮蔽全局 Kısa', () => {
        const wb = nameWorkbook(
            'Data',
            'Other',
            `<definedName name="Kısa">11</definedName>
            <definedName name="Kisa" localSheetId="0">12</definedName>`,
        );
        const scope = { sheet: 'Data' };
        expect(wb.definedNames(scope).map((dn) => dn.name)).toEqual(['Kisa', 'Kısa']);
        expect(wb.definedName('Kısa', scope)?.text).toBe('11');
        expect(wb.definedName('KISA', scope)?.text).toBe('12');
        expect(wb.definedName('Kisa')).toBeUndefined();
        expect(wb.definedName('KıSA', { ...scope, localOnly: true })).toBeUndefined();
    });

    it('普通工作表与图表工作表按名称分别定位作用域', () => {
        const wb = nameWorkbook(
            'Kısa',
            'Kisa',
            '<definedName name="Rate" localSheetId="1">12</definedName>',
            'chartsheet',
        );
        expect(wb.hasWorksheet('KISA')).toBe(false);
        expect(wb.hasChartsheet('Kısa')).toBe(false);
        expect(wb.hasChartsheet('KISA')).toBe(true);
        expect(wb.chartsheet('Kısa')).toBeUndefined();
        expect(wb.sheet('KISA')?.kind).toBe('chartsheet');
        expect(wb.chartsheet('KISA')).toBe(wb.sheet('Kisa'));
        expect(wb.definedName('Rate', { sheet: 'KISA' })?.text).toBe('12');
        expect(wb.definedName('Rate', { sheet: 'Kısa' })).toBeUndefined();
    });

    it.each([
        ['I', 'i'],
        ['ß', 'ss'],
        ['ß', 'SS'],
        ['ß', 'ẞ'],
        ['Σ', 'σ'],
        ['Σ', 'ς'],
        ['Ä', 'ä'],
        ['Ж', 'ж'],
    ])('页签与定义名称将 %s 和 %s 视为同名', (name, query) => {
        const wb = nameWorkbook(name, 'Data', `<definedName name="${name}">11</definedName>`);
        expect(wb.worksheet(query)?.name).toBe(name);
        expect(wb.definedName(query)?.name).toBe(name);
    });

    it('uses Unicode case folding for non-ASCII sheet, definedName, and table lookups', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheets>
                    <sheet name="οσ" sheetId="1" r:id="rId1"/>
                    <sheet name="Straße" sheetId="2" r:id="rId2"/>
                </sheets>
                <definedNames>
                    <definedName name="ΟΣ">GlobalSigma</definedName>
                    <definedName name="οσ" localSheetId="0">LocalSigma</definedName>
                    <definedName name="straße">GlobalStrasse</definedName>
                </definedNames>
            </workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet2.xml"/>
            </Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheetData/>
                <tableParts count="1"><tablePart r:id="rId1"/></tableParts>
            </worksheet>`,
            'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/table" Target="../tables/table1.xml"/>
            </Relationships>`,
            'xl/tables/table1.xml': `<table xmlns="${SPREADSHEET_NS}" id="1" name="οσ_Tbl" displayName="Straße_Tbl" ref="A1:A2">
                <tableColumns count="1"><tableColumn id="1" name="Col1"/></tableColumns>
            </table>`,
            'xl/worksheets/sheet2.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
        });

        const wb = openWorkbook(bytes);

        // Greek final sigma (οσ / ος / ΟΣ)
        expect(wb.hasSheet('ΟΣ')).toBe(true);
        expect(wb.worksheet('ΟΣ')?.name).toBe('οσ');
        expect(wb.worksheet('ος')?.name).toBe('οσ');

        // German eszett (ß / ẞ / SS)
        expect(wb.hasWorksheet('STRASSE')).toBe(true);
        expect(wb.worksheet('STRASSE')?.name).toBe('Straße');
        expect(wb.worksheet('STRAẞE')?.name).toBe('Straße');

        // Defined name lookup & local shadowing across Greek/German case folding
        expect(wb.definedName('οσ')?.text).toBe('GlobalSigma');
        expect(wb.definedName('ΟΣ', { sheet: 'ΟΣ' })?.text).toBe('LocalSigma');
        expect(wb.definedNames({ sheet: 'ΟΣ' }).map((dn) => [dn.name, dn.text])).toEqual([
            ['οσ', 'LocalSigma'],
            ['straße', 'GlobalStrasse'],
        ]);
        expect(wb.definedName('STRASSE')?.text).toBe('GlobalStrasse');

        // Table lookup across Greek/German case folding
        expect(wb.table('ΟΣ_TBL')?.table.name).toBe('οσ_Tbl');
        expect(wb.table('STRASSE_TBL')?.table.displayName).toBe('Straße_Tbl');
    });

    it('deduplicates parsed WorksheetPart and ChartsheetPart caches by resolved OPC path', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/>
            </Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheets>
                    <sheet name="W1" sheetId="1" r:id="rId1"/>
                    <sheet name="W2" sheetId="2" r:id="rId2"/>
                    <sheet name="C1" sheetId="3" r:id="rId3"/>
                    <sheet name="C2" sheetId="4" r:id="rId4"/>
                </sheets>
            </workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId3" Type="${OFFICE_REL_NS}/chartsheet" Target="chartsheets/sheet1.xml"/>
                <Relationship Id="rId4" Type="${OFFICE_REL_NS}/chartsheet" Target="chartsheets/sheet1.xml"/>
            </Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
            'xl/chartsheets/sheet1.xml': `<chartsheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">
                <sheetViews><sheetView workbookViewId="0"/></sheetViews>
                <drawing r:id="rId1"/>
            </chartsheet>`,
            'xl/chartsheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/drawing" Target="../drawings/drawing1.xml"/>
            </Relationships>`,
            'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>`,
        });

        const wb = openWorkbook(bytes);
        const w1 = wb.worksheet('W1');
        const w2 = wb.worksheet('W2');
        expect(w1).toBeDefined();
        expect(w2).toBeDefined();
        expect(w1).not.toBe(w2);
        expect(w1?.tabIndex).toBe(0);
        expect(w2?.tabIndex).toBe(1);
        expect(w1?.parts.worksheet).toBe(w2?.parts.worksheet);
        expect(w1?.xmlDocument()).toBe(w2?.xmlDocument());

        const c1 = wb.chartsheet('C1');
        const c2 = wb.chartsheet('C2');
        expect(c1).toBeDefined();
        expect(c2).toBeDefined();
        expect(c1).not.toBe(c2);
        expect(c1?.tabIndex).toBe(2);
        expect(c2?.tabIndex).toBe(3);
        expect(c1?.parts.chartsheet).toBe(c2?.parts.chartsheet);
        expect(c1?.xmlDocument()).toBe(c2?.xmlDocument());
        expect(c1?.parts.drawing()).toBe(c2?.parts.drawing());
        expect(wb.parts.workbook.diagnostics).toEqual([]);
        expect(w1?.parts.worksheet.diagnostics).toEqual([]);
        expect(wb.diagnostics()).toEqual([]);
    });

    it('wb.diagnostics() aggregates loaded Parts without triggering lazy parsing of unvisited Parts', () => {
        const bytes = zipFiles({
            '[Content_Types].xml': `<Types xmlns="${CT_NS}">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
            </Types>`,
            '_rels/.rels': `<Relationships xmlns="${REL_NS}"><Relationship Id="rId1" Type="${OFFICE_REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
            'xl/workbook.xml': `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
            'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${REL_NS}">
                <Relationship Id="rId1" Type="${OFFICE_REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>
                <Relationship Id="rId2" Type="${OFFICE_REL_NS}/styles" Target="missing-styles.xml"/>
            </Relationships>`,
            'xl/worksheets/sheet1.xml': `<worksheet xmlns="${SPREADSHEET_NS}"><sheetData/></worksheet>`,
        });

        const wb = openWorkbook(bytes);
        // Unvisited broken styles.xml target must not be loaded by diagnostics()
        expect(wb.diagnostics()).toEqual([]);
        expect(wb.worksheet('S1')?.parts.worksheet.diagnostics).toEqual([]);
        expect(wb.diagnostics()).toEqual([]);
        expectErrorCode(() => wb.parts.styles(), 'INVALID_STYLES');
    });
});

function expectErrorCode(fn: () => void, code: string): void {
    try {
        fn();
        expect.unreachable(`expected ${code}`);
    } catch (err) {
        expect(err).toBeInstanceOf(XlsxError);
        expect((err as XlsxError).code).toBe(code);
    }
}
