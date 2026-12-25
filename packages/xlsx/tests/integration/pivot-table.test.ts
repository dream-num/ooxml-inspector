import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OFFICE_REL_NS, X15 } from '../../src/common/namespace.js';
import { type X15PivotTableReferencesExtension, openWorkbook } from '../../src/index.js';

function sales(name: string) {
    const path = new URL(`../fixtures/excel-native/${name}.xlsx`, import.meta.url);
    const ws = openWorkbook(readFileSync(path)).worksheet('Sales');
    if (!ws) throw new Error(name);
    return ws;
}

it('仅在工作簿显式声明引用时加载迁移的透视表，工作表和标准缓存独立读取', () => {
    const original = readFileSync(
        new URL('../fixtures/excel-native/drawing/pivot-chart-formats.xlsx', import.meta.url),
    );
    const baseline = openWorkbook(original);
    expect(baseline.worksheet('Sales')?.parts.pivotTables()).toHaveLength(3);
    expect(baseline.parts.pivotTables()).toEqual([]);

    const files = unzipSync(original);
    function replace(path: string, from: string, to: string) {
        const bytes = files[path];
        if (!bytes) throw new Error(`样张缺少 ${path}`);
        const xml = strFromU8(bytes);
        expect(xml).toContain(from);
        files[path] = strToU8(xml.replace(from, to));
    }
    const target = 'pivotTables/pivotTable2.xml';
    replace(
        'xl/worksheets/_rels/sheet1.xml.rels',
        `<Relationship Id="rId2" Type="${OFFICE_REL_NS}/pivotTable" Target="../${target}"/>`,
        '',
    );
    replace(
        'xl/_rels/workbook.xml.rels',
        '</Relationships>',
        `<Relationship Id="rId99" Type="${OFFICE_REL_NS}/pivotTable" Target="${target}"/></Relationships>`,
    );
    const control = openWorkbook(zipSync(files));
    expect(control.rawPart.resolveRel('rId99')?.path).toBe(`/xl/${target}`);
    expect(control.parts.workbook.extLst.some((e) => e.type === 'pivotTableReferences')).toBe(
        false,
    );
    expect(control.parts.pivotTables()).toEqual([]);

    const uri = '{983426D0-5260-488c-9760-48F4B6AC55F4}';
    replace(
        'xl/workbook.xml',
        '</extLst>',
        `<ext uri="${uri}" xmlns:x15="${X15}"><x15:pivotTableReferences>
            <x15:pivotTableReference r:id="rId99"/>
        </x15:pivotTableReferences></ext></extLst>`,
    );
    const declared = openWorkbook(zipSync(files));
    expect(declared.parts.workbook.extLst.at(-1)).toEqual({
        type: 'pivotTableReferences',
        uri,
        pivotTableReferences: [{ rId: 'rId99' }],
    } satisfies X15PivotTableReferencesExtension);
    const tables = declared.parts.pivotTables();
    expect(tables).toMatchObject([{ path: `/xl/${target}`, cacheId: 346 }]);
    expect(declared.parts.pivotTables()).toBe(tables);
    for (const wb of [control, declared]) {
        expect(
            wb
                .worksheet('Sales')
                ?.parts.pivotTables()
                .map((t) => t.path),
        ).toEqual(['/xl/pivotTables/pivotTable3.xml', '/xl/pivotTables/pivotTable1.xml']);
        expect(wb.parts.workbook.pivotCaches.map((ref) => ref.cacheId)).toEqual([346, 347]);
        expect(wb.parts.pivotCacheDefinitions()).toHaveLength(2);
    }
});

describe('Excel 透视表定义', () => {
    it('按标签和按第二个值字段降序时，仅后者声明自动排序区域', () => {
        const firstField = (name: string) =>
            sales(name).parts.pivotTables()[0]?.pivotFields?.fields[0];
        const label = firstField('worksheet/pivot-sort-label');
        expect(label?.sortType).toBe('descending');
        expect(label?.autoSortScope).toBeUndefined();
        expect(firstField('worksheet/pivot-sort-value')).toMatchObject({
            sortType: 'descending',
            autoSortScope: {
                pivotArea: {
                    dataOnly: false,
                    outline: false,
                    fieldPosition: 0,
                    references: {
                        count: 1,
                        items: [{ field: 4294967294, count: 1, selected: false, x: [{ v: 1 }] }],
                    },
                },
            },
        });
    });
    it('按工作表关系顺序列出三张透视表，保留共享缓存的两张定义', () => {
        const ws = sales('workbook/pivot-cache-references');
        const tables = ws.parts.pivotTables();
        expect(tables.map(({ name, cacheId, location }) => [name, cacheId, location.ref])).toEqual([
            ['数据透视表1', 0, 'A9:B13'],
            ['数据透视表2', 0, 'E9:F13'],
            ['数据透视表3', 4, 'I9:J12'],
        ]);
        expect(tables[0]?.dataFields?.fields[0]).toMatchObject({
            fld: 2,
            subtotal: undefined,
            baseField: 0,
            baseItem: 0,
        });
        for (const table of tables) {
            expect(table.pivotHierarchies).toBeUndefined();
            expect(table.rowHierarchiesUsage).toBeUndefined();
            expect(table.colHierarchiesUsage).toBeUndefined();
        }
        expect(tables[0]?.location.rowPageCount).toBeUndefined();
        expect(tables[0]?.location.colPageCount).toBeUndefined();
    });
    it('报表筛选项位于 B7，透视表声明的区域从 A9 开始', () => {
        const ws = sales('worksheet/pivot-table-page');
        expect(ws.cell('B7').value).toBe('Tea');
        expect(ws.parts.pivotTables()).toMatchObject([
            {
                name: '数据透视表1',
                cacheId: 39,
                pageFields: { count: 1, fields: [{ fld: 1, item: 1, hier: -1 }] },
                dataCaption: '值',
                location: {
                    ref: 'A9:B11',
                    firstHeaderRow: 1,
                    firstDataRow: 1,
                    firstDataCol: 1,
                    rowPageCount: 1,
                    colPageCount: 1,
                },
            },
        ]);
    });

    it('读取同一透视表的普通格式、字段范围条件格式和透视图格式', () => {
        const table = sales('worksheet/pivot-formats').parts.pivotTables()[0];
        expect(table?.formats?.count).toBe(4);
        expect(table?.formats?.items.map((item) => item.dxfId)).toEqual([3, 2, 1, 0]);
        expect(table?.formats?.items[1]?.pivotArea).toMatchObject({
            dataOnly: false,
            labelOnly: true,
        });
        expect(table?.formats?.items[2]?.pivotArea).toMatchObject({
            grandRow: true,
            outline: false,
        });
        expect(table?.conditionalFormats).toMatchObject({
            count: 1,
            items: [
                {
                    priority: 1,
                    scope: 'field',
                    type: undefined,
                    pivotAreas: {
                        count: 1,
                        items: [
                            {
                                references: {
                                    count: 2,
                                    items: [
                                        { field: 4294967294, selected: false, x: [{ v: 0 }] },
                                        { field: 0, count: 0, selected: false, x: [] },
                                    ],
                                },
                            },
                        ],
                    },
                },
            ],
        });
        expect(table?.chartFormats).toMatchObject({
            count: 1,
            items: [
                {
                    chart: 0,
                    format: 0,
                    series: true,
                    pivotArea: { type: 'data', outline: false, fieldPosition: 0 },
                },
            ],
        });
    });

    it('区分行列字段索引、字段成员和汇总方式', () => {
        const ws = sales('worksheet/pivot-table-column');
        const [pt] = ws.parts.pivotTables();
        expect(pt).toMatchObject({
            dataCaption: '值',
            applyNumberFormats: false,
            applyWidthHeightFormats: true,
            location: { ref: 'A9:D14', firstHeaderRow: 1, firstDataRow: 2, firstDataCol: 1 },
            pivotFields: {
                count: 3,
                fields: [
                    {
                        axis: 'axisRow',
                        showAll: false,
                        items: {
                            count: 4,
                            items: [{ x: 0 }, { x: 2 }, { x: 1 }, { t: 'default' }],
                        },
                    },
                    { axis: 'axisCol', items: { items: [{ x: 1 }, { x: 0 }, { t: 'default' }] } },
                    { dataField: true, axis: undefined },
                ],
            },
            rowFields: { fields: [{ x: 0 }] },
            colFields: { fields: [{ x: 1 }] },
            colItems: { items: [{ x: [{ v: undefined }] }, { x: [{ v: 1 }] }, { t: 'grand' }] },
            dataFields: { fields: [{ subtotal: 'average', fld: 2 }] },
            pivotTableStyleInfo: {
                name: 'PivotStyleLight16',
                showRowHeaders: true,
                showRowStripes: false,
            },
        });
        expect(pt?.extLst[0]?.type).toBe('pivotTableDefinition');
        expect(ws.cell('D14').value).toBe(6.5);
    });
    it('保留列轴的 -2、重复值字段和百分比显示方式', () => {
        const ws = sales('worksheet/pivot-table-percent');
        expect(ws.parts.pivotTables()[0]).toMatchObject({
            dataOnRows: undefined,
            colFields: { fields: [{ x: -2 }] },
            dataFields: {
                count: 2,
                fields: [
                    { fld: 2, showDataAs: undefined },
                    { fld: 2, showDataAs: 'percentOfTotal', numFmtId: 10 },
                ],
            },
            colItems: { items: [{ i: undefined }, { i: 1, x: [{ v: 1 }] }] },
        });
        expect(ws.cell('C10').value).toBeCloseTo(10 / 26);
    });
    it('移动值字段到行时保留行项目的重复数、值字段位置与省略的索引', () => {
        const [pt] = sales('worksheet/pivot-table-onrows').parts.pivotTables();
        expect(pt?.dataOnRows).toBe(true);
        expect(pt?.rowFields?.fields).toEqual([{ x: 0 }, { x: -2 }]);
        expect(pt?.rowItems?.items.slice(0, 3)).toEqual([
            { t: undefined, r: undefined, i: undefined, x: [{ v: undefined }] },
            { t: undefined, r: 1, i: undefined, x: [{ v: undefined }] },
            { t: undefined, r: 1, i: 1, x: [{ v: 1 }] },
        ]);
        expect(pt?.colItems?.items[0]?.x).toEqual([]);
    });
});

it('分别读取值行、替代文字与布局默认值，保留原生文件的空布局声明', () => {
    const original = sales('worksheet/pivot-table-page').parts.pivotTables()[0];
    expect(original?.extLst).toMatchObject([
        {
            type: 'pivotTableDefinition',
            hideValuesRow: true,
            altText: undefined,
            fillDownLabelsDefault: undefined,
        },
        {
            type: 'pivotTableDefinition16',
            EnabledSubtotalsDefault: undefined,
            SubtotalsOnTopDefault: undefined,
            InsertBlankRowDefault: undefined,
        },
    ]);
    const file = new URL('../fixtures/excel-resaved/worksheet/pivot-layout.xlsx', import.meta.url);
    const pt = openWorkbook(readFileSync(file)).worksheet('Sales')?.parts.pivotTables()[0];
    expect(pt?.extLst).toMatchObject([
        {
            type: 'pivotTableDefinition',
            hideValuesRow: true,
            fillDownLabelsDefault: true,
            altText: 'Sales & Tea',
            altTextSummary: 'Regional sales',
        },
        {
            type: 'pivotTableDefinition16',
            EnabledSubtotalsDefault: undefined,
            SubtotalsOnTopDefault: false,
            InsertBlankRowDefault: true,
        },
    ]);
});

it('在原生透视表副本追加字段列表声明，原布局和未知扩展独立保留', () => {
    const file = new URL(
        '../fixtures/excel-native/worksheet/pivot-table-page.xlsx',
        import.meta.url,
    );
    const files = unzipSync(readFileSync(file));
    const key = 'xl/pivotTables/pivotTable1.xml';
    const bytes = files[key];
    if (!bytes) throw new Error('缺少透视表样张');
    const payload =
        '<ext uri="{E67621CE-5B39-4880-91FE-76760E9C1902}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:pivotTableUISettings><x15:activeTabTopLevelEntity name="[Store]"/><x15:activeTabTopLevelEntity name="[Time]"/><x15:extLst><ext uri="other"/></x15:extLst></x15:pivotTableUISettings></ext>';
    files[key] = strToU8(
        strFromU8(bytes).replace(
            '</extLst></pivotTableDefinition>',
            `${payload}</extLst></pivotTableDefinition>`,
        ),
    );
    const table = openWorkbook(zipSync(files)).worksheet('Sales')?.parts.pivotTables()[0];
    expect(table?.extLst.map((e) => e.type)).toEqual([
        'pivotTableDefinition',
        'pivotTableDefinition16',
        'pivotTableUISettings',
    ]);
    expect(table?.extLst[2]).toMatchObject({
        sourceDataName: undefined,
        relNeededHidden: undefined,
        activeTabTopLevelEntities: [
            { name: '[Store]', type: undefined },
            { name: '[Time]', type: undefined },
        ],
        extLst: [{ type: 'unknown', uri: 'other' }],
    });
});
