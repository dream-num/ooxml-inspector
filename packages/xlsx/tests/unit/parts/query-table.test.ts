import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    SPREADSHEET_STRICT_NS as ns,
    OFFICE_REL_STRICT_NS as rel,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const attrs = 'name="Sales_x0020_Data" connectionId="7"';
const query = (body = '', attributes = attrs) =>
    `<queryTable xmlns="${ns}" xmlns:x="urn:other" ${attributes}>${body}</queryTable>`;
const link = (id: string, file = 'first') =>
    `<Relationship Id="${id}" Type="${rel}/queryTable" Target="../data/${file}.xml"/>`;
const fields = '<queryTableFields><queryTableField id="1"/></queryTableFields>';
const refresh = (body: string, attributes = '') =>
    `<queryTableRefresh ${attributes}>${body}</queryTableRefresh>`;
const ext = '<extLst><ext uri="u"><x:flag/></ext></extLst>';
const deleted = '<queryTableDeletedFields><deletedField name="Old"/></queryTableDeletedFields>';

function worksheet(xml: string, direct = link('q'), tableLinks?: string) {
    const rels = (items: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`,
        );
    const table = tableLinks === undefined ? '' : '<tableParts><tablePart r:id="t"/></tableParts>';
    const ws = openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="xml" ContentType="application/xml"/>
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`),
            '_rels/.rels': rels(
                `<Relationship Id="wb" Type="${rel}/officeDocument" Target="xl/workbook.xml"/>`,
            ),
            'xl/workbook.xml': strToU8(
                `<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet sheetId="1" name="S" r:id="s"/></sheets></workbook>`,
            ),
            'xl/_rels/workbook.xml.rels': rels(
                `<Relationship Id="s" Type="${rel}/worksheet" Target="sheet.xml"/><Relationship Id="c" Type="${rel}/connections" Target="missing.xml"/>`,
            ),
            'xl/sheet.xml': strToU8(
                `<worksheet xmlns="${ns}" xmlns:r="${rel}"><sheetData/>${table}</worksheet>`,
            ),
            'xl/_rels/sheet.xml.rels': rels(
                `<Relationship Id="t" Type="${rel}/table" Target="table.xml"/>${direct}`,
            ),
            'xl/table.xml': strToU8('<notATable/>'),
            'xl/_rels/table.xml.rels': rels(tableLinks ?? link('unreferenced')),
            'data/first.xml': strToU8(xml),
            'data/second.xml': strToU8(query('', 'name="Other" connectionId="3"')),
        }),
    ).worksheet('S');
    if (!ws) throw new Error('Missing worksheet');
    return ws;
}

describe('查询表关系', () => {
    it('先按工作表关系顺序、再按表格引用顺序读取，保留重复位置并按路径复用', () => {
        const ws = worksheet(query(), link('b', 'second') + link('a'), link('tableQuery'));
        const items = ws.parts.queryTables();
        expect(items.map((item) => item.name)).toEqual(['Other', 'Sales Data', 'Sales Data']);
        expect(items[1]).toBe(items[2]);
        expect(ws.parts.queryTables()).toBe(items);
        expect(items[1]).toMatchObject({
            path: '/data/first.xml',
            connectionId: 7,
            headers: undefined,
            queryTableRefresh: undefined,
            extLst: [],
        });
        expect(items[1]?.xmlDocument()).toBe(items[1]?.xmlDocument());
        expect(() => ws.parts.tables()).toThrowError(
            expect.objectContaining({ code: 'INVALID_TABLE' }),
        );
    });
    it('忽略未引用的表格和未关联的查询表文件', () => {
        expect(worksheet('<bad/>', '').parts.queryTables()).toEqual([]);
    });
    it('拒绝同一表格指向两个不同的查询表', () => {
        const ws = worksheet(query(), '', link('a') + link('b', 'second'));
        expect(() => ws.parts.queryTables()).toThrowError(
            expect.objectContaining({ code: 'INVALID_QUERY_TABLE', path: '/xl/table.xml' }),
        );
    });
    it.each([
        [link('bad', 'missing'), '/data/missing.xml'],
        [
            `<Relationship Id="bad" Type="${rel}/queryTable" Target="https://example.org/query" TargetMode="External"/>`,
            '/xl/sheet.xml',
        ],
    ] as const)('仅在加载时拒绝损坏的目标，失败不缓存部分结果 %s', (bad, path) => {
        const ws = worksheet(query(), link('ok') + bad);
        for (let i = 0; i < 2; i++) {
            expect(() => ws.parts.queryTables()).toThrowError(
                expect.objectContaining({ code: 'INVALID_QUERY_TABLE', path }),
            );
        }
    });
});

describe('查询表声明', () => {
    it('按声明保留后台刷新和字段开关，不从其他开关推断省略值', () => {
        const xml = query(
            refresh(`<queryTableFields>
            <queryTableField id="1" dataBound="0" clipped="1"/>
            <queryTableField id="2" dataBound="0" rowNumbers="true"/>
            <queryTableField id="3" fillFormulas="1"/>
            <queryTableField id="4" dataBound="true" fillFormulas="true"/>
        </queryTableFields>`),
            `${attrs} firstBackgroundRefresh="1" backgroundRefresh="0"`,
        );
        const part = worksheet(xml).parts.queryTables()[0];
        expect(part).toMatchObject({
            firstBackgroundRefresh: true,
            backgroundRefresh: false,
            diagnostics: [],
        });
        expect(part?.queryTableRefresh?.queryTableFields.fields).toMatchObject([
            { dataBound: false, clipped: true },
            { dataBound: false, rowNumbers: true },
            { dataBound: undefined, fillFormulas: true },
            { dataBound: true, fillFormulas: true },
        ]);
    });

    it('查询表收集刷新排序区域的诊断', () => {
        const ws = worksheet(query(refresh(`${fields}<sortState ref="3:5"/>`)));
        const part = ws.parts.queryTables()[0];
        expect(part?.queryTableRefresh?.sortState?.ref).toBe('3:5');
        expect(part?.diagnostics).toMatchObject([
            {
                path: '/data/first.xml',
                code: 'INVALID_VALUE',
                element: 'sortState',
                rawValue: '3:5',
            },
        ]);
    });

    it('区分声明计数与实际长度，保留字段顺序、删除记录、排序和三级扩展', () => {
        const xml = query(
            refresh(
                `<queryTableFields count="9">
            <queryTableField id="2" name="A_x0020_B" tableColumnId="0" dataBound="false" fillFormulas="1">${ext}</queryTableField>
            <x:queryTableField/><queryTableField id="1" rowNumbers="1" clipped="false"/>
          </queryTableFields><queryTableDeletedFields count="0"><deletedField name="X_x0020_Y"/></queryTableDeletedFields>
          <sortState ref="G2:H3"><sortCondition ref="H2:H3" descending="1"/></sortState>${ext}`,
                'minimumVersion="3" nextId="+003" unboundColumnsLeft="0" unboundColumnsRight="2" fieldIdWrapped="0" preserveSortFilterLayout="1" headersInLastRefresh="false"',
            ) + ext,
            `${attrs} xmlns:r="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16" r:uid="&#x9;{71A58646-C315-2046-B717-18D88E3E829B} " headers="0" growShrinkType="insertClear" adjustColumnWidth=" true " refreshOnLoad="false" autoFormatId="0" applyNumberFormats="1"`,
        );
        const part = worksheet(xml).parts.queryTables()[0];
        expect(part).toMatchObject({
            uid: '{71A58646-C315-2046-B717-18D88E3E829B}',
            headers: false,
            growShrinkType: 'insertClear',
            adjustColumnWidth: true,
            refreshOnLoad: false,
            autoFormatId: 0,
            applyNumberFormats: true,
        });
        const info = part?.queryTableRefresh;
        expect(info).toMatchObject({
            minimumVersion: 3,
            nextId: 3,
            unboundColumnsLeft: 0,
            unboundColumnsRight: 2,
            fieldIdWrapped: false,
            preserveSortFilterLayout: true,
            headersInLastRefresh: false,
            queryTableFields: {
                count: 9,
                fields: [
                    { id: 2, name: 'A B', tableColumnId: 0, dataBound: false, fillFormulas: true },
                    { id: 1, name: undefined, rowNumbers: true, clipped: false },
                ],
            },
            queryTableDeletedFields: { count: 0, fields: [{ name: 'X Y' }] },
            sortState: { ref: 'G2:H3', sortConditions: [{ ref: 'H2:H3', descending: true }] },
        });
        for (const list of [part?.extLst, info?.extLst, info?.queryTableFields.fields[0]?.extLst]) {
            expect(list?.[0]).toMatchObject({ type: 'unknown', uri: 'u' });
            expect(list?.[0]?.node.rawStr()).toContain('<x:flag/>');
        }
    });
    it('保留显式布尔值与整数边界，省略的依赖属性只在校验时使用默认值', () => {
        const xml = query(
            refresh(fields, 'minimumVersion="255" nextId="4294967295"'),
            `${attrs} firstBackgroundRefresh="true" fillFormulas="0" disableEdit="1" rowNumbers="true" disableRefresh="false" intermediate="0" removeDataOnSave="1" preserveFormatting="0" applyBorderFormats="1" applyPatternFormats="1" applyAlignmentFormats="false" applyWidthHeightFormats="true"`,
        );
        expect(worksheet(xml).parts.queryTables()[0]).toMatchObject({
            firstBackgroundRefresh: true,
            backgroundRefresh: undefined,
            fillFormulas: false,
            disableEdit: true,
            rowNumbers: true,
            disableRefresh: false,
            intermediate: false,
            removeDataOnSave: true,
            preserveFormatting: false,
            applyBorderFormats: true,
            applyPatternFormats: true,
            applyAlignmentFormats: false,
            applyWidthHeightFormats: true,
            queryTableRefresh: {
                minimumVersion: 255,
                nextId: 4294967295,
                queryTableFields: { fields: [{ id: 1, dataBound: undefined }] },
            },
        });
    });
    it.each(['insertDelete', 'insertClear', 'overwriteClear'])(
        '允许空字段集合，保留 %s',
        (mode) => {
            const part = worksheet(
                query(
                    refresh('<queryTableFields/>'),
                    `${attrs} growShrinkType="${mode}" x:uid="ignored"`,
                ),
            ).parts.queryTables()[0];
            expect(part).toMatchObject({
                growShrinkType: mode,
                uid: undefined,
                queryTableRefresh: {
                    queryTableFields: { count: undefined, fields: [] },
                    queryTableDeletedFields: undefined,
                },
            });
        },
    );
    it.each([
        '<queryTable/>',
        query('', 'name="x"'),
        query('', 'connectionId="2"'),
        query('', 'name="x" connectionId="-1"'),
        ...[
            'refreshOnLoad="yes"',
            'firstBackgroundRefresh="yes" backgroundRefresh="0"',
            'headers="&#160;1"',
            'growShrinkType="insert"',
            'autoFormatId="4294967296"',
            'xmlns:r="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16" r:uid=""',
            'xmlns:r="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16" r:uid="{71a58646-c315-2046-b717-18d88e3e829b}"',
            'xmlns:r="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16" r:uid="71A58646-C315-2046-B717-18D88E3E829B"',
            'xmlns:r="http://schemas.microsoft.com/office/spreadsheetml/2017/revision16" r:uid="&#160;{71A58646-C315-2046-B717-18D88E3E829B}"',
        ].map((raw) => query('', `${attrs} ${raw}`)),
        query('<unknown/>'),
        query(ext + refresh(fields)),
        query(refresh(fields).repeat(2)),
        query(refresh(fields, 'minimumVersion="256"')),
        ...[
            '',
            fields + fields,
            deleted + fields,
            `${fields}<queryTableDeletedFields/>`,
            `${fields}<queryTableDeletedFields><deletedField/></queryTableDeletedFields>`,
            `${fields}<sortState/>`,
            '<queryTableFields count="x"/>',
        ].map((body) => query(refresh(body))),
        ...[
            '<queryTableField/>',
            '<queryTableField id="1"/><queryTableField id="01"/>',
            '<queryTableField id="1" name="A"/><queryTableField id="2" name="_x0041_"/>',
            `<queryTableField id="1">${ext}${ext}</queryTableField>`,
        ].map((body) => query(refresh(`<queryTableFields>${body}</queryTableFields>`))),
    ])('拒绝非法查询表声明 %#', (xml) => {
        const ws = worksheet(xml);
        expect(() => ws.parts.queryTables()).toThrowError(
            expect.objectContaining({ code: 'INVALID_QUERY_TABLE', path: '/data/first.xml' }),
        );
    });
});
