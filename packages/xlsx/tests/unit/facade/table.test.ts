import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';

import {
    SPREADSHEET_STRICT_NS as ns,
    OFFICE_REL_STRICT_NS as rel,
} from '../../../src/common/namespace.js';
import { FTable, FTableColumn, openWorkbook } from '../../../src/index.js';

const queryLink = (id: string, target = 'query.xml') =>
    `<Relationship Id="${id}" Type="${rel}/queryTable" Target="${target}"/>`;
const query = `<queryTable xmlns="${ns}" name="Q" connectionId="7"/>`;
const rels = (body: string) =>
    strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
    );

function workbook(
    options: {
        attrs?: string;
        ref?: string;
        tableLinks?: string;
        sheetLinks?: string;
        queryXml?: string;
        connections?: string;
    } = {},
) {
    const connectionsLink =
        options.connections === undefined
            ? ''
            : `<Relationship Id="c" Type="${rel}/connections" Target="connections.xml"/>`;
    const wb = openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
        </Types>`),
            '_rels/.rels': rels(
                `<Relationship Id="wb" Type="${rel}/officeDocument" Target="xl/workbook.xml"/>`,
            ),
            'xl/workbook.xml': strToU8(`<workbook xmlns="${ns}" xmlns:r="${rel}">
            <sheets><sheet name="Sheet" sheetId="1" r:id="s"/></sheets></workbook>`),
            'xl/_rels/workbook.xml.rels': rels(
                `<Relationship Id="s" Type="${rel}/worksheet" Target="sheet.xml"/>${connectionsLink}`,
            ),
            'xl/sheet.xml': strToU8(`<worksheet xmlns="${ns}" xmlns:r="${rel}"><sheetData/>
            <tableParts><tablePart r:id="t"/></tableParts></worksheet>`),
            'xl/_rels/sheet.xml.rels': rels(
                `<Relationship Id="t" Type="${rel}/table" Target="table.xml"/>${options.sheetLinks ?? ''}`,
            ),
            // 容器 count 故意与实际列数不同，两列名称经 normalizeName 后相同。
            'xl/table.xml':
                strToU8(`<table xmlns="${ns}" id="9" displayName="Sales" ref="${options.ref ?? 'C5:D8'}" ${options.attrs ?? ''}>
            <tableColumns count="3"><tableColumn id="17" name="Straße" totalsRowLabel="Total"/>
            <tableColumn id="4" name="STRASSE" totalsRowFunction="sum"/></tableColumns></table>`),
            'xl/_rels/table.xml.rels': rels(options.tableLinks ?? ''),
            'xl/query.xml': strToU8(options.queryXml ?? query),
            'xl/connections.xml': strToU8(
                `<connections xmlns="${ns}">${options.connections ?? ''}</connections>`,
            ),
        }),
    );
    const ws = wb.worksheetAt(0);
    if (!ws) throw new Error('缺少工作表');
    return { wb, ws };
}

describe('表格与表格列', () => {
    it('工作簿、工作表和缺失单元格共用表格，按列声明位置切片并保留原始属性', () => {
        const { wb, ws } = workbook({ attrs: 'totalsRowCount="1"' });
        const table = ws.cell('D8').table();
        if (!table) throw new Error('缺少表格');
        expect(table).toBeInstanceOf(FTable);
        expect(table.worksheet).toBe(ws);
        expect(table.partModel).toBe(ws.parts.tables()[0]);
        expect(table.partModel.headerRowCount).toBeUndefined();
        expect(table.partModel.tableType).toBeUndefined();
        expect(table).toMatchObject({
            id: 9,
            name: undefined,
            displayName: 'Sales',
            tableType: 'worksheet',
            headerRowCount: 1,
            totalsRowCount: 1,
        });
        expect(wb.table('SALES')).toBe(table);
        expect(wb.tables()[0]).toBe(table);
        expect(wb.tables()).toBe(wb.tables());
        expect(ws.table('sales')).toBe(table);
        expect(ws.tables()[0]).toBe(table);
        expect(ws.tables()).toBe(ws.tables());
        expect(ws.cell('C5').table()).toBe(table);
        expect(ws.cell('C9').table()).toBeUndefined();
        expect(ws.usedRange()).toBeUndefined();

        const columns = table.columns();
        expect(table.columns()).toBe(columns);
        expect(columns).toHaveLength(2);
        expect(table.column('strasse')).toBe(columns[0]);
        expect(table.column('missing')).toBeUndefined();
        expect(columns[0]).toMatchObject({
            index: 0,
            id: 17,
            name: 'Straße',
            totalsRowFunction: 'none',
            totalsRowLabel: 'Total',
        });
        const second = columns[1];
        expect(second).toBeInstanceOf(FTableColumn);
        expect(second?.table).toBe(table);
        expect(second?.partModel).toBe(table.partModel.tableColumns[1]);
        expect(second).toMatchObject({
            index: 1,
            id: 4,
            name: 'STRASSE',
            totalsRowFunction: 'sum',
            totalsRowLabel: undefined,
        });
        expect(second?.range.ref).toBe('D5:D8');
        expect(second?.headerRange?.ref).toBe('D5');
        expect(second?.dataRange?.ref).toBe('D6:D7');
        expect(second?.totalsRange?.ref).toBe('D8');
    });

    it.each([
        ['C5:D8', '', 'C5:D5', 'C6:D8', undefined, 'C6:C8'],
        ['C5:D8', 'totalsRowCount="0" totalsRowShown="1"', 'C5:D5', 'C6:D8', undefined, 'C6:C8'],
        ['C5:D8', 'headerRowCount="0"', undefined, 'C5:D8', undefined, 'C5:C8'],
        ['C5:D8', 'headerRowCount="0" totalsRowCount="1"', undefined, 'C5:D7', 'C8:D8', 'C5:C7'],
        ['C5:D5', '', 'C5:D5', undefined, undefined, undefined],
        ['C5:D6', 'totalsRowCount="1"', 'C5:D5', undefined, 'C6:D6', undefined],
    ] as const)(
        '按实际行数划分区域，允许零数据行 %s %s',
        (ref, attrs, header, data, totals, columnData) => {
            const table = workbook({ ref, attrs }).ws.tables()[0];
            if (!table) throw new Error('缺少表格');
            expect(table.range.ref).toBe(ref);
            expect(table.headerRange?.ref).toBe(header);
            expect(table.dataRange?.ref).toBe(data);
            expect(table.totalsRange?.ref).toBe(totals);
            expect(table.totalsRowCount).toBe(totals ? 1 : 0);
            const column = table.columns()[0];
            expect(column?.headerRange?.ref).toBe(header?.split(':')[0]);
            expect(column?.dataRange?.ref).toBe(columnData);
            expect(column?.totalsRange?.ref).toBe(totals?.split(':')[0]);
        },
    );

    it.each([
        ['C5:D8', 'headerRowCount="2"'],
        ['C5:D8', 'totalsRowCount="2"'],
        ['C5:D8', 'totalsRowCount="1" totalsRowShown="false"'],
        ['C5:D5', 'totalsRowCount="1"'],
        ['C5:E8', ''],
        ['C5:C8', ''],
    ])('仅构造表格门面时拒绝矛盾声明 %s %s', (ref, attrs) => {
        const { wb, ws } = workbook({ ref, attrs });
        const parts = ws.parts.tables();
        expect(parts[0]?.ref).toBe(ref);
        expect(parts[0]?.tableColumns).toHaveLength(2);
        const error = expect.objectContaining({ code: 'INVALID_TABLE', path: '/xl/table.xml' });
        expect(() => ws.tables()).toThrowError(error);
        expect(() => ws.cell('C5').table()).toThrowError(error);
        expect(() => wb.table('Sales')).toThrowError(error);
        expect(ws.parts.tables()).toBe(parts);
    });
});

describe('表格关联的查询表和连接', () => {
    it('只读取表格自身关系，与工作表直接关系共用查询表缓存', () => {
        const sheetLinks = queryLink('direct');
        const { ws } = workbook({ sheetLinks, tableLinks: queryLink('local') });
        const table = ws.table('Sales');
        const part = table?.queryTable();
        expect(part?.name).toBe('Q');
        expect(table?.queryTable()).toBe(part);
        expect(ws.parts.queryTables()[0]).toBe(part);
        expect(ws.parts.queryTables()[1]).toBe(part);
        expect(workbook({ sheetLinks }).ws.table('Sales')?.queryTable()).toBeUndefined();
    });

    it('查询表解析失败后可重试，成功后两个入口均不再读取字节', () => {
        const { wb } = workbook({ tableLinks: queryLink('q') });
        const raw = wb.rawPackage.part('/xl/query.xml');
        if (!raw) throw new Error('缺少查询表');
        const reads = vi.spyOn(raw, 'bytes').mockReturnValueOnce(strToU8('<bad/>'));
        const table = wb.table('Sales');
        if (!table) throw new Error('缺少表格');
        expect(reads).not.toHaveBeenCalled();
        expect(() => table.queryTable()).toThrowError(
            expect.objectContaining({ code: 'INVALID_QUERY_TABLE' }),
        );
        const part = table.queryTable();
        expect(part?.name).toBe('Q');
        expect(table.worksheet.parts.queryTables()[0]).toBe(part);
        expect(table.queryTable()).toBe(part);
        expect(reads).toHaveBeenCalledTimes(2);
    });

    it.each([
        [queryLink('one') + queryLink('two'), query, '/xl/table.xml'],
        [queryLink('one') + queryLink('two', 'other.xml'), query, '/xl/table.xml'],
        [
            `<Relationship Id="q" Type="${rel}/queryTable" TargetMode="External" Target="https://example.org/query"/>`,
            query,
            '/xl/table.xml',
        ],
        [queryLink('q', 'missing.xml'), query, '/xl/missing.xml'],
        [queryLink('q'), '<bad/>', '/xl/query.xml'],
    ])('损坏的查询表关系或结构按需报错且失败不缓存 %s', (tableLinks, queryXml, path) => {
        const { ws } = workbook({ tableLinks, queryXml });
        const table = ws.tables()[0];
        const error = expect.objectContaining({ code: 'INVALID_QUERY_TABLE', path });
        expect(() => table?.queryTable()).toThrowError(error);
        expect(() => table?.queryTable()).toThrowError(error);
        expect(() => ws.parts.queryTables()).toThrowError(error);
    });

    it('按表格自身的连接 ID 匹配，允许零值，缺少连接或未命中返回 undefined', () => {
        const connections =
            '<connection id="7" refreshedVersion="1"/><connection id="0" refreshedVersion="1"/>';
        const { wb } = workbook({
            attrs: 'connectionId="0"',
            tableLinks: queryLink('q'),
            connections,
        });
        const table = wb.tables()[0];
        expect(table?.queryTable()?.connectionId).toBe(7);
        expect(table?.connection()?.id).toBe(0);
        expect(table?.connection()).toBe(wb.parts.connections()?.connections[1]);
        const attrs = 'connectionId="8"';
        expect(workbook({ attrs }).ws.tables()[0]?.connection()).toBeUndefined();
        expect(workbook({ attrs, connections }).ws.tables()[0]?.connection()).toBeUndefined();
    });

    it('未声明连接 ID 时跳过损坏的连接文件，声明后传播连接错误', () => {
        const connections = '<connection refreshedVersion="1"/>';
        expect(workbook({ connections }).ws.tables()[0]?.connection()).toBeUndefined();
        const { ws } = workbook({ attrs: 'connectionId="1"', connections });
        const table = ws.tables()[0];
        expect(() => table?.connection()).toThrowError(
            expect.objectContaining({ code: 'INVALID_CONNECTIONS' }),
        );
    });
});
