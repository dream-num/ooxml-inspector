import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    SPREADSHEET_STRICT_NS as ns,
    OFFICE_REL_STRICT_NS as rel,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const location = '<location ref="A1:C4" firstHeaderRow="0" firstDataRow="1" firstDataCol="1"/>';
const attrs = 'name="Sales_x0020_Report" cacheId="0" dataCaption=""';
const definition = (content = location, attributes = attrs) =>
    `<pivotTableDefinition xmlns="${ns}" ${attributes}>${content}</pivotTableDefinition>`;
const link = `<Relationship Id="report" Type="${rel}/pivotTable" Target="../custom/report.xml"/>`;

function worksheet(xml: string, links = link) {
    const rels = (items: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`,
        );
    const sheet = openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
          <Default Extension="xml" ContentType="application/xml"/>
          <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>`),
            '_rels/.rels': rels(
                `<Relationship Id="wb" Type="${rel}/officeDocument" Target="xl/workbook.xml"/>`,
            ),
            'xl/workbook.xml':
                strToU8(`<workbook xmlns="${ns}" xmlns:r="${rel}"><sheets><sheet sheetId="1" name="S" r:id="sheet"/></sheets>
          <pivotCaches><pivotCache cacheId="0" r:id="missing"/></pivotCaches></workbook>`),
            'xl/_rels/workbook.xml.rels': rels(
                `<Relationship Id="sheet" Type="${rel}/worksheet" Target="sheet.xml"/>`,
            ),
            'xl/sheet.xml': strToU8(`<worksheet xmlns="${ns}"><sheetData/></worksheet>`),
            'xl/_rels/sheet.xml.rels': rels(links),
            'custom/report.xml': strToU8(xml),
        }),
    ).worksheet('S');
    if (!sheet) throw new Error('missing worksheet');
    return sheet;
}

describe('工作表透视表定义', () => {
    it('沿 Strict 隐式关系读取，保留重复位置并按路径复用，不触发缓存定义解析', () => {
        const ws = worksheet(definition(), `${link}${link.replace('Id="report"', 'Id="again"')}`);
        const tables = ws.parts.pivotTables();
        expect(tables).toHaveLength(2);
        expect(tables[1]).toBe(tables[0]);
        expect(ws.parts.pivotTables()).toBe(tables);
        expect(tables[0]).toMatchObject({
            path: '/custom/report.xml',
            name: 'Sales Report',
            cacheId: 0,
            dataCaption: '',
            location: { ref: 'A1:C4', firstHeaderRow: 0 },
            extLst: [],
        });
    });
    it('后续透视表目标缺失时不缓存部分结果', () => {
        const ws = worksheet(
            definition(),
            `${link}${link.replace('Id="report"', 'Id="missing"').replace('report.xml', 'absent.xml')}`,
        );
        for (let i = 0; i < 2; i++) {
            expect(() => ws.parts.pivotTables()).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_PIVOT_TABLE',
                    path: '/custom/absent.xml',
                }),
            );
        }
    });
    it('不猜测未关联的文件，忽略其他类型的关系', () => {
        const ws = worksheet('<broken', link.replace('/pivotTable"', '/other"'));
        expect(ws.parts.pivotTables()).toEqual([]);
        expect(ws.parts.pivotTables()).toBe(ws.parts.pivotTables());
    });
    it('区分显式零与省略值，保留区域原文、扩展和未建模字段', () => {
        const area = location.replace('A1:C4', 'a1:c4').replace('/>', ' rowPageCount="0"/>');
        const xml = definition(
            `${area}<pivotFields count="1"><pivotField axis="axisRow"/></pivotFields>
            <extLst><ext uri="root"><x:value xmlns:x="urn:test"/></ext></extLst>`,
        );
        const [pt] = worksheet(xml).parts.pivotTables();
        expect(pt?.location).toMatchObject({
            ref: 'a1:c4',
            rowPageCount: 0,
            colPageCount: undefined,
        });
        expect(pt?.extLst).toMatchObject([{ type: 'unknown', uri: 'root' }]);
        expect(pt?.extLst[0]?.node.findFirst('value')?.namespace).toBe('urn:test');
        expect(pt?.xmlDocument().findFirst('pivotField')?.attr('axis')).toBe('axisRow');
        expect(pt?.xmlDocument()).toBe(pt?.xmlDocument());
    });
    it.each([
        [link.replace('report.xml', 'absent.xml'), '/custom/absent.xml'],
        [
            link.replace(
                'Target="../custom/report.xml"',
                'TargetMode="External" Target="https://example.org/report.xml"',
            ),
            '/xl/sheet.xml',
        ],
    ])('访问时拒绝缺失或外部目标 %#', (links, path) => {
        const ws = worksheet(definition(), links);
        expect(() => ws.parts.pivotTables()).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_TABLE', path }),
        );
    });
    it.each([
        '<bad/>',
        definition(''),
        definition(location.repeat(2)),
        definition(location, 'name="T" cacheId="0"'),
        definition(location, 'dataCaption="" cacheId="1"'),
        definition(location, 'name="T" dataCaption=""'),
        definition(location, attrs.replace('cacheId="0"', 'cacheId="-1"')),
        definition(location.replace('A1:C4', 'A0')),
        definition(location.replace('firstDataCol="1"', '')),
        definition(location.replace('firstHeaderRow="0"', '')),
        definition(location.replace('firstDataRow="1"', '')),
        definition(location.replace('ref="A1:C4"', '')),
        definition(location.replace('/>', ' colPageCount="4294967296"/>')),
        definition(location.replace('/>', '><bad/></location>')),
        definition(`<pivotFields/>${location}`),
        definition(`${location}<rowFields/><pivotFields/>`),
        definition(`${location}<bad/>`),
        definition(`${location}<extLst/><extLst/>`),
        definition(`${location}<extLst><bad/></extLst>`),
    ])('延迟报告透视表结构或属性错误，失败不缓存 %#', (xml) => {
        const ws = worksheet(xml);
        for (let i = 0; i < 2; i++) {
            expect(() => ws.parts.pivotTables()).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_PIVOT_TABLE',
                    path: '/custom/report.xml',
                }),
            );
        }
    });
});

describe('透视表高级筛选', () => {
    const parse = (body: string) =>
        worksheet(definition(location + body)).parts.pivotTables()[0]?.filters;
    const attrs = 'fld="1" type="valueGreaterThan" id="9"';
    const rule = (inner = '<autoFilter/>', fields = attrs) => `<filter ${fields}>${inner}</filter>`;
    it('区分省略容器、空容器、显式零和实际条目', () => {
        expect(parse('')).toBeUndefined();
        expect(parse('<filters/>')).toStrictEqual({ count: undefined, filters: [] });
        expect(parse('<filters count="0"/>')).toStrictEqual({ count: 0, filters: [] });
        const result =
            parse(`<filters count="7">${rule('<autoFilter/><extLst><ext uri="future"/></extLst>', `${attrs} evalOrder="-1" name="Sales_x0020_A" description="A_x000A_B" iMeasureFld="0"`)}
 <filter fld="0" type="unknown" id="0" mpFld="5" iMeasureHier="6" stringValue1="X_x0020_Y" stringValue2="" evalOrder="0"><autoFilter/></filter></filters>`);
        expect(result).toMatchObject({
            count: 7,
            filters: [
                {
                    fld: 1,
                    id: 9,
                    type: 'valueGreaterThan',
                    evalOrder: -1,
                    name: 'Sales A',
                    description: 'A\nB',
                    iMeasureFld: 0,
                    autoFilter: { ref: undefined, filterColumns: [] },
                    extLst: [{ type: 'unknown', uri: 'future' }],
                },
                {
                    fld: 0,
                    id: 0,
                    type: 'unknown',
                    mpFld: 5,
                    iMeasureHier: 6,
                    iMeasureFld: undefined,
                    stringValue1: 'X Y',
                    stringValue2: '',
                    evalOrder: 0,
                    extLst: [],
                },
            ],
        });
    });
    it('同名外来元素不参与计数或替代筛选，保留动态月份', () => {
        const result =
            parse(`<filters xmlns:f="urn:foreign"><f:filter/><filter fld="0" type="M3" id="1">
 <f:autoFilter/><autoFilter><filterColumn colId="0"><dynamicFilter type="M3"/></filterColumn></autoFilter></filter></filters>`);
        expect(result?.filters).toMatchObject([
            { type: 'M3', autoFilter: { filterColumns: [{ dynamicFilter: { type: 'M3' } }] } },
        ]);
    });
    it('沿用自动筛选区域的错误码与透视表路径', () => {
        expect(() => parse(`<filters>${rule('<autoFilter ref="A0"/>')}</filters>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_CELL_REF', path: '/custom/report.xml' }),
        );
    });
    it.each([
        '<filters count="-1"/>',
        '<filters/><filters/>',
        '<filters><other/></filters>',
        ...[
            '',
            '<autoFilter/><autoFilter/>',
            '<extLst/><autoFilter/>',
            '<autoFilter/><extLst/><extLst/>',
            '<autoFilter/><other/>',
            '<autoFilter xmlns="urn:other"/>',
            '<autoFilter><filterColumn colId="0"><top10/></filterColumn></autoFilter>',
        ].map((body) => `<filters>${rule(body)}</filters>`),
        ...[
            attrs.replace('fld', 'other'),
            attrs.replace('type', 'other'),
            attrs.replace('id', 'other'),
            attrs.replace('valueGreaterThan', 'invalid'),
            attrs.replace('1', '-1'),
            attrs.replace('9', '4294967296'),
            `${attrs} evalOrder="2147483648"`,
            `${attrs} iMeasureFld="-1"`,
        ].map((fields) => `<filters>${rule(undefined, fields)}</filters>`),
        `<filters>${rule()}${rule()}</filters>`,
        `<filters>${rule()}${rule(undefined, attrs.replace('9', '09'))}</filters>`,
    ])('拒绝非法结构或属性 %#', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_TABLE', path: '/custom/report.xml' }),
        );
    });
});

describe('x15 透视表整日筛选', () => {
    const uri = '{0605fd5f-26c8-4aeb-8148-2db25e43c511}';
    const x15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
    const ext = (body: string) => `<ext uri="${uri}">${body}</ext>`;
    const flag = (value: string) => ext(`<q:pivotFilter useWholeDay="${value}"/>`);
    function report(extensions: string, type = 'dateBetween') {
        return worksheet(
            definition(`${location}<filters><filter fld="0" id="1" type="${type}">
            <autoFilter/><extLst xmlns:q="${x15}">${extensions}</extLst></filter></filters>`),
        );
    }
    function entries(extensions: string, type?: string) {
        return report(extensions, type).parts.pivotTables()[0]?.filters?.filters[0]?.extLst;
    }

    it.each([
        ['0', false],
        ['false', false],
        ['1', true],
        [' true ', true],
    ] as const)('用命名空间和 URI 识别开关 %s', (raw, value) => {
        expect(entries(flag(raw))).toStrictEqual([
            { type: 'pivotFilter', uri, useWholeDay: value },
        ]);
    });
    it('保留相邻未知扩展和原始 URI，区分省略和显式关闭', () => {
        expect(entries('')).toEqual([]);
        const list = entries(
            `<ext uri="other"><q:pivotFilter useWholeDay="bad"/></ext>${flag('0')}<ext uri="future"/>`,
        );
        expect(list).toMatchObject([
            { type: 'unknown', uri: 'other' },
            { type: 'pivotFilter', uri, useWholeDay: false },
            { type: 'unknown', uri: 'future' },
        ]);
        const first = list?.[0];
        if (first?.type !== 'unknown') expect.unreachable();
        expect(first.node.child('pivotFilter', x15)?.attr('useWholeDay')).toBe('bad');
    });
    it.each(['M12', 'nextYear', 'Q4', 'today', 'percent', 'sum'])(
        '%s 在规范的整日类型清单内',
        (type) => {
            expect(entries(flag('1'), type)).toMatchObject([
                { type: 'pivotFilter', useWholeDay: true },
            ]);
        },
    );
    it.each(['count', 'yesterday', 'yearToDate', 'captionEqual', 'valueGreaterThan', 'unknown'])(
        '%s 只能显式关闭',
        (type) => {
            const sheet = report(flag('true'), type);
            expect(() => sheet.parts.pivotTables()).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_PIVOT_TABLE',
                    path: '/custom/report.xml',
                }),
            );
            expect(entries(flag('false'), type)).toMatchObject([
                { type: 'pivotFilter', useWholeDay: false },
            ]);
        },
    );
    it.each([
        ext(''),
        ext('<q:pivotFilter/>'),
        flag('2'),
        flag('True'),
        flag(''),
        ext('<pivotFilter useWholeDay="1"/>'),
        ext('<q:filter useWholeDay="1"/>'),
        ext('<q:pivotFilter q:useWholeDay="1"/>'),
        ext('<q:pivotFilter useWholeDay="1"><q:extra/></q:pivotFilter>'),
        ext('<q:pivotFilter useWholeDay="0"/><q:pivotFilter useWholeDay="1"/>'),
    ])('已知扩展拒绝非法载荷 %#', (item) => {
        const sheet = report(item);
        expect(() => sheet.parts.pivotTables()).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_TABLE', path: '/custom/report.xml' }),
        );
    });
});
