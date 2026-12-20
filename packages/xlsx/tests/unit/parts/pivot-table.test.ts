import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import {
    SPREADSHEET_NS,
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
            pivotFields: undefined,
            dataFields: undefined,
            rowGrandTotals: undefined,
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
    it('区分显式零与省略值，保留区域原文、扩展和字段原文', () => {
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
        const ext = pt?.extLst[0];
        if (ext?.type !== 'unknown') throw new Error('缺少未知扩展');
        expect(ext.node.findFirst('value')?.namespace).toBe('urn:test');
        expect(pt?.xmlDocument().findFirst('pivotField')?.attr('axis')).toBe('axisRow');
        expect(pt?.xmlDocument()).toBe(pt?.xmlDocument());
    });
    it('保留显式默认值、计数差异、字段扩展和未建模的 XML 区块', () => {
        const xml = definition(
            `${location}
         <pivotFields count="2"><pivotField axis="axisRow" sortType="ascending" showAll="1">
            <items count="9"><item t="stdDevP" h="0" x="0"/></items>
            <extLst><ext uri="field"/></extLst>
         </pivotField></pivotFields>
         <rowFields><field x="0"/></rowFields>
         <rowItems><i i="0"><x v="0"/></i><i><x/></i><i/><i><x v="-1"/><x/></i></rowItems>
         <pageFields><pageField fld="0" hier="-1"><extLst><ext uri="page"/></extLst></pageField></pageFields>
         <dataFields><dataField fld="0" subtotal="sum" showDataAs="normal" baseField="-1" baseItem="1048832">
           <extLst><ext uri="data"/></extLst>
         </dataField></dataFields>
         <pivotHierarchies count="0"/><pivotTableStyleInfo showColStripes="0"/>
         <extLst><ext uri="root"/></extLst>`,
            `${attrs} dataOnRows="0" rowGrandTotals="1" indent="1"`,
        );
        const [pt] = worksheet(xml).parts.pivotTables();
        expect(pt).toMatchObject({
            dataOnRows: false,
            rowGrandTotals: true,
            indent: 1,
            pivotFields: {
                count: 2,
                fields: [
                    {
                        axis: 'axisRow',
                        sortType: 'ascending',
                        showAll: true,
                        items: { count: 9, items: [{ t: 'stdDevP', h: false, x: 0 }] },
                        extLst: [{ type: 'unknown', uri: 'field' }],
                    },
                ],
            },
            rowFields: { count: undefined, fields: [{ x: 0 }] },
            rowItems: {
                items: [
                    { i: 0, x: [{ v: 0 }] },
                    { i: undefined, x: [{ v: undefined }] },
                    { x: [] },
                    { x: [{ v: -1 }, { v: undefined }] },
                ],
            },
            pageFields: { fields: [{ fld: 0, hier: -1, extLst: [{ uri: 'page' }] }] },
            dataFields: {
                fields: [
                    {
                        fld: 0,
                        subtotal: 'sum',
                        showDataAs: 'normal',
                        baseField: -1,
                        baseItem: 1048832,
                        extLst: [{ uri: 'data' }],
                    },
                ],
            },
            pivotTableStyleInfo: { showColStripes: false },
            extLst: [{ uri: 'root' }],
        });
        expect(pt?.xmlDocument().findFirst('pivotHierarchies')?.attr('count')).toBe('0');
    });

    it('忽略外来元素，保留未经解引用的轴索引和字段成员', () => {
        const [pt] = worksheet(
            definition(`${location}
          <pivotFields xmlns:f="urn:foreign"><f:pivotField/><pivotField>
            <items><item x="4294967295"><f:extra/></item></items><autoSortScope><f:pivotArea/><pivotArea field="-2"/></autoSortScope>
          </pivotField></pivotFields>
          <rowFields><field x="2147483647"/></rowFields>`),
        ).parts.pivotTables();
        expect(pt?.pivotFields?.fields).toMatchObject([
            { items: { items: [{ x: 4294967295 }] }, autoSortScope: { pivotArea: { field: -2 } } },
        ]);
        expect(pt?.rowFields?.fields).toEqual([{ x: 2147483647 }]);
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
        definition(location, `${attrs} rowGrandTotals="yes"`),
        definition(location, `${attrs} updatedVersion="256"`),
        ...[
            '<pivotFields/>',
            '<pivotFields><pivotField axis="bad"/></pivotFields>',
            '<pivotFields><pivotField><items/></pivotField></pivotFields>',
            '<pivotFields><pivotField><items><item t="average"/></items></pivotField></pivotFields>',
            '<rowFields><field/></rowFields>',
            '<colFields><field x="2147483648"/></colFields>',
            '<rowItems><i r="-1"/></rowItems>',
            '<rowItems><i><x v="bad"/></i></rowItems>',
            '<rowItems><i><item/></i></rowItems>',
            '<colItems><i/></colItems><rowItems><i/></rowItems>',
            '<pageFields><pageField/></pageFields>',
            '<dataFields count="-1"><dataField fld="0"/></dataFields>',
            '<dataFields><dataField fld="-1"/></dataFields>',
            '<dataFields><dataField fld="1" subtotal="avg"/></dataFields>',
            '<dataFields><dataField fld="1" showDataAs="percentOfColumn"/></dataFields>',
            '<dataFields><dataField fld="1"><extLst/><extLst/></dataField></dataFields>',
            '<pivotTableStyleInfo showRowHeaders="2"/>',
            '<rowFields><field x="0"><bad/></field></rowFields>',
            '<rowItems><i><x><bad/></x></i></rowItems>',
            '<pivotFields><pivotField><items><item><bad/></item></items></pivotField></pivotFields>',
            '<pivotFields><pivotField><autoSortScope/></pivotField></pivotFields>',
            '<pivotFields><pivotField><autoSortScope><pivotArea/><pivotArea/></autoSortScope></pivotField></pivotFields>',
            '<pivotFields><pivotField><autoSortScope><pivotArea/><extLst/></autoSortScope></pivotField></pivotFields>',
            '<pivotFields><pivotField><autoSortScope><pivotArea field="-3"/></autoSortScope></pivotField></pivotFields>',
            '<pivotFields><pivotField><autoSortScope><pivotArea/></autoSortScope><autoSortScope><pivotArea/></autoSortScope></pivotField></pivotFields>',
            '<pivotFields><pivotField><autoSortScope><pivotArea xmlns="urn:foreign"/></autoSortScope></pivotField></pivotFields>',
            '<pivotFields><pivotField><autoSortScope><pivotArea/></autoSortScope><items><item/></items></pivotField></pivotFields>',
            '<pivotFields><pivotField><extLst/><autoSortScope><pivotArea/></autoSortScope></pivotField></pivotFields>',
            '<pivotFields><pivotField><items><item x="-1"/></items></pivotField></pivotFields>',
            '<pivotTableStyleInfo><bad/></pivotTableStyleInfo>',
            '<pageFields><pageField fld="1"><bad/></pageField></pageFields>',
            '<rowFields/>',
            '<colFields/>',
            '<rowItems/>',
            '<colItems/>',
            '<dataFields/>',
            '<pageFields/>',
        ].map((body) => definition(`${location}${body}`)),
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
    it.each([
        '<m:Choice Requires="v"><v:customFilters/></m:Choice>',
        '<m:Choice Requires="v"><filters><v:filter/></filters></m:Choice><m:Fallback><filters><filter val="Beta"><v:filter/></filter></filters></m:Fallback>',
    ])('长文本条件非法时报告透视表错误码和路径 %#', (branches) => {
        const body = `<autoFilter><filterColumn colId="0">
            <m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"
                xmlns:v="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">
                ${branches}
            </m:AlternateContent></filterColumn></autoFilter>`;
        expect(() => parse(`<filters>${rule(body)}</filters>`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_TABLE', path: '/custom/report.xml' }),
        );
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

describe('透视表定义扩展', () => {
    const x14 = '{962EF5D1-5CA2-4C93-8EF4-DBF5C05439D2}';
    const layout = '{747A6164-185A-40DC-8AA5-F01512510D54}';
    const ext = (uri: string, payload: string) => `<ext uri="${uri}">${payload}</ext>`;
    const load = (content: string) =>
        worksheet(
            definition(`${location}<extLst xmlns:a="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    xmlns:b="http://schemas.microsoft.com/office/spreadsheetml/2016/pivotdefaultlayout">${content}</extLst>`),
        );
    it('按 URI 分派，区分省略和显式关闭，解码替代文字并保留未知扩展', () => {
        const [pt] = load(
            ext(
                layout,
                '<b:pivotTableDefinition16 EnabledSubtotalsDefault="false" InsertBlankRowDefault="0"/>',
            ) +
                ext('other', '<a:pivotTableDefinition/>') +
                ext(
                    x14.toLowerCase(),
                    '<a:pivotTableDefinition hideValuesRow="0" altText="A_x0020_B" altTextSummary="_x005F_x0041_" fillDownLabelsDefault="true"/>',
                ),
        ).parts.pivotTables();
        expect(pt?.extLst).toMatchObject([
            {
                type: 'pivotTableDefinition16',
                uri: layout,
                EnabledSubtotalsDefault: false,
                InsertBlankRowDefault: false,
                SubtotalsOnTopDefault: undefined,
            },
            { type: 'unknown', uri: 'other' },
            {
                type: 'pivotTableDefinition',
                uri: x14.toLowerCase(),
                hideValuesRow: false,
                altText: 'A B',
                altTextSummary: '_x0041_',
                fillDownLabelsDefault: true,
                autoApply: undefined,
                allocationMethod: undefined,
            },
        ]);
    });
    it.each(['equalAllocation', 'equalIncrement', 'weightedAllocation', 'weightedIncrement'])(
        '保留 %s 及原有子树的 XML Tree 入口',
        (method) => {
            const [pt] = load(
                ext(
                    x14,
                    `<a:pivotTableDefinition enableEdit="1" autoApply="0" visualTotalsForSets="true" calculatedMembersInFilters="false" allocationMethod="${method}" ${method.startsWith('weighted') ? 'weightExpression="A_x0020_B"' : ''}><a:pivotEdits/><a:pivotChanges/><a:conditionalFormats/></a:pivotTableDefinition>`,
                ),
            ).parts.pivotTables();
            expect(pt?.extLst[0]).toMatchObject({
                type: 'pivotTableDefinition',
                enableEdit: true,
                autoApply: false,
                visualTotalsForSets: true,
                calculatedMembersInFilters: false,
                allocationMethod: method,
                weightExpression: method.startsWith('weighted') ? 'A B' : undefined,
            });
            expect(pt?.xmlDocument().findFirst('pivotChanges')).toBeDefined();
        },
    );
    it('按解码后的字符数检查替代文字和权重表达式长度', () => {
        const [pt] = load(
            ext(
                x14,
                `<a:pivotTableDefinition altText="${'_x0041_'.repeat(2000)}" altTextSummary="${'📊'.repeat(2000)}" allocationMethod="weightedAllocation" weightExpression="${'a'.repeat(65535)}"/>`,
            ),
        ).parts.pivotTables();
        expect(pt?.extLst[0]).toMatchObject({
            type: 'pivotTableDefinition',
            altText: 'A'.repeat(2000),
            altTextSummary: '📊'.repeat(2000),
        });
    });
    it.each([
        [x14, ''],
        [x14, '<pivotTableDefinition/>'],
        [x14, '<a:pivotTableDefinition/><a:pivotTableDefinition/>'],
        [x14, '<a:pivotTableDefinition hideValuesRow="on"/>'],
        [x14, '<a:pivotTableDefinition allocationMethod="invalid"/>'],
        [x14, '<a:pivotTableDefinition><a:pivotChanges/><a:pivotEdits/></a:pivotTableDefinition>'],
        [x14, '<a:pivotTableDefinition><a:pivotEdits/><a:pivotEdits/></a:pivotTableDefinition>'],
        [x14, '<a:pivotTableDefinition><pivotChanges/></a:pivotTableDefinition>'],
        [x14, '<a:pivotTableDefinition><a:other/></a:pivotTableDefinition>'],
        [layout, '<a:pivotTableDefinition16/>'],
        [layout, '<b:pivotTableDefinition16 EnabledSubtotalsDefault="yes"/>'],
        [layout, '<b:pivotTableDefinition16 InsertBlankRowDefault="01"/>'],
        [layout, '<b:pivotTableDefinition16 SubtotalsOnTopDefault="2"/>'],
        [layout, '<b:pivotTableDefinition16><b:item/></b:pivotTableDefinition16>'],
    ])('首次读取时拒绝非法扩展 %s %s', (uri, content) => {
        const sheet = load(ext(uri, content));
        expect(() => sheet.parts.pivotTables()).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_TABLE', path: '/custom/report.xml' }),
        );
    });
    it.each([
        ['altText', 2000],
        ['altTextSummary', 2000],
        ['weightExpression', 65535],
    ] as const)('拒绝超长的 %s', (name, max) => {
        const sheet = load(
            ext(
                x14,
                `<a:pivotTableDefinition allocationMethod="weightedAllocation" ${name}="${'x'.repeat(max + 1)}"/>`,
            ),
        );
        expect(() => sheet.parts.pivotTables()).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_TABLE' }),
        );
    });
});

describe('透视表格式与作用区域', () => {
    const parse = (body: string) => worksheet(definition(location + body)).parts.pivotTables()[0];
    const extension = '<extLst><ext uri="custom"><v:data xmlns:v="urn:custom"/></ext></extLst>';
    const formats = (area: string, attrs = '') =>
        `<formats count="7"><format ${attrs}>${area}</format></formats>`;
    const conditional = (attrs: string, body = '<pivotAreas/>') =>
        `<conditionalFormats><conditionalFormat ${attrs}>${body}</conditionalFormat></conditionalFormats>`;
    const chart = (attrs: string, body = '<pivotArea/>') =>
        `<chartFormats><chartFormat ${attrs}>${body}</chartFormat></chartFormats>`;

    it('Transitional 允许 topRight 并保留原文，Strict 只允许 topEnd', () => {
        const area = formats('<pivotArea type="topRight"/>');
        const ws = worksheet(definition(location + area).replace(ns, SPREADSHEET_NS));
        expect(ws.parts.pivotTables()[0]?.formats?.items[0]?.pivotArea.type).toBe('topRight');
        expect(() => parse(area)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_TABLE' }),
        );
        expect(
            parse(formats('<pivotArea type="topEnd"/>'))?.formats?.items[0]?.pivotArea.type,
        ).toBe('topEnd');
    });

    it('区分省略、空区域列表及显式属性，不解引用或校对声明计数', () => {
        expect(parse('')).toMatchObject({
            formats: undefined,
            conditionalFormats: undefined,
            chartFormats: undefined,
        });
        const table = parse(
            formats(
                `<pivotArea type="button" field="-2" axis="axisRow" fieldPosition="999" offset="a1:C3" grandCol="true">
            <references><reference field="4294967294" count="3" selected="false" sumSubtotal="1" stdDevPSubtotal="0">
            <x v="9"/><x v="2"/>${extension}</reference></references>${extension}</pivotArea>${extension}`,
                'action="blank" dxfId="4294967295"',
            ) +
                conditional(
                    'priority="0" scope="field" type="column"',
                    `<pivotAreas count="0"/>${extension}`,
                ) +
                chart('chart="3" format="5" series="0"'),
        );
        const rule = table?.formats?.items[0];
        expect(table?.formats?.count).toBe(7);
        expect(rule).toMatchObject({
            action: 'blank',
            dxfId: 4294967295,
            pivotArea: {
                field: -2,
                type: 'button',
                axis: 'axisRow',
                fieldPosition: 999,
                offset: 'a1:C3',
                grandCol: true,
                dataOnly: undefined,
                references: {
                    count: undefined,
                    items: [
                        {
                            field: 4294967294,
                            count: 3,
                            selected: false,
                            sumSubtotal: true,
                            stdDevPSubtotal: false,
                            x: [{ v: 9 }, { v: 2 }],
                        },
                    ],
                },
            },
        });
        const cf = table?.conditionalFormats?.items[0];
        expect(cf).toMatchObject({
            scope: 'field',
            type: 'column',
            priority: 0,
            pivotAreas: { count: 0, items: [] },
        });
        expect(table?.chartFormats?.items[0]).toMatchObject({
            chart: 3,
            format: 5,
            series: false,
            pivotArea: { references: undefined },
        });
        for (const owner of [rule, rule?.pivotArea, rule?.pivotArea.references?.items[0], cf]) {
            expect(owner?.extLst[0]?.node.child('data', 'urn:custom')).toBeDefined();
        }
    });

    it.each(['formatting', 'drill', 'formula'])('保留规范中的 action=%s', (action) => {
        const rule = parse(formats('<pivotArea/>', `action="${action}"`))?.formats?.items[0];
        expect(rule).toMatchObject({
            action,
            dxfId: undefined,
            pivotArea: { type: undefined, outline: undefined },
        });
    });

    it('条件格式按顺序保留多个区域和引用，不补齐默认值', () => {
        const table = parse(
            conditional(
                'priority="1"',
                '<pivotAreas><pivotArea/><pivotArea field="-1" cacheIndex="1" fieldPosition="255"><references><reference/></references></pivotArea></pivotAreas>',
            ),
        );
        const cf = table?.conditionalFormats?.items[0];
        expect(cf).toMatchObject({
            scope: undefined,
            type: undefined,
            pivotAreas: {
                count: undefined,
                items: [
                    { field: undefined },
                    {
                        field: -1,
                        references: { items: [{ field: undefined, count: undefined, x: [] }] },
                    },
                ],
            },
        });
    });

    it.each([
        '<formats/>',
        '<conditionalFormats/>',
        '<chartFormats/>',
        '<formats><chartFormat/></formats>',
        formats(''),
        formats('<pivotArea/><pivotArea/>'),
        formats('<extLst/><pivotArea/>'),
        formats('<pivotArea/>', 'action="invalid"'),
        formats('<pivotArea/>', 'dxfId="-1"'),
        formats('<pivotArea field="-3"/>'),
        formats('<pivotArea type="originX"/>'),
        formats('<pivotArea axis="row"/>'),
        formats('<pivotArea offset="C1:A1"/>'),
        formats('<pivotArea labelOnly="1" dataOnly="1"/>'),
        formats('<pivotArea labelOnly="1"/>'),
        formats('<pivotArea cacheIndex="true" fieldPosition="256"/>'),
        formats('<pivotArea outline="on"/>'),
        formats('<pivotArea><references/></pivotArea>'),
        formats('<pivotArea><extLst/><references><reference/></references></pivotArea>'),
        ...[
            '<reference field="-2"/>',
            '<reference count="-1"/>',
            '<reference avgSubtotal="yes"/>',
            '<reference><x/></reference>',
            '<reference><x v="-1"/></reference>',
            '<reference><x v="0"><bad/></x></reference>',
            '<reference><extLst/><x v="0"/></reference>',
            '<reference><extLst/><extLst/></reference>',
        ].map((xml) => formats(`<pivotArea><references>${xml}</references></pivotArea>`)),
        conditional(''),
        conditional('priority="1"', ''),
        conditional('priority="1" scope="none"'),
        conditional('priority="1" scope="data" type="column"'),
        conditional('priority="1" type="row"'),
        conditional('priority="1" type="other"'),
        conditional('priority="1"', '<pivotAreas/><pivotAreas/>'),
        chart('chart="1"'),
        chart('format="1"'),
        chart('chart="1" format="2"', ''),
        chart('chart="0" format="1" series="yes"'),
        chart('chart="0" format="1"', '<pivotArea/><extLst/>'),
    ])('按需拒绝非法格式声明 %#', (body) => {
        expect(() => parse(body)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_TABLE', path: '/custom/report.xml' }),
        );
    });
});
