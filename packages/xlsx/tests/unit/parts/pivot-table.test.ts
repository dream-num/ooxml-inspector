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
        const ext = pt?.extLst[0];
        if (ext?.type !== 'unknown') throw new Error('缺少未知扩展');
        expect(ext.node.findFirst('value')?.namespace).toBe('urn:test');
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
