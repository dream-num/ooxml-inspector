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
        expect(pt?.extLst[0]?.node.findFirst('value')?.namespace).toBe('urn:test');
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
         <formats count="0"/><pivotTableStyleInfo showColStripes="0"/>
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
        expect(pt?.xmlDocument().findFirst('formats')?.attr('count')).toBe('0');
    });

    it('忽略外来元素，保留未经解引用的轴索引和字段成员', () => {
        const [pt] = worksheet(
            definition(`${location}
          <pivotFields xmlns:f="urn:foreign"><f:pivotField/><pivotField>
            <items><item x="4294967295"><f:extra/></item></items><autoSortScope/>
          </pivotField></pivotFields>
          <rowFields><field x="2147483647"/></rowFields>`),
        ).parts.pivotTables();
        expect(pt?.pivotFields?.fields).toMatchObject([{ items: { items: [{ x: 4294967295 }] } }]);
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
            '<pivotFields><pivotField><autoSortScope/><items><item/></items></pivotField></pivotFields>',
            '<pivotFields><pivotField><extLst/><autoSortScope/></pivotField></pivotFields>',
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
