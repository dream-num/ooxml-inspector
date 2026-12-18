import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';

import { OFFICE_REL_STRICT_NS, SPREADSHEET_STRICT_NS } from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

const rel = OFFICE_REL_STRICT_NS;
const ns = SPREADSHEET_STRICT_NS;
const source =
    '<cacheSource type="worksheet"><worksheetSource name="Sales_x0020_Data" rel:id="sheet"/></cacheSource>';
const fields = '<cacheFields count="1"><cacheField name="Region"/></cacheFields>';
const target = '<pivotCache cacheId="42" rel:id="def"/>';
const link = `<Relationship Id="def" Type="${rel}/pivotCacheDefinition" Target="../custom/cache.xml"/>`;

function workbook(xml: string, refs = target, links = link) {
    const relationships = (items: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`,
        );
    return openWorkbook(
        zipSync({
            '[Content_Types].xml':
                strToU8(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
           <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
           <Default Extension="xml" ContentType="application/xml"/></Types>`),
            '_rels/.rels': relationships(
                `<Relationship Id="book" Type="${rel}/officeDocument" Target="xl/book.xml"/>`,
            ),
            'xl/book.xml': strToU8(
                `<workbook xmlns="${ns}" xmlns:rel="${rel}">${refs ? `<pivotCaches>${refs}</pivotCaches>` : ''}</workbook>`,
            ),
            'xl/_rels/book.xml.rels': relationships(links),
            'custom/cache.xml': strToU8(xml),
            'custom/other.xml': strToU8(definition(fields)),
            'custom/records.xml': strToU8('<malformed'),
            'custom/_rels/cache.xml.rels': relationships(
                `<Relationship Id="records" Type="${rel}/pivotCacheRecords" Target="records.xml"/>`,
            ),
        }),
    );
}

function definition(body = `${source}${fields}`, attrs = '') {
    return `<pivotCacheDefinition xmlns="${ns}" xmlns:rel="${rel}" ${attrs}>${body}</pivotCacheDefinition>`;
}

describe('按工作簿引用读取透视缓存定义', () => {
    it('支持非默认路径和 Strict，按路径复用，不读取记录', () => {
        const xml = definition(
            undefined,
            'rel:id="records" refreshedDateIso="2026-01-01T00:00:00Z" enableRefresh="0"',
        );
        const refs = `${target}<pivotCache cacheId="3" rel:id="another"/>`;
        const links = `${link}${link.replace('Id="def"', 'Id="another"')}`;
        const { parts } = workbook(xml, refs, links);
        const single = parts.pivotCacheDefinition(3);
        const result = parts.pivotCacheDefinitions();
        expect(single).toBe(result[1]);
        expect(parts.pivotCacheDefinition(42)).toBe(single);
        expect(result).toHaveLength(2);
        expect(result[0]).toBe(result[1]);
        expect(result[0]).toMatchObject({
            path: '/custom/cache.xml',
            rId: 'records',
            enableRefresh: false,
            refreshedDate: undefined,
            refreshedDateIso: '2026-01-01T00:00:00Z',
            cacheSource: {
                type: 'worksheet',
                worksheetSource: { name: 'Sales Data', ref: undefined, rId: 'sheet' },
            },
            cacheFields: { count: 1, fields: [{ name: 'Region', sharedItems: undefined }] },
        });
    });
    it('单取只解析命中的定义，批取失败后仍可单取有效定义', () => {
        const refs = `${target}<pivotCache cacheId="0" rel:id="broken"/>`;
        const links = `${link}${link.replace('Id="def"', 'Id="broken"').replace('cache.xml', 'other.xml')}`;
        const { parts } = workbook(definition(), refs, links);
        expect(parts.pivotCacheDefinition(1)).toBeUndefined();
        const first = parts.pivotCacheDefinition(42);
        expect(first?.path).toBe('/custom/cache.xml');
        const error = expect.objectContaining({
            code: 'INVALID_PIVOT_CACHE_DEFINITION',
            path: '/custom/other.xml',
        });
        expect(() => parts.pivotCacheDefinitions()).toThrowError(error);
        expect(() => parts.pivotCacheDefinition(0)).toThrowError(error);
        expect(parts.pivotCacheDefinition(42)).toBe(first);
    });
    it.each(['$A$1:$C$5', '$A1:C$5', 'a1:c5'])('保留工作表来源的引用原文 %s', (ref) => {
        const xml = definition(
            `<cacheSource type="worksheet"><worksheetSource sheet="Sales" ref="${ref}"/></cacheSource>${fields}`,
        );
        const [cache] = workbook(xml).parts.pivotCacheDefinitions();
        expect(cache?.cacheSource.worksheetSource?.ref).toBe(ref);
    });
    it('声明指向不存在的 Part 时保留解析后的目标路径', () => {
        const { parts } = workbook(definition(), target, link.replace('cache.xml', 'absent.xml'));
        expect(() => parts.pivotCacheDefinitions()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/absent.xml',
            }),
        );
    });
    it('没有声明时不按文件名或关系猜测缓存', () => {
        const { parts } = workbook('<broken', '');
        expect(parts.pivotCacheDefinition(42)).toBeUndefined();
        expect(parts.pivotCacheDefinitions()).toEqual([]);
        expect(parts.pivotCacheDefinitions()).toBe(parts.pivotCacheDefinitions());
    });
    it('来源和定义各自保留未知扩展，未建模的区块可从 XML Tree 读取', () => {
        const xml =
            definition(`<cacheSource type="external"><extLst><ext uri="source"/></extLst></cacheSource>
            <cacheFields/><cacheHierarchies count="0"/><dimensions count="0"/>
            <extLst><ext uri="root"/></extLst>`);
        const def = workbook(xml).parts.pivotCacheDefinition(42);
        expect(def?.cacheSource.extLst).toMatchObject([{ type: 'unknown', uri: 'source' }]);
        expect(def?.cacheFields).toEqual({ count: undefined, fields: [] });
        expect(def?.extLst).toMatchObject([{ type: 'unknown', uri: 'root' }]);
        expect(def?.xmlDocument().findFirst('dimensions')).toBeDefined();
    });
    it('tpls 内只解析 SpreadsheetML 的 tpl，忽略外部命名空间的同名项', () => {
        const xml = definition(`${source}<cacheFields><cacheField name="F">
            <sharedItems><s v="a"><tpls xmlns:other="urn:other">
                <other:tpl item="9"/><tpl item="1"/>
            </tpls></s></sharedItems>
        </cacheField></cacheFields>`);
        const def = workbook(xml).parts.pivotCacheDefinition(42);
        expect(def?.cacheFields.fields[0]?.sharedItems?.items).toMatchObject([
            { type: 's', tpls: [{ tpl: [{ item: 1 }] }] },
        ]);
    });
    it('区分声明计数和数组长度，保留映射、元组、格式与空字符串', () => {
        const { parts } = workbook(
            definition(`<cacheSource type="external" connectionId="0"/>
           <cacheFields count="2"><cacheField name="F" serverField="1" hierarchy="-1" caption="A_x0020_B">
              <sharedItems count="3"><s v="" b="1" bc="FF335577" c="x" cp="1">
                <tpls c="1"><tpl fld="0" item="3"/></tpls><x v="-1"/>
              </s><b v="0"/></sharedItems>
              <mpMap/><mpMap v="0"/><extLst><ext uri="extra"/></extLst>
           </cacheField></cacheFields>`),
        );
        const [def] = parts.pivotCacheDefinitions();
        expect(def?.cacheSource).toMatchObject({
            type: 'external',
            connectionId: 0,
            worksheetSource: undefined,
        });
        expect(def?.cacheFields).toMatchObject({
            count: 2,
            fields: [
                {
                    hierarchy: -1,
                    serverField: true,
                    caption: 'A B',
                    mpMap: [{ v: undefined }, { v: 0 }],
                    extLst: [{ type: 'unknown', uri: 'extra' }],
                    sharedItems: {
                        count: 3,
                        items: [
                            {
                                type: 's',
                                v: '',
                                b: true,
                                bc: 'FF335577',
                                c: 'x',
                                cp: 1,
                                tpls: [{ c: 1, tpl: [{ fld: 0, item: 3 }] }],
                                x: [{ v: -1 }],
                            },
                            { type: 'b', v: false },
                        ],
                    },
                },
            ],
        });
    });
    it.each([
        '',
        link.replace('pivotCacheDefinition', 'pivotCacheRecords'),
        link.replace(
            'Target="../custom/cache.xml"',
            'Target="https://example.org/cache.xml" TargetMode="External"',
        ),
    ])('访问时才拒绝错误的定义关系 %#', (links) => {
        const { parts } = workbook(definition(), target, links);
        expect(parts.workbook.pivotCaches).toHaveLength(1);
        expect(() => parts.pivotCacheDefinitions()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/xl/book.xml',
            }),
        );
    });
    it.each([
        '<wrong/>',
        definition(`${source}<cacheFields count="-1"/>`),
        definition(
            `${source}<cacheFields><cacheField name="x"><sharedItems/><sharedItems/></cacheField></cacheFields>`,
        ),
        definition(
            `${source}<cacheFields><cacheField name="x"><mpMap/><sharedItems/></cacheField></cacheFields>`,
        ),
        definition(
            `${source}<cacheFields><cacheField name="x"><sharedItems maxValue="bad"/></cacheField></cacheFields>`,
        ),
        definition(
            `<cacheSource type="worksheet"><worksheetSource ref="A$$1"/></cacheSource>${fields}`,
        ),
        definition(
            `<cacheSource type="worksheet"><worksheetSource><name/></worksheetSource></cacheSource>${fields}`,
        ),
        definition(
            `${source}<cacheFields><cacheField name="x"><mpMap><x/></mpMap></cacheField></cacheFields>`,
        ),
        definition(''),
        definition(source),
        definition(fields),
        definition(`${fields}${source}`),
        definition(`${source}${source}${fields}`),
        definition(`${source}${fields}${fields}`),
        definition(`${source}${fields}<kpis/><cacheHierarchies/>`),
        definition(`${source}${fields}<maps/><maps/>`),
        definition(`${source}${fields}<extLst/><dimensions/>`),
        definition(`${source}${fields}<cacheField/>`),
        definition(undefined, 'createdVersion="256"'),
        definition(undefined, 'refreshedDate="45500"'),
        definition(undefined, 'refreshedDateIso="not-a-date"'),
        definition(undefined, 'saveData="yes"'),
        definition(undefined, 'recordCount="-1"'),
        definition(undefined, 'rel:id=""'),
        definition(`<cacheSource type="other"/>${fields}`),
        definition(
            `<cacheSource type="worksheet"><worksheetSource ref="A0"/></cacheSource>${fields}`,
        ),
        definition(
            `<cacheSource type="worksheet"><worksheetSource/><worksheetSource/></cacheSource>${fields}`,
        ),
        definition(`${source}<cacheFields><cacheField/></cacheFields>`),
        ...[
            '<s v=""><x><x/></x></s>',
            '<s v=""><tpls><tpl item="1"><x/></tpl></tpls></s>',
            '<s/>',
            '<n v="NaN"/>',
            '<b v="2"/>',
            '<d v="2025-13-01T00:00:00"/>',
            '<x v="1"/>',
            '<e/>',
            '<m v="0"/>',
            '<e v="#N/A"><tpls><tpl item="0"/></tpls><tpls><tpl item="1"/></tpls></e>',
            '<s v="a"><tpls/></s>',
            '<s v="a"><tpls><other:tpl xmlns:other="urn:other" item="1"/></tpls></s>',
            '<s v="a"><tpls><tpl item="1"/><x/></tpls></s>',
            '<n v="0"><tpls><tpl/></tpls></n>',
        ].map((item) =>
            definition(
                `${source}<cacheFields><cacheField name="x"><sharedItems>${item}</sharedItems></cacheField></cacheFields>`,
            ),
        ),
    ])('定义结构和属性错误在按需加载时报告目标路径，失败后重试 %#', (xml) => {
        const { parts } = workbook(xml);
        for (let i = 0; i < 2; i++) {
            expect(() => parts.pivotCacheDefinitions()).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_PIVOT_CACHE_DEFINITION',
                    path: '/custom/cache.xml',
                }),
            );
        }
    });
});

it('透视缓存扩展保留显式布尔值，拒绝非法属性', () => {
    const parse = (attrs: string) =>
        workbook(
            definition(
                `${source}${fields}<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}"><pivotCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ${attrs}/></ext></extLst>`,
            ),
        ).parts.pivotCacheDefinitions()[0]?.extLst[0];
    expect(parse('slicerData="0" supportAddCalcMems="true"')).toMatchObject({
        slicerData: false,
        supportAddCalcMems: true,
        pivotCacheId: undefined,
    });
    for (const attrs of ['pivotCacheId="-1"', 'slicerData="2"'])
        expect(() => parse(attrs)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION' }),
        );
});

it('透视缓存扩展保留零 ID 和可选标记，区分缺失与显式 false', () => {
    const xml = definition(
        `${source}${fields}<extLst><ext uri="{725AE2AE-9491-48BE-B2B4-4EB974FC3084}"><pivotCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" pivotCacheId="0" supportSubqueryCalcMem="1" supportSubqueryNonVisual="false"/></ext></extLst>`,
    );
    expect(workbook(xml).parts.pivotCacheDefinition(42)?.extLst[0]).toStrictEqual({
        type: 'pivotCacheDefinition',
        uri: '{725AE2AE-9491-48BE-B2B4-4EB974FC3084}',
        pivotCacheId: 0,
        supportSubqueryNonVisual: false,
        supportSubqueryCalcMem: true,
        slicerData: undefined,
        supportAddCalcMems: undefined,
    });
});

it.each([
    '',
    '<pivotCacheDefinition/>',
    '<x:pivotCacheDefinition><x:bad/></x:pivotCacheDefinition>',
    '<x:pivotCacheDefinition/><x:pivotCacheDefinition/>',
])('透视缓存扩展只接受单个 x14 声明 %s', (payload) => {
    const wb = workbook(
        definition(
            `${source}${fields}<extLst><ext uri="{725AE2AE-9491-48BE-B2B4-4EB974FC3084}" xmlns:x="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">${payload}</ext></extLst>`,
        ),
    );
    expect(() => wb.parts.pivotCacheDefinition(42)).toThrowError(
        expect.objectContaining({
            code: 'INVALID_PIVOT_CACHE_DEFINITION',
            path: '/custom/cache.xml',
        }),
    );
});

describe('透视缓存计算项', () => {
    const extension = '<extLst><ext uri="u"><v:detail xmlns:v="urn:test"/></ext></extLst>';
    const item = (body: string, attrs = '') => `<calculatedItem ${attrs}>${body}</calculatedItem>`;
    const list = (body: string, attrs = '') =>
        `<calculatedItems ${attrs}>${body}</calculatedItems>`;
    const area = (body: string) => `<pivotArea>${body}</pivotArea>`;
    const refs = (body: string) => area(`<references>${body}</references>`);
    const read = (body: string) => workbook(definition(source + fields + body)).parts;

    it('保留公式、声明计数和各级扩展，字段和项索引独立且不解引用', () => {
        const target = area(
            `<references><reference field="8"><x v="25"/>${extension}</reference></references>${extension}`,
        );
        const body =
            item(target + extension, 'field=" +000 " formula=" A_x0020_B&amp;C "') +
            item('<pivotArea/>', 'field="4294967295" formula=""');
        const parts = read(list(body, 'count="42"'));
        const single = parts.pivotCacheDefinition(42);
        expect(parts.pivotCacheDefinitions()[0]).toBe(single);
        expect(single?.calculatedItems).toMatchObject({
            count: 42,
            items: [
                {
                    field: 0,
                    formula: ' A B&C ',
                    pivotArea: { references: { items: [{ field: 8, x: [{ v: 25 }] }] } },
                },
                { field: 4294967295, formula: '', pivotArea: { field: undefined }, extLst: [] },
            ],
        });
        const first = single?.calculatedItems?.items[0];
        for (const node of [first, first?.pivotArea, first?.pivotArea.references?.items[0]]) {
            expect(node?.extLst[0]?.uri).toBe('u');
            expect(node?.extLst[0]?.node.child('detail')?.namespace).toBe('urn:test');
        }
    });

    it('允许省略列表或属性，忽略外部命名空间同名元素', () => {
        const body =
            '<v:calculatedItem/><calculatedItem><v:pivotArea/><pivotArea/><v:extLst/></calculatedItem>';
        const definition = read(list(body, 'xmlns:v="urn:test"')).pivotCacheDefinition(42);
        expect(definition?.calculatedItems).toMatchObject({
            count: undefined,
            items: [
                {
                    field: undefined,
                    formula: undefined,
                    pivotArea: { references: undefined },
                    extLst: [],
                },
            ],
        });
        expect(read('').pivotCacheDefinition(42)?.calculatedItems).toBeUndefined();
    });

    const simple = list(item('<pivotArea/>'));
    it.each([
        list(''),
        list('<other/>'),
        list(item('<pivotArea/>'), 'count="-1"'),
        list(item('<pivotArea/>'), 'count="&#160;1"'),
        simple + simple,
        `${simple}<tupleCache/>`,
        `<calculatedMembers/>${simple}`,
        ...['field="-1"', 'field="4294967296"', 'field="&#160;1"'].map((a) =>
            list(item('<pivotArea/>', a)),
        ),
        ...[
            '',
            '<other/>',
            '<pivotArea/><pivotArea/>',
            '<extLst/><pivotArea/>',
            '<pivotArea/><extLst/><extLst/>',
            '<pivotArea/><extLst><bad/></extLst>',
            '<pivotArea field="-3"/>',
            '<pivotArea type="topRight"/>',
            '<pivotArea labelOnly="true"/>',
            '<pivotArea cacheIndex="1" fieldPosition="256"/>',
            '<pivotArea field="abc"/>',
            area('<references/>'),
            area('<references count="-1"><reference/></references>'),
            area('<extLst><bad/></extLst>'),
            refs('<reference selected="oops"/>'),
            refs('<reference><x/></reference>'),
            refs('<reference><x v="-1"/></reference>'),
            refs('<reference><x v="1"><bad/></x></reference>'),
            refs('<reference><extLst><bad/></extLst></reference>'),
        ].map((b) => list(item(b))),
    ])('错误定位到缓存定义并按需抛出 %#', (body) => {
        const parts = read(body);
        expect(parts.workbook.pivotCaches).toHaveLength(1);
        expect(() => parts.pivotCacheDefinition(42)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/cache.xml',
            }),
        );
    });
});
