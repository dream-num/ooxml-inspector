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

function workbook(xml: string, refs = target, links = link, other = definition(fields)) {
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
            'custom/other.xml': strToU8(other),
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
    it('来源和定义分别保留未知扩展，空容器与省略分开', () => {
        const xml =
            definition(`<cacheSource type="external"><extLst><ext uri="source"/></extLst></cacheSource>
            <cacheFields/><cacheHierarchies count="0"/><dimensions count="0"/>
            <extLst><ext uri="root"/></extLst>`);
        const def = workbook(xml).parts.pivotCacheDefinition(42);
        expect(def?.cacheSource.extLst).toMatchObject([{ type: 'unknown', uri: 'source' }]);
        expect(def?.cacheFields).toEqual({ count: undefined, fields: [] });
        expect(def?.extLst).toMatchObject([{ type: 'unknown', uri: 'root' }]);
        expect(def?.cacheHierarchies).toEqual({ count: 0, items: [] });
        expect(def?.dimensions).toEqual({ count: 0, items: [] });
        expect(def?.measureGroups).toBeUndefined();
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

describe('透视缓存字段分组', () => {
    const parts = (body: string) =>
        workbook(
            definition(
                `${source}<cacheFields><cacheField name="F">${body}</cacheField></cacheFields>`,
            ),
        ).parts;
    const field = (body: string) => parts(body).pivotCacheDefinition(42)?.cacheFields.fields[0];
    const group = (body: string) => field(`<fieldGroup>${body}</fieldGroup>`)?.fieldGroup;
    it('区分省略、空分组与只有引用的声明，不解引用字段或重算计数', () => {
        expect(field('')?.fieldGroup).toBeUndefined();
        expect(group('')).toStrictEqual({
            par: undefined,
            base: undefined,
            rangePr: undefined,
            discretePr: undefined,
            groupItems: undefined,
        });
        expect(
            field('<sharedItems/><fieldGroup par="4294967295" base="0"/><mpMap v="-1"/><extLst/>'),
        ).toMatchObject({
            fieldGroup: { par: 4294967295, base: 0 },
            mpMap: [{ v: -1 }],
        });
        expect(
            group(
                '<discretePr count="0"><x v="5"/><x v="0"/></discretePr><groupItems><s v="G"/></groupItems>',
            )?.discretePr,
        ).toEqual({
            count: 0,
            x: [{ v: 5 }, { v: 0 }],
        });
    });
    it('保留显式默认值和小数，忽略外来命名空间中的同名项', () => {
        const data =
            group(`<rangePr groupBy="range" autoStart="1" autoEnd="true" groupInterval="1" startNum="-2.5" endNum="1E1"/>
            <groupItems count="1" xmlns:f="urn:other"><f:s v="other"/><s v="A_x0020_B"/><b v="0"/><m/>
            <n v="2.5"/><e v="#DIV/0!"/><d v="2024-01-01T00:00:00"/></groupItems>`);
        expect(data?.rangePr).toMatchObject({
            groupBy: 'range',
            autoStart: true,
            autoEnd: true,
            groupInterval: 1,
            startNum: -2.5,
            endNum: 10,
        });
        expect(data?.groupItems).toMatchObject({
            count: 1,
            items: [
                { type: 's', v: 'A B' },
                { type: 'b', v: false },
                { type: 'm' },
                { type: 'n', v: 2.5 },
                { type: 'e', v: '#DIV/0!' },
                { type: 'd', v: '2024-01-01T00:00:00' },
            ],
        });
    });
    it.each([
        'groupInterval="0.5"',
        'groupBy="days" endDate="2024-01-01T00:00:00" groupInterval="32767"',
        'startDate="2024-01-01T00:00:00.0001" endDate="2024-01-01T00:00:00.0002"',
        'startDate="2024-01-01T02:00:00+03:00" endDate="2024-01-01T00:00:00Z"',
        'startDate="2024-01-01T00:00:00" endDate="2024-01-01T00:00:00Z"',
    ])('保留范围声明 %s', (attrs) => {
        expect(group(`<rangePr ${attrs}/><groupItems><m/></groupItems>`)?.rangePr).toBeDefined();
    });
    it.each([
        ['days', 32768],
        ['months', 32768],
        ['months', 32769],
    ] as const)('保留 %s 分组步长 %i', (unit, interval) => {
        const range = `<rangePr groupBy="${unit}" startDate="2024-01-01T00:00:00" groupInterval="${interval}"/>`;
        expect(group(`${range}<groupItems><m/></groupItems>`)?.rangePr?.groupInterval).toBe(
            interval,
        );
    });
    it.each(['seconds', 'minutes', 'hours', 'days', 'months', 'quarters', 'years'])(
        '读取 %s 分组',
        (unit) => {
            expect(
                group(
                    `<rangePr groupBy="${unit}" startDate="2024-01-01T00:00:00"/><groupItems><m/></groupItems>`,
                )?.rangePr,
            ).toMatchObject({ groupBy: unit, groupInterval: undefined });
        },
    );
    it.each([
        '<fieldGroup par="1"><rangePr/><groupItems><m/></groupItems></fieldGroup>',
        '<fieldGroup par="1"><rangePr groupBy="range"/><groupItems><m/></groupItems></fieldGroup>',
        '<fieldGroup/><fieldGroup/>',
        '<fieldGroup/><sharedItems/>',
        '<mpMap/><fieldGroup/>',
        '<fieldGroup par="-1"/>',
        '<fieldGroup base="4294967296"/>',
        ...[
            '<rangePr/>',
            '<discretePr><x v="1"/></discretePr>',
            '<rangePr/><discretePr><x v="0"/></discretePr><groupItems><m/></groupItems>',
            '<groupItems><m/></groupItems><rangePr/>',
            ...[
                'startDate="2024-01-02T00:00:00" endDate="2024-01-01T00:00:00"',
                'startDate="2024-01-01T00:00:00.5Z" endDate="2024-01-01T02:00:00.50+02:00"',
                'startDate="2024-01-01T24:00:00" endDate="2024-01-02T00:00:00"',
                'groupBy="days"',
                'groupInterval="0"',
                'groupInterval="-1"',
                'groupBy="days" startDate="2024-01-01T00:00:00" groupInterval="1.5"',
                'startNum="2" endNum="1"',
                'startNum="0" endNum="0"',
                'startNum="1" endDate="2024-01-01T00:00:00"',
            ].map((a) => `<rangePr ${a}/><groupItems><m/></groupItems>`),
            '<bad/>',
            ...[
                '<rangePr/><rangePr/>',
                '<rangePr><x/></rangePr>',
                '<rangePr groupBy="month"/>',
                '<rangePr autoEnd="on"/>',
                '<rangePr groupInterval="abc"/>',
                '<rangePr startDate="2023-13-01T00:00:00"/>',
                '<rangePr endDate="2025"/>',
                '<discretePr/>',
                '<discretePr><x/></discretePr>',
                '<discretePr><x v="-1"/></discretePr>',
                '<discretePr><x v="0"><s/></x></discretePr>',
                '<discretePr><n v="0"/></discretePr>',
                '<discretePr><x v="0"/></discretePr><rangePr/>',
            ].map((child) => `${child}<groupItems><m/></groupItems>`),
            '<groupItems/>',
            '<groupItems count="-1"><m/></groupItems>',
            '<groupItems><x v="1"/></groupItems>',
            '<groupItems><n/></groupItems>',
            '<groupItems><s v="A"/></groupItems><groupItems><m/></groupItems>',
            '<groupItems><m/></groupItems><discretePr><x v="0"/></discretePr>',
        ].map((x) => `<fieldGroup>${x}</fieldGroup>`),
    ])('按需读取时拒绝非法分组 %#', (body) => {
        const model = parts(body);
        expect(() => model.pivotCacheDefinition(42)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/cache.xml',
            }),
        );
    });
});

describe('透视缓存的合并计算来源', () => {
    function part(body: string, attrs = '') {
        return workbook(
            definition(
                `<cacheSource type="consolidation"><consolidation ${attrs}>${body}</consolidation></cacheSource>${fields}`,
            ),
        ).parts;
    }
    const ranges = '<rangeSets><rangeSet ref="G1:I3" sheet="Sheet1"/></rangeSets>';
    const pages = '<pages><page/></pages>';

    it('保留原始区域、命名区域、重复位置和未解析的关系与页项索引', () => {
        const xml = `<rangeSets xmlns:x="urn:other" count="20">
            <rangeSet sheet="Sheet_x0020_A" ref="$g$1:$I3" rel:id="elsewhere" i1="+0" i4="4294967295"/>
            <x:rangeSet/><rangeSet name="First_x0020_Sales"/><rangeSet name="First_x0020_Sales"/>
        </rangeSets>`;
        const p = part(xml, 'autoPage="true"');
        const def = p.pivotCacheDefinition(42);
        expect(def).toBe(p.pivotCacheDefinitions()[0]);
        expect(def?.cacheSource).toMatchObject({
            type: 'consolidation',
            worksheetSource: undefined,
            consolidation: {
                autoPage: true,
                pages: undefined,
                rangeSets: {
                    count: 20,
                    ranges: [
                        {
                            ref: '$g$1:$I3',
                            sheet: 'Sheet A',
                            rId: 'elsewhere',
                            i1: 0,
                            i2: undefined,
                            i4: 4294967295,
                        },
                        { ref: undefined, name: 'First Sales', rId: undefined },
                        { name: 'First Sales' },
                    ],
                },
            },
        });
    });

    it('支持四个页字段、空页与空名称，不按声明计数截断', () => {
        const xml = `<pages count="0" xmlns:x="urn:other">
            <x:page/><page count="2"><x:pageItem/></page>
            <page><pageItem name=""/><pageItem name="Q_x0031_"/></page>
            <page/><page/>
        </pages><rangeSets><rangeSet i1="0" i2="1" i3="2" i4="3"/></rangeSets>`;
        expect(part(xml).pivotCacheDefinition(42)?.cacheSource.consolidation).toMatchObject({
            autoPage: undefined,
            pages: {
                count: 0,
                fields: [
                    { count: 2, items: [] },
                    { count: undefined, items: [{ name: '' }, { name: 'Q1' }] },
                    { items: [] },
                    { items: [] },
                ],
            },
            rangeSets: { count: undefined, ranges: [{ i1: 0, i2: 1, i3: 2, i4: 3 }] },
        });
    });

    it('合并计算来源要求对应子元素，不改变普通工作表来源的省略规则', () => {
        const missing = workbook(definition(`<cacheSource type="consolidation"/>${fields}`));
        expect(() => missing.parts.pivotCacheDefinition(42)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION' }),
        );
        expect(
            workbook(
                definition(`<cacheSource type="worksheet"/>${fields}`),
            ).parts.pivotCacheDefinition(42)?.cacheSource.consolidation,
        ).toBeUndefined();
    });

    it.each([
        ...['worksheet', 'external', 'scenario'].map(
            (type) =>
                `<cacheSource type="${type}"><consolidation>${ranges}</consolidation></cacheSource>`,
        ),
        '<cacheSource type="consolidation"><worksheetSource/></cacheSource>',
        `<cacheSource type="consolidation"><consolidation>${ranges}</consolidation><extLst/></cacheSource>`,
    ])('拒绝与来源类型冲突的子元素或多个来源区块 %#', (sourceXml) => {
        const wb = workbook(definition(sourceXml + fields));
        expect(() => wb.parts.pivotCacheDefinition(42)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION' }),
        );
    });

    it.each([
        ['', ''],
        [ranges, 'autoPage="yes"'],
        [ranges, 'autoPage="&#160;1"'],
        ...[
            pages,
            ranges + pages,
            ranges + ranges,
            pages + pages + ranges,
            `<unexpected/>${ranges}`,
            '<rangeSets/>',
            '<rangeSets count="-1"><rangeSet/></rangeSets>',
            '<rangeSets><x/></rangeSets>',
            ...[
                '<pages/>',
                '<pages count="-1"><page/></pages>',
                '<pages><page/><page/><page/><page/><page/></pages>',
                '<pages><other/></pages>',
                '<pages><page count="1.1"/></pages>',
                '<pages><page><pageItem/></page></pages>',
                '<pages><page><other/></page></pages>',
                '<pages><page><pageItem name="A"><other/></pageItem></page></pages>',
            ].map((p) => p + ranges),
            '<rangeSets><rangeSet><x/></rangeSet></rangeSets>',
            ...[
                'ref="A0"',
                'ref="B4:A1"',
                'ref="G1:I3" name="Sales"',
                'rel:id="  "',
                'i1="-1"',
                'i2="1.2"',
                'i3="&#160;2"',
                'i4="4294967296"',
            ].map((a) => `<rangeSets><rangeSet ${a}/></rangeSets>`),
        ].map((b) => [b, '']),
    ])('按需拒绝非法合并来源 %#', (body, attrs) => {
        const p = part(body, attrs);
        expect(p.workbook.pivotCaches).toHaveLength(1);
        expect(() => p.pivotCacheDefinitions()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/cache.xml',
            }),
        );
    });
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

describe('透视缓存的刷新特性', () => {
    const uri = '{9F748A41-CAEA-4470-BF7A-CE61E8FFA7F9}';
    const versionNs = 'http://schemas.microsoft.com/office/spreadsheetml/2022/pivotVersionInfo';
    const ext = (body: string, id = uri) => `<ext uri="${id}">${body}</ext>`;
    const info = (body: string) => `<p:cacheVersionInfo>${body}</p:cacheVersionInfo>`;
    const read = (body: string) =>
        workbook(definition(`${source}${fields}<extLst xmlns:p="${versionNs}">${body}</extLst>`))
            .parts;

    it('保留不同用途的特性、顺序、重复、空文本及原始 URI 大小写', () => {
        const payload = info(`<p:requiredFeature> _x0041_ </p:requiredFeature>
            <p:requiredFeature/>
            <p:lastRefreshFeature><![CDATA[A&B]]></p:lastRefreshFeature>
            <p:lastRefreshFeature>A&amp;B</p:lastRefreshFeature>`);
        const lower = uri.toLowerCase();
        const parts = read(ext(payload, 'other') + ext(payload, lower) + ext(info('')));
        const def = parts.pivotCacheDefinition(42);
        expect(def?.extLst).toMatchObject([
            { type: 'unknown', uri: 'other' },
            {
                type: 'cacheVersionInfo',
                uri: lower,
                requiredFeature: [' _x0041_ ', ''],
                lastRefreshFeature: ['A&B', 'A&B'],
            },
            { type: 'cacheVersionInfo', uri, requiredFeature: [], lastRefreshFeature: [] },
        ]);
        const other = def?.extLst[0];
        if (other?.type !== 'unknown') throw new Error('Missing extension');
        expect(other.node.child('cacheVersionInfo', versionNs)).toBeDefined();
        expect(parts.pivotCacheDefinitions()[0]).toBe(def);
    });
    it('外部元素和非常规位置的兼容分支保留在 XML 中，不混入特性列表', () => {
        const payload = info(`<v:requiredFeature xmlns:v="urn:vendor">ignored</v:requiredFeature>
        <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
            <mc:Choice Requires="p"><p:lastRefreshFeature>B</p:lastRefreshFeature></mc:Choice>
        </mc:AlternateContent><p:requiredFeature>A</p:requiredFeature>`);
        const def = read(ext(payload)).pivotCacheDefinition(42);
        expect(def?.extLst).toEqual([
            { type: 'cacheVersionInfo', uri, requiredFeature: ['A'], lastRefreshFeature: [] },
        ]);
        expect(def?.xmlDocument().findFirst('AlternateContent')).toBeDefined();
    });
    it.each([
        '',
        info('') + info(''),
        '<p:pivotVersionInfo/>',
        '<cacheVersionInfo/>',
        info('<p:lastRefreshFeature/><p:requiredFeature/>'),
        info('<p:lastUpdateFeature/>'),
        info('<p:lastRefreshFeature><p:x/></p:lastRefreshFeature>'),
        info('<p:requiredFeature><x/></p:requiredFeature>'),
    ])('在单取、批取和读取记录时拒绝已知 URI 下的损坏声明 %#', (payload) => {
        const parts = read(ext(payload));
        const error = expect.objectContaining({
            code: 'INVALID_PIVOT_CACHE_DEFINITION',
            path: '/custom/cache.xml',
        });
        expect(() => parts.pivotCacheDefinition(42)).toThrowError(error);
        expect(() => parts.pivotCacheDefinitions()).toThrowError(error);
        expect(() => parts.pivotCacheRecords(42)).toThrowError(error);
    });
});

describe('透视缓存的 dataSourceClean 扩展', () => {
    const uri = '{F4336242-56EE-4DD3-A5F7-E900642BF6E9}';
    const cleanNs = 'http://schemas.microsoft.com/office/spreadsheetml/2026/pivotDataSourceClean';
    function partsFor(body: string) {
        return workbook(
            definition(`${source}${fields}<extLst xmlns:p="${cleanNs}">${body}</extLst>`),
        ).parts;
    }

    it.each([
        ['<p:dataSourceClean>0</p:dataSourceClean>', false],
        ['<p:dataSourceClean> false </p:dataSourceClean>', false],
        ['<p:dataSourceClean/>', undefined],
    ])('区分显式假、空声明和省略 %s', (body, value) => {
        const extensions = (inner: string) => partsFor(inner).pivotCacheDefinition(42)?.extLst;
        expect(extensions('')).toEqual([]);
        expect(extensions(`<ext uri="${uri}">${body}</ext>`)).toStrictEqual([
            { type: 'dataSourceClean', uri, value },
        ]);
    });

    it('长空白只允许在布尔值两端出现', () => {
        const blank = ' '.repeat(32000);
        const read = (text: string) =>
            partsFor(
                `<ext uri="${uri}"><p:dataSourceClean>${text}</p:dataSourceClean></ext>`,
            ).pivotCacheDefinition(42);
        expect(read(`${blank}true${blank}`)?.extLst[0]).toMatchObject({
            type: 'dataSourceClean',
            value: true,
        });
        expect(() => read(`1${blank}1`)).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION' }),
        );
    });

    it('Strict 中只解析已知 URI，保留顺序、URI 大小写及未知节点', () => {
        const lower = uri.toLowerCase();
        const unknown = '<ext uri="other"><p:dataSourceClean>0</p:dataSourceClean></ext>';
        const parts = partsFor(`
            ${unknown}
            <ext uri=" ${lower} "><p:dataSourceClean>&#x9;true </p:dataSourceClean></ext>
            <ext><p:dataSourceClean/></ext>
            <ext uri="${uri}"><p:dataSourceClean><![CDATA[1]]></p:dataSourceClean></ext>`);
        const ext = parts.pivotCacheDefinition(42)?.extLst;
        expect(ext?.map((item) => item.type)).toEqual([
            'unknown',
            'dataSourceClean',
            'unknown',
            'dataSourceClean',
        ]);
        if (ext?.[0]?.type !== 'unknown') expect.unreachable();
        expect(ext[0].node.rawStr()).toBe(unknown);
        expect(ext[0].node.child('dataSourceClean', cleanNs)?.text()).toBe('0');
        expect(ext[1]).toStrictEqual({ type: 'dataSourceClean', uri: lower, value: true });
        expect(ext[3]).toStrictEqual({ type: 'dataSourceClean', uri, value: true });
    });

    it.each([
        '',
        '<dataSourceClean>1</dataSourceClean>',
        '<p:other>1</p:other>',
        '<p:dataSourceClean>1</p:dataSourceClean>'.repeat(2),
        ...['TRUE', '2', ' ', '\u00a01', '<p:child>1</p:child>', '1<p:child/>'].map(
            (text) => `<p:dataSourceClean>${text}</p:dataSourceClean>`,
        ),
    ])('在加载对应缓存定义时拒绝非法声明 %#', (body) => {
        const parts = partsFor(`<ext uri="${uri}">${body}</ext>`);
        expect(parts.pivotCacheDefinition(999)).toBeUndefined();
        expect(() => parts.pivotCacheDefinition(42)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/cache.xml',
            }),
        );
    });
});

describe('时间线透视缓存扩展', () => {
    function load(attrs: string) {
        const uri = '{5DA0FC9A-693D-419c-AD59-312A39285967}';
        const ext = `<extLst><ext uri="${uri}"><timelinePivotCacheDefinition xmlns="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" ${attrs}/></ext></extLst>`;
        return workbook(definition(source + fields + ext)).parts.pivotCacheDefinition(42)
            ?.extLst[0];
    }
    it.each([
        ['', undefined],
        ['timelineData="0"', false],
        ['timelineData="true"', true],
    ] as const)('区分省略、显式真与假 %s', (attrs, timelineData) => {
        expect(load(attrs)).toMatchObject({ type: 'timelinePivotCacheDefinition', timelineData });
    });
    it('拒绝非法布尔值', () => {
        expect(() => load('timelineData="2"')).toThrowError(
            expect.objectContaining({ code: 'INVALID_PIVOT_CACHE_DEFINITION' }),
        );
    });
});

describe('OLAP 透视缓存定义', () => {
    const cache = (sections: string, field = fields) =>
        definition(
            `<cacheSource type="external" connectionId="2"/>${field}${sections}`,
            'rel:id="records"',
        );
    const uri = '{b97f6d7d-b522-45f9-bda1-12c45d357490}';
    const namesUri = '{4F2E5C28-24EA-4eb8-9CBF-B6C8F9C3D259}';
    const ext = (id: string, body: string) =>
        `<extLst xmlns:q="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><ext uri="unrecognized"><q:payload/></ext><ext uri="${id}">${body}</ext></extLst>`;
    const fieldNames = (items: string) =>
        `<cacheFields><cacheField name="Store">${ext(namesUri, `<q:cachedUniqueNames>${items}</q:cachedUniqueNames>`)}</cacheField></cacheFields>`;
    const list = (items: string) => `<cacheHierarchies count="9">${items}</cacheHierarchies>`;
    const hierarchy = (body = '', attrs = '') =>
        `<cacheHierarchy uniqueName="A_x0020_B" count="2" ${attrs}>${body}</cacheHierarchy>`;
    const usage = '<fieldsUsage count="1"><fieldUsage x="-1"/><fieldUsage x="2"/></fieldsUsage>';
    const group = (body: string) =>
        `<group name="n" uniqueName="g" caption="G" id="-1" uniqueParent="p">${body}</group>`;
    const levels = (items: string) =>
        `<groupLevels count="1"><groupLevel uniqueName="l" caption="" customRollUp="1"><groups>${items}</groups><extLst><ext uri="level"/></extLst></groupLevel></groupLevels>`;
    const members =
        '<groupMembers count="0"><groupMember uniqueName="x" group="false"/><groupMember uniqueName="x"/></groupMembers>';
    const extra =
        '<kpis count="1"><kpi uniqueName="Sales" caption="K" parent="" value="[Measures].[Sales]" trend="" status="ok" goal="g" weight="w" time="t" displayFolder="f" measureGroup="s"/></kpis><dimensions><dimension name="d" uniqueName="[d]" caption="D" measure="0"/></dimensions><measureGroups><measureGroup name="m" caption="M"/></measureGroups><maps><map measureGroup="0" dimension="8"/><map/></maps>';
    it.each([ns, 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'])(
        '保留层次、字段引用、分组和关联声明，不读取记录或解析引用 %s',
        (main) => {
            const hierarchyItems =
                hierarchy(
                    usage + levels(group(members)),
                    'attribute="1" dimensionUniqueName="d" caption="C" memberValueDatatype="65535" iconSet="12" unbalanced="0"',
                ) +
                hierarchy(
                    ext(uri, '<q:cacheHierarchy aggregatedColumn="12"/>'),
                    'measure="1" hidden="0"',
                );
            const xml = cache(
                list(hierarchyItems) + extra,
                fieldNames(
                    '<q:cachedUniqueName index="8" name="X_x0020_Y"/><q:cachedUniqueName index="0" name=""/>',
                ),
            ).replace(ns, main);
            const parts = workbook(xml).parts;
            const def = parts.pivotCacheDefinition(42);
            expect(parts.pivotCacheDefinitions()[0]).toBe(def);
            expect(def?.cacheFields.fields[0]?.extLst).toMatchObject([
                { type: 'unknown' },
                {
                    type: 'cachedUniqueNames',
                    uri: namesUri,
                    cachedUniqueName: [
                        { index: 8, name: 'X Y' },
                        { index: 0, name: '' },
                    ],
                },
            ]);
            expect(def?.cacheHierarchies).toMatchObject({
                count: 9,
                items: [
                    {
                        uniqueName: 'A B',
                        caption: 'C',
                        attribute: true,
                        measure: undefined,
                        unbalanced: false,
                        memberValueDatatype: 65535,
                        iconSet: 12,
                        count: 2,
                        fieldsUsage: { count: 1, items: [{ x: -1 }, { x: 2 }] },
                        groupLevels: {
                            count: 1,
                            items: [
                                {
                                    uniqueName: 'l',
                                    caption: '',
                                    user: undefined,
                                    customRollUp: true,
                                    extLst: [{ uri: 'level' }],
                                    groups: {
                                        count: undefined,
                                        items: [
                                            {
                                                name: 'n',
                                                uniqueName: 'g',
                                                caption: 'G',
                                                id: -1,
                                                uniqueParent: 'p',
                                                groupMembers: {
                                                    count: 0,
                                                    items: [
                                                        { uniqueName: 'x', group: false },
                                                        { uniqueName: 'x', group: undefined },
                                                    ],
                                                },
                                            },
                                        ],
                                    },
                                },
                            ],
                        },
                    },
                    {
                        measure: true,
                        hidden: false,
                        extLst: [
                            { type: 'unknown' },
                            { type: 'x15CacheHierarchy', uri, aggregatedColumn: 12 },
                        ],
                    },
                ],
            });
            expect(def?.kpis?.items[0]).toEqual({
                uniqueName: 'Sales',
                caption: 'K',
                parent: '',
                value: '[Measures].[Sales]',
                trend: '',
                status: 'ok',
                goal: 'g',
                weight: 'w',
                time: 't',
                displayFolder: 'f',
                measureGroup: 's',
            });
            expect(def?.dimensions?.items).toEqual([
                { name: 'd', uniqueName: '[d]', caption: 'D', measure: false },
            ]);
            expect(def?.measureGroups?.items).toEqual([{ name: 'm', caption: 'M' }]);
            expect(def?.maps?.items).toEqual([
                { measureGroup: 0, dimension: 8 },
                { measureGroup: undefined, dimension: undefined },
            ]);
        },
    );
    it('保留空列表、层次扩展 XML、缺失标题和单个度量字段的声明', () => {
        const h =
            hierarchy(`<fieldsUsage/>${ext('other', '<q:cacheHierarchy/>')}`) +
            hierarchy('<fieldsUsage><fieldUsage x="0"/></fieldsUsage>', 'measure="1" oneField="1"');
        const d = workbook(
            cache(`${list(h)}<kpis/><dimensions/><measureGroups/><maps/>`),
        ).parts.pivotCacheDefinition(42);
        expect(d?.cacheHierarchies?.items[0]).toMatchObject({
            caption: undefined,
            fieldsUsage: { count: undefined, items: [] },
        });
        const u = d?.cacheHierarchies?.items[0]?.extLst[1];
        if (u?.type !== 'unknown') throw new Error('Missing XML');
        expect(
            u.node.child(
                'cacheHierarchy',
                'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main',
            ),
        ).toBeDefined();
        expect(d?.cacheHierarchies?.items[1]?.oneField).toBe(true);
        for (const x of [d?.kpis, d?.dimensions, d?.measureGroups, d?.maps])
            expect(x).toEqual({ count: undefined, items: [] });
    });
    it('度量与集合标记、两个字段引用及非度量聚合列均按原值读取', () => {
        const xml = cache(
            list(
                hierarchy(usage, 'measure="1" set="1"') +
                    hierarchy(ext(uri, '<q:cacheHierarchy aggregatedColumn="1"/>')),
            ),
        );
        const p = workbook(xml).parts.pivotCacheDefinition(42);
        const h = p?.cacheHierarchies?.items;
        expect(h?.[0]).toMatchObject({
            measure: true,
            set: true,
            fieldsUsage: { count: 1, items: [{ x: -1 }, { x: 2 }] },
        });
        expect(h?.[1]?.measure).toBeUndefined();
        expect(h?.[1]?.extLst[1]).toMatchObject({ aggregatedColumn: 1 });
        expect(p?.diagnostics).toEqual([]);
    });
    const x14Uri = '{8cf416ad-ec4c-4aba-99f5-12a058ae0983}';
    const namedSet = (children = '', attrs = '') =>
        `<p:cacheHierarchy xmlns:p="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ${attrs}>${children}</p:cacheHierarchy>`;
    const levelList = (items: string, attrs = '') => `<p:setLevels ${attrs}>${items}</p:setLevels>`;
    const level = (index: string) => `<p:setLevel hierarchy="${index}"/>`;
    it('ignore 不覆盖 x14 命名集的其他开关', () => {
        const body = namedSet(
            '',
            'ignore="1" flattenHierarchies="1" measuresSet="true" hierarchizeDistinct="1"',
        );
        const p = workbook(cache(list(hierarchy(ext(x14Uri, body))))).parts.pivotCacheDefinition(
            42,
        );
        expect(p?.cacheHierarchies?.items[0]?.extLst[1]).toMatchObject({
            ignore: true,
            flattenHierarchies: true,
            measuresSet: true,
            hierarchizeDistinct: true,
        });
    });
    it.each(['set="1"', 'set="0"', ''])('独立保留命名集和宿主声明 %s', (host) => {
        const levels = levelList(
            level('-2') + level('-1') + level(' +04 ') + level('4'),
            'count="9"',
        );
        const payload = namedSet(
            levels,
            'flattenHierarchies="0" measuresSet="true" hierarchizeDistinct="1" ignore="false"',
        );
        const xml = cache(
            list(
                hierarchy(ext(x14Uri, payload), host) +
                    hierarchy(ext(x14Uri, namedSet('', 'ignore="1"')), host),
            ),
        );
        const items = workbook(xml).parts.pivotCacheDefinition(42)?.cacheHierarchies?.items;
        expect(items?.[0]?.set).toBe(host === '' ? undefined : host === 'set="1"');
        expect(items?.[0]?.extLst[1]).toStrictEqual({
            type: 'x14CacheHierarchy',
            uri: x14Uri,
            flattenHierarchies: false,
            measuresSet: true,
            hierarchizeDistinct: true,
            ignore: false,
            setLevels: {
                count: 9,
                items: [{ hierarchy: -2 }, { hierarchy: -1 }, { hierarchy: 4 }, { hierarchy: 4 }],
            },
        });
        expect(items?.[1]?.extLst[1]).toStrictEqual({
            type: 'x14CacheHierarchy',
            uri: x14Uri,
            flattenHierarchies: undefined,
            measuresSet: undefined,
            hierarchizeDistinct: undefined,
            ignore: true,
            setLevels: undefined,
        });
    });
    it('命名集省略属性和计数，跳过外部层级与兼容分支', () => {
        const alt =
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="p"><p:setLevel hierarchy="3"/></mc:Choice></mc:AlternateContent>';
        const levels = levelList(
            `<v:setLevel xmlns:v="urn:vendor"/>${alt}<p:setLevel hierarchy="-3">${alt}</p:setLevel>`,
        );
        const payload = namedSet(alt + levels);
        const def = workbook(
            cache(list(hierarchy(ext(x14Uri, payload)))),
        ).parts.pivotCacheDefinition(42);
        expect(def?.cacheHierarchies?.items[0]?.extLst[1]).toStrictEqual({
            type: 'x14CacheHierarchy',
            uri: x14Uri,
            flattenHierarchies: undefined,
            measuresSet: undefined,
            hierarchizeDistinct: undefined,
            ignore: undefined,
            setLevels: { count: undefined, items: [{ hierarchy: -3 }] },
        });
        expect(def?.xmlDocument().findFirst('AlternateContent')).toBeDefined();
    });
    it.each([
        '',
        '<q:cacheHierarchy/>',
        namedSet() + namedSet(),
        namedSet('<p:bad/>'),
        namedSet('<setLevels><setLevel hierarchy="1"/></setLevels>'),
        namedSet(levelList(`${level('1')}<setLevel hierarchy="2"/>`)),
        namedSet(levelList('')),
        namedSet(levelList(level('0')) + levelList(level('1'))),
        namedSet(levelList('<p:bad/>')),
        namedSet(levelList('<p:setLevel/>')),
        namedSet(levelList(level('0'), 'count="-1"')),
        namedSet(levelList(level('2147483648'))),
        namedSet(levelList(level('-2147483649'))),
        namedSet(levelList(level('1&#xA0;'))),
        namedSet(levelList('<p:setLevel hierarchy="1"><p:x/></p:setLevel>')),
        namedSet('', 'ignore="yes"'),
        namedSet('', 'measuresSet="&#xA0;0"'),
    ])('拒绝损坏的命名集负载 %#', (payload) => {
        const xml = cache(list(hierarchy(ext(x14Uri, payload))));
        expect(() => workbook(xml).parts.pivotCacheDefinition(42)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/cache.xml',
            }),
        );
    });
    it('保留未知 URI 下的 x14 原始 XML，不把非常规位置的 MCE 解释为字段', () => {
        const id = 'unrecognized-x14';
        const content =
            '<x14:cacheHierarchy xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" ignore="1"/>';
        const vendor =
            'xmlns:v="urn:vendor" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="v"';
        const ac =
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="urn:q"><mc:Choice Requires="q"><dimension/></mc:Choice></mc:AlternateContent>';
        const xml = cache(
            `${list(hierarchy(ext(id, content)))}<maps><map dimension=" 1 " ${vendor}>${ac}<v:custom/></map></maps>`,
            fieldNames(
                `<q:cachedUniqueName index="0" name="A" ${vendor}><v:custom/></q:cachedUniqueName>`,
            ),
        );
        const d = workbook(xml).parts.pivotCacheDefinition(42);
        const u = d?.cacheHierarchies?.items[0]?.extLst[1];
        if (u?.type !== 'unknown') throw new Error('Missing x14 extension');
        expect(u.uri).toBe(id);
        expect(
            u.node
                .child(
                    'cacheHierarchy',
                    'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
                )
                ?.attr('ignore'),
        ).toBe('1');
        expect(d?.maps?.items).toEqual([{ dimension: 1, measureGroup: undefined }]);
        expect(d?.xmlDocument().findFirst('AlternateContent')).toBeDefined();
        expect(d?.xmlDocument().findFirst('custom')).toBeDefined();
    });
    it('批取和访问记录时传播定义错误，独立缓存仍可单取', () => {
        const refs = `${target}<pivotCache cacheId="3" rel:id="good"/>`;
        const links =
            link + link.replace('Id="def"', 'Id="good"').replace('cache.xml', 'other.xml');
        const { parts } = workbook(
            cache('<maps><map><x/></map></maps>'),
            refs,
            links,
            definition(),
        );
        const error = expect.objectContaining({
            code: 'INVALID_PIVOT_CACHE_DEFINITION',
            path: '/custom/cache.xml',
        });
        expect(() => parts.pivotCacheDefinitions()).toThrowError(error);
        expect(() => parts.pivotCacheRecords(42)).toThrowError(error);
        expect(parts.pivotCacheDefinition(3)?.path).toBe('/custom/other.xml');
    });
    const malformed = (payload: string) => [
        '',
        payload + payload,
        payload.replace(/^(<q:\w+)/, '$1 xmlns:q="urn:wrong"'),
    ];
    it.each([
        cache('<maps count="&#xA0;2"/>'),
        ...malformed('<q:cacheHierarchy aggregatedColumn="0"/>').map((body) =>
            cache(list(hierarchy(ext(uri, body), 'measure="1"'))),
        ),
        ...malformed(
            '<q:cachedUniqueNames><q:cachedUniqueName index="0" name="a"/></q:cachedUniqueNames>',
        ).map((body) =>
            cache(
                '',
                `<cacheFields><cacheField name="Store">${ext(namesUri, body)}</cacheField></cacheFields>`,
            ),
        ),
        cache(list(hierarchy('', 'measure="&#xA0;1"'))),
        cache(list(hierarchy('', 'iconSet="1&#xA0;"'))),
        cache('<maps><map dimension="1&#xA0;"/></maps>'),

        ...[
            '<cacheHierarchy uniqueName="x"/>',
            '<cacheHierarchy count="0"/>',
            hierarchy('', 'memberValueDatatype="65536"'),
            hierarchy('', 'attribute="no"'),
            hierarchy(usage + usage),
            hierarchy('<fieldsUsage><fieldUsage/></fieldsUsage>'),
            hierarchy('<groupLevels/>'),
            hierarchy(levels(group(members)) + usage),
            hierarchy(levels('')),
            hierarchy(levels(group(''))),
            hierarchy(levels(group('<groupMembers/>'))),
            hierarchy(levels(group(members + members))),
            hierarchy('<extLst/><extLst/>'),
            hierarchy(ext(uri, '<q:cacheHierarchy/>'), 'measure="1"'),
            hierarchy(
                ext(uri, '<q:cacheHierarchy aggregatedColumn="0"><x/></q:cacheHierarchy>'),
                'measure="1"',
            ),
        ].map((h) => cache(list(h))),
        ...[
            '<kpis><kpi uniqueName="x"/></kpis>',
            '<dimensions><dimension uniqueName="x" name="d"/></dimensions>',
            '<measureGroups><measureGroup caption="a"/></measureGroups>',
            '<maps count="-1"/>',
            '<maps><map dimension="-1"/></maps>',
            '<maps><map><x/></map></maps>',
        ].map((s) => cache(s)),
        ...[
            '',
            '<q:cachedUniqueName index="0"/>',
            '<q:cachedUniqueName name="x"/>',
            '<q:cachedUniqueName index="1" name="a"/><q:cachedUniqueName index="01" name="b"/>',
        ].map((x) => cache('', fieldNames(x))),
    ])('在读取缓存定义时拒绝损坏的声明 %#', (xml) => {
        const wb = workbook(xml);
        expect(() => wb.parts.pivotCacheDefinition(42)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_PIVOT_CACHE_DEFINITION',
                path: '/custom/cache.xml',
            }),
        );
    });
});

describe('OLAP 元组缓存与计算成员', () => {
    const x14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const x15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main';
    const id14 = '{0c70d0d5-359c-4a49-802d-23bbf952b5ce}';
    const id15 = '{57DEB092-E4DC-418E-9C9A-C0C97F8552CB}';
    const read = (body: string, attrs = '') =>
        workbook(definition(source + fields + body, attrs)).parts.pivotCacheDefinition(42);
    const cache = (body: string) => `<tupleCache>${body}</tupleCache>`;
    const members = (body: string) => `<calculatedMembers count="9">${body}</calculatedMembers>`;
    const member = (attrs: string, extra = '') =>
        members(`<calculatedMember name="N" mdx="1" ${attrs}>${extra}</calculatedMember>`);
    const ext = (body: string) => `<extLst>${body}</extLst>`;
    const payload = (id: string, ns: string, attrs = '', body = '') =>
        `<ext uri="${id}"><calculatedMember xmlns="${ns}" ${attrs}>${body}</calculatedMember></ext>`;
    const standard = 'memberName="M" hierarchy="H"';
    const tuple = '<tpls c="0"><tpl item="4294967295" hier="104"/></tpls>';
    const entry = '<tpl item="12" fld="3"/>';
    const error = expect.objectContaining({
        code: 'INVALID_PIVOT_CACHE_DEFINITION',
        path: '/custom/cache.xml',
    });
    const alt =
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:vendor"><mc:Choice Requires="v"><v:other/></mc:Choice></mc:AlternateContent>';
    const other = '<ext uri="other"><other xmlns="urn:other"/></ext>';
    it('开关、子元素、声明计数、排序和查询互不推断', () => {
        expect(read('', 'tupleCache="1"')?.tupleCacheData).toBeUndefined();
        const empty = read('<tupleCache><serverFormats/></tupleCache>');
        expect(empty?.tupleCache).toBeUndefined();
        expect(empty?.tupleCacheData).toStrictEqual({
            entries: undefined,
            sets: undefined,
            queryCache: undefined,
            serverFormats: { count: undefined, items: [] },
            extLst: [],
        });
        const p = read(
            cache(`
          <entries count="1"><m/><n v="1.25" in="2" i="0">${tuple}${tuple}<x v="-2"/></n><e v="#N/A"/><s v="_x0041_"/></entries>
          <sets count="2"><set setDefinition="_x0042_" maxRank=" -1 " count="4294967295" sortType="ascendingNatural" queryFailed="0">${tuple}<sortByTuple>${entry}</sortByTuple></set><set maxRank="0" setDefinition=""/></sets>
          <queryCache><query mdx=" _x0043_ ">${tuple}</query><query mdx=""/></queryCache>
          <serverFormats count="1"><serverFormat format="_x0044_"/><serverFormat culture="en-US"/><serverFormat/></serverFormats>${ext(other)}
        `),
            'tupleCache="0"',
        );
        expect(p?.tupleCache).toBe(false);
        const t = p?.tupleCacheData;
        expect(t?.entries).toMatchObject({
            count: 1,
            items: [
                { type: 'm' },
                { type: 'n', v: 1.25, in: 2, i: false, x: [{ v: -2 }] },
                { type: 'e', v: '#N/A' },
                { type: 's', v: 'A' },
            ],
        });
        expect(t?.entries?.items[1]?.tpls).toHaveLength(2);
        expect(t?.sets?.items[0]).toMatchObject({
            count: 4294967295,
            maxRank: -1,
            setDefinition: 'B',
            sortType: 'ascendingNatural',
            queryFailed: false,
            sortByTuple: { tpl: [{ item: 12, fld: 3 }] },
        });
        expect(t?.sets?.items[1]).toStrictEqual({
            count: undefined,
            setDefinition: '',
            maxRank: 0,
            sortType: undefined,
            queryFailed: undefined,
            tpls: [],
            sortByTuple: undefined,
        });
        expect(t?.queryCache?.items).toMatchObject([
            { mdx: ' C ', tpls: { c: 0, tpl: [{ item: 4294967295, hier: 104 }] } },
            { mdx: '', tpls: undefined },
        ]);
        expect(t?.serverFormats?.items).toMatchObject([
            { format: 'D' },
            { culture: 'en-US' },
            { format: undefined, culture: undefined },
        ]);
        expect(t?.extLst[0]?.node.rawStr()).toContain('urn:other');
    });
    it('保留计算成员、命名集及各自的扩展', () => {
        const grid =
            '<tupleSet columnCount="2"><headers><header uniqueName="_x0041_"/><header hierarchyName="B"/></headers><rows><row><rowItem d="_x0043_" u="D"/><rowItem/></row></rows></tupleSet>';
        const first = payload(id15, x15, 'measure="1" measureGroup="M" numberFormat="percent"');
        const second = payload(
            id14,
            x14,
            'displayFolder="_x0041_" dynamicSet="0" mdxLong="_x0042_"',
            grid,
        );
        const p = read(
            members(
                `<calculatedMember name="_x0041_" mdx="_x0042_" ${standard} parent="p" solveOrder="-2">${ext(first + other)}</calculatedMember><calculatedMember name="set" mdx="" set="1">${ext(second)}</calculatedMember>`,
            ),
        );
        expect(p?.calculatedMembers).toMatchObject({
            count: 9,
            items: [
                {
                    name: 'A',
                    mdx: 'B',
                    memberName: 'M',
                    hierarchy: 'H',
                    parent: 'p',
                    solveOrder: -2,
                    set: undefined,
                    extLst: [
                        {
                            type: 'x15CalculatedMember',
                            measure: true,
                            measureGroup: 'M',
                            numberFormat: 'percent',
                        },
                        { type: 'unknown', uri: 'other' },
                    ],
                },
                {
                    name: 'set',
                    mdx: '',
                    set: true,
                    extLst: [
                        {
                            type: 'x14CalculatedMember',
                            uri: id14,
                            displayFolder: 'A',
                            dynamicSet: false,
                            flattenHierarchies: undefined,
                            hierarchizeDistinct: undefined,
                            mdxLong: 'B',
                            tupleSet: {
                                rowCount: undefined,
                                columnCount: 2,
                                headers: [{ uniqueName: 'A' }, { hierarchyName: 'B' }],
                                rows: [
                                    {
                                        rowItem: [
                                            { d: 'C', u: 'D' },
                                            { u: undefined, d: undefined },
                                        ],
                                    },
                                ],
                            },
                        },
                    ],
                },
            ],
        });
    });
    it('非常规替代分支留在 XML Tree，不把分支内声明当成直接条目', () => {
        const p = read(
            cache(
                `<entries>${alt}</entries><queryCache><query mdx="t"><tpls>${alt}</tpls></query></queryCache>`,
            ) + members(alt),
        );
        expect(p?.tupleCacheData?.entries?.items).toEqual([]);
        expect(p?.tupleCacheData?.queryCache?.items[0]?.tpls?.tpl).toEqual([]);
        expect(p?.calculatedMembers?.items).toEqual([]);
        expect(p?.xmlDocument().root.rawStr()).toContain(alt);
    });
    it('扩展和叶节点跳过替代分支，保留直接载荷和其他扩展的顺序', () => {
        const leaf = cache(
            `<entries><m><tpls><tpl item="1">${alt}</tpl></tpls><x>${alt}</x></m></entries><serverFormats><serverFormat>${alt}</serverFormat></serverFormats>`,
        );
        const grid = `<tupleSet><headers><header>${alt}</header></headers><rows><row><rowItem>${alt}</rowItem></row></rows></tupleSet>`;
        const exts = ext(
            `<ext uri="${id14}">${alt}</ext>${other}<ext uri="${id15}">${alt}</ext>${payload(id14, x14, '', grid)}<ext uri="${id15}">${alt}<calculatedMember xmlns="${x15}" measure="1">${alt}</calculatedMember></ext>`,
        );
        const p = read(leaf + member(standard, exts));
        expect(p?.tupleCacheData?.serverFormats?.items).toHaveLength(1);
        expect(p?.calculatedMembers?.items[0]?.extLst).toMatchObject([
            { type: 'unknown', uri: 'other' },
            { type: 'x14CalculatedMember', tupleSet: { headers: [{}], rows: [{ rowItem: [{}] }] } },
            { type: 'x15CalculatedMember', measure: true },
        ]);
        expect(p?.xmlDocument().root.rawStr()).toContain(exts);
    });
    it('只有替代分支的已知扩展不产生直接载荷', () => {
        for (const id of [id14, id15]) {
            const raw = ext(`<ext uri="${id}">${alt}</ext>`);
            const p = read(member(standard, raw));
            expect(p?.calculatedMembers?.items[0]?.extLst).toEqual([]);
            expect(p?.xmlDocument().root.rawStr()).toContain(raw);
        }
    });
    it('元组值按 double 解析，颜色只折叠 XML 空白', () => {
        const p = read(
            cache(
                '<entries><n v=" INF " bc=" ff114477 "/><n v="-INF"/><n v="NaN"/><n v="1e9999"/></entries>',
            ),
        );
        expect(p?.tupleCacheData?.entries?.items).toMatchObject([
            { v: Number.POSITIVE_INFINITY, bc: 'ff114477' },
            { v: Number.NEGATIVE_INFINITY },
            { v: Number.NaN },
            { v: Number.POSITIVE_INFINITY },
        ]);
    });
    it('元组颜色拒绝非 XML 空白', () => {
        expect(() => read(cache('<entries><m bc="&#160;ff114477"/></entries>'))).toThrowError(
            error,
        );
    });
    it('元组和扩展叶节点跳过可忽略的外部子元素，原文留在 XML Tree', () => {
        const vendor = '<v:metadata/>';
        const attrs =
            'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:vendor" mc:Ignorable="v"';
        const values = cache(
            `<entries><m><tpls><tpl item="3">${vendor}</tpl></tpls><x>${vendor}</x></m></entries><serverFormats><serverFormat culture="en-US">${vendor}</serverFormat></serverFormats>`,
        );
        const grid = `<tupleSet><headers><header>${vendor}</header></headers><rows><row><rowItem>${vendor}</rowItem></row></rows></tupleSet>`;
        const decl = member(
            standard,
            ext(payload(id14, x14, '', grid) + payload(id15, x15, '', vendor)),
        );
        const p = read(values + decl, attrs);
        expect(p?.tupleCacheData?.serverFormats?.items[0]?.culture).toBe('en-US');
        expect(p?.calculatedMembers?.items[0]?.extLst).toHaveLength(2);
        expect(p?.xmlDocument().root.rawStr()).toContain(values + decl);
    });
    it('保留元组的两种索引和服务器格式声明', () => {
        const def = read(
            cache(
                '<entries><m><tpls><tpl fld="1" hier="2" item="0"/></tpls></m></entries><serverFormats><serverFormat culture="zh-CN" format="0"/></serverFormats>',
            ),
        );
        expect(def?.tupleCacheData?.entries?.items[0]?.tpls).toMatchObject([
            { tpl: [{ fld: 1, hier: 2, item: 0 }] },
        ]);
        expect(def?.tupleCacheData?.serverFormats?.items[0]).toEqual({
            culture: 'zh-CN',
            format: '0',
        });
        expect(def?.diagnostics).toEqual([]);
    });
    it('元组表声明维度不限制直接项或展开替代分支', () => {
        const input = (extraHeader = '', extraRow = '', extraItem = '') =>
            member(
                'set="1"',
                ext(
                    payload(
                        id14,
                        x14,
                        '',
                        `<tupleSet rowCount="2" columnCount="2"><headers><header/>${alt}${extraHeader}</headers><rows><row><rowItem/>${alt}${extraItem}</row>${alt}${extraRow}</rows></tupleSet>`,
                    ),
                ),
            );
        expect(read(input())?.calculatedMembers?.items[0]?.extLst[0]).toMatchObject({
            tupleSet: { headers: [{}], rows: [{ rowItem: [{}] }] },
        });
        const extra = input(
            '<header/><header/>',
            '<row><rowItem/><rowItem/></row>'.repeat(2),
            '<rowItem/><rowItem/>',
        );
        expect(read(extra)?.calculatedMembers?.items[0]?.extLst[0]).toMatchObject({
            tupleSet: {
                columnCount: 2,
                rowCount: 2,
                headers: [{}, {}, {}],
                rows: [{ rowItem: [{}, {}, {}] }, { rowItem: [{}, {}] }, { rowItem: [{}, {}] }],
            },
        });
    });
    it('共享项继续按原有的有限数、无符号索引和元组组合规则读取', () => {
        const shared = (body: string) =>
            workbook(
                definition(
                    `${source}<cacheFields><cacheField name="x"><sharedItems>${body}</sharedItems></cacheField></cacheFields>`,
                ),
            ).parts.pivotCacheDefinition(42);
        for (const xml of ['<n v="INF"/>', '<m><tpls><tpl item="-0"/></tpls></m>'])
            expect(() => shared(xml)).toThrowError(error);
        const p = shared('<m><tpls><tpl item="0" fld="1" hier="2"/></tpls></m>');
        expect(p?.cacheFields.fields[0]?.sharedItems?.items[0]).toMatchObject({
            tpls: [{ tpl: [{ item: 0, fld: 1, hier: 2 }] }],
        });
    });
    it('长 MDX 和基础表达式独立保留', () => {
        const input = (text: string) =>
            member(standard, ext(payload(id14, x14, `mdxLong="${text}"`)));
        const boundary = `${'a'.repeat(32766)}😀`;
        expect(read(input(boundary))?.calculatedMembers?.items[0]?.mdx).toBe('1');
        const longer = input(`${boundary}b`);
        expect(read(longer)?.calculatedMembers?.items[0]).toMatchObject({
            mdx: '1',
            extLst: [{ mdxLong: `${boundary}b` }],
        });
        const decl = read(longer.replace('mdx="1"', 'mdx=" "'))?.calculatedMembers?.items[0];
        expect(decl?.mdx).toBe(' ');
        expect(decl?.extLst[0]).toMatchObject({
            type: 'x14CalculatedMember',
            mdxLong: `${boundary}b`,
        });
    });
    it('只在定义读取时拒绝局部结构和词法错误', () => {
        for (const body of [
            '<entries/>',
            '<entries count="-1"><m/></entries>',
            '<entries><b v="1"/></entries>',
            '<entries><d v="2000-01-01T00:00:00"/></entries>',
            '<entries><n v="&#160;1"/></entries>',
            '<entries><n v="+INF"/></entries>',
            '<entries><m><tpls><tpl/></tpls></m></entries>',
            '<entries><n v="1"><tpls><tpl item="3"><bad/></tpl></tpls></n></entries>',
            '<entries><s v="x"><x><bad/></x></s></entries>',
            '<entries><s v="x"><tpls/></s></entries>',
            '<entries><m xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/></entries>',
            '<sets/>',
            '<sets><set maxRank="0"/></sets>',
            '<sets><set setDefinition="a"/></sets>',
            '<sets><set maxRank="0" setDefinition="x" sortType="other"/></sets>',
            `<sets><set maxRank="0" setDefinition="t"><sortByTuple>${entry}</sortByTuple>${tuple}</set></sets>`,
            '<queryCache/>',
            '<queryCache><query/></queryCache>',
            `<queryCache><query mdx="">${tuple}${tuple}</query></queryCache>`,
            '<serverFormats><serverFormat><bad/></serverFormat></serverFormats>',
            '<serverFormats/><serverFormats/>',
            '<serverFormats/><entries><m/></entries>',
            '<extLst/><sets/>',
        ])
            expect(() => read(cache(body)), body).toThrowError(error);
    });
    it('成员与命名集的可选声明和元组表维度分别保留', () => {
        expect(read(member(''))?.calculatedMembers?.items[0]).toMatchObject({
            memberName: undefined,
            hierarchy: undefined,
            set: undefined,
        });
        expect(
            read(member(`set="1" parent="p" ${standard}`))?.calculatedMembers?.items[0],
        ).toMatchObject({ set: true, parent: 'p', memberName: 'M', hierarchy: 'H' });
        const grid =
            '<tupleSet rowCount="4294967295" columnCount="0"><headers><header/></headers><rows><row><rowItem/><rowItem/></row></rows></tupleSet>';
        const part = read(
            member('memberName="a"', ext(payload(id14, x14, 'dynamicSet="0"', grid))),
        );
        expect(part?.calculatedMembers?.items[0]?.extLst[0]).toMatchObject({
            dynamicSet: false,
            tupleSet: {
                rowCount: 4294967295,
                columnCount: 0,
                headers: [{}],
                rows: [{ rowItem: [{}, {}] }],
            },
        });
        expect(part?.diagnostics).toEqual([]);
    });
    it('校验计算成员与命名集的必填属性、已知扩展载荷与元组结构', () => {
        const headers = '<headers><header/></headers>';
        const rows = '<rows><row><rowItem/></row></rows>';
        const badGrid = [
            rows,
            headers,
            headers + headers + rows,
            rows + headers,
            `${headers}<rows/>`,
            `${headers}<rows><row/></rows>`,
        ];
        for (const body of [
            members(''),
            members('<calculatedMember name="a" set="1"/>'),
            members('<calculatedMember mdx="1" set="1"/>'),
            member(standard, ext(payload(id15, x14))),
            member(standard, ext(payload(id15, x15, 'numberFormat="unknown"'))),
            member(standard, ext(`<ext uri="${id14}"/>`)),
            ...['rowCount="-1"', 'columnCount="4294967296"'].map((attrs) =>
                member(
                    'set="1"',
                    ext(payload(id14, x14, '', `<tupleSet ${attrs}>${headers}${rows}</tupleSet>`)),
                ),
            ),
            ...badGrid.map((g) =>
                member('set="1"', ext(payload(id14, x14, '', `<tupleSet>${g}</tupleSet>`))),
            ),
        ])
            expect(() => read(body), body).toThrowError(error);
    });
});
