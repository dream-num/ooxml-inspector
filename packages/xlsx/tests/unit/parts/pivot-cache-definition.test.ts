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
