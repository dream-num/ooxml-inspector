import { readXml } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';
import { readDxf } from '../../../src/parts/styles/dxfs.js';

const rd = 'http://schemas.microsoft.com/office/spreadsheetml/2017/richdata';
const imageNs = 'http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel';
const base = 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue';
const dataRel = base;
const structureRel = `${base}Structure`;
const typesRel = `${base}Types`;
const imageRel = 'http://schemas.microsoft.com/office/2022/10/relationships/richValueRel';
const relation = (type: string, target: string, id = 'a', mode = '') =>
    `<Relationship Id="${id}" Type="${type}" Target="${target}" ${mode}/>`;
const rels = (body: string) =>
    strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
    );
const data = (items: string, count = 'count="1"') =>
    `<rvData xmlns="${rd}" ${count}>${items}</rvData>`;
const structures = (items: string, count = 'count="1"') =>
    `<rvStructures xmlns="${rd}" ${count}>${items}</rvStructures>`;
const types = (items: string) => `<rvTypesInfo xmlns="${rd}2">${items}</rvTypesInfo>`;
const images = (items: string, ns = OFFICE_REL_NS) =>
    `<richValueRels xmlns="${imageNs}" xmlns:r="${ns}">${items}</richValueRels>`;
const all =
    relation(dataRel, 'd.xml') +
    relation(structureRel, 's.xml', 's') +
    relation(typesRel, 't.xml', 't') +
    relation(imageRel, 'i.xml', 'i');
const meta = relation(`${OFFICE_REL_NS}/sheetMetadata`, 'm.xml', 'm');
const valid = {
    'd.xml': data('<rv s="4"><v>008</v></rv>'),
    's.xml': structures('<s t="_error"><k n="key"/></s>'),
    't.xml': types('<global/>'),
    'i.xml': images('<rel r:id="missing"/>'),
    'm.xml': '<broken',
};
function book(links = all, files: Record<string, string> = {}, edges: Record<string, string> = {}) {
    const parts: Record<string, Uint8Array> = {
        '[Content_Types].xml': strToU8(
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/></Types>',
        ),
        '_rels/.rels': rels(relation(`${OFFICE_REL_NS}/officeDocument`, 'custom/w.xml')),
        'custom/w.xml': strToU8(`<workbook xmlns="${SPREADSHEET_NS}"><sheets/></workbook>`),
        'custom/_rels/w.xml.rels': rels(links),
    };
    for (const [name, xml] of Object.entries({ ...valid, ...files }))
        parts[`custom/${name}`] = strToU8(xml);
    for (const [name, xml] of Object.entries(edges)) parts[`custom/_rels/${name}.rels`] = rels(xml);
    return openWorkbook(zipSync(parts)).parts;
}

describe('富值关系与加载边界', () => {
    it('不按文件名猜部件，省略关系返回 undefined', () => {
        const p = book('');
        expect(p.richValueData()).toBeUndefined();
        expect(p.richValueStructure()).toBeUndefined();
        expect(p.richValueTypes()).toBeUndefined();
        expect(p.richValueRels()).toBeUndefined();
    });
    const chain = {
        'm.xml': relation(dataRel, 'd.xml'),
        'd.xml': relation(structureRel, 's.xml') + relation(imageRel, 'i.xml', 'i'),
        's.xml': relation(typesRel, 't.xml'),
    };
    it('从工作簿直连的数据部件继续读取本地图片结构、类型和关系表', () => {
        const p = book(
            relation(dataRel, 'd.xml'),
            {
                'd.xml': data('<rv s="0"><v>0</v><v>5</v></rv>'),
                's.xml': structures(
                    '<s t="_localImage"><k n="_rvRel:LocalImageIdentifier" t="i"/><k n="CalcOrigin" t="i"/></s>',
                ),
                'i.xml': images('<rel r:id="rId1"/>'),
            },
            chain,
        );
        expect(p.richValueData()?.rv[0]).toMatchObject({ s: 0, v: ['0', '5'] });
        expect(p.richValueStructure()?.s[0]).toEqual({
            t: '_localImage',
            k: [
                { n: '_rvRel:LocalImageIdentifier', t: 'i' },
                { n: 'CalcOrigin', t: 'i' },
            ],
        });
        expect(p.richValueTypes()?.path).toBe('/custom/t.xml');
        expect(p.richValueRels()?.rel).toEqual([{ rId: 'rId1' }]);
    });
    it('直连富值仍检查元数据关系，但不依赖其正文', () => {
        const type = `${OFFICE_REL_NS}/sheetMetadata`;
        const missing = book(all + relation(type, 'absent.xml', 'm'));
        expect(() => missing.richValueData()).toThrowError(
            expect.objectContaining({ code: 'INVALID_METADATA', path: '/custom/absent.xml' }),
        );
        const duplicate = book(all + meta + relation(type, 'm.xml', 'm2'));
        expect(() => duplicate.richValueTypes()).toThrowError(
            expect.objectContaining({ code: 'INVALID_METADATA', path: '/custom/w.xml' }),
        );
        const malformed = book(all + meta, { 'm.xml': '<bad/>' });
        expect(malformed.richValueData()?.count).toBe(1);
        expect(() => malformed.metadata()).toThrowError(
            expect.objectContaining({ code: 'INVALID_METADATA', path: '/custom/m.xml' }),
        );
        expect(malformed.richValueTypes()?.path).toBe('/custom/t.xml');
    });
    it('工作簿直连目标可用时仍报告下级关系悬空', () => {
        const p = book(all, {}, { 'd.xml': relation(imageRel, 'absent.xml') });
        expect(p.richValueData()?.path).toBe('/custom/d.xml');
        expect(() => p.richValueRels()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_RICH_VALUE_RELS',
                path: '/custom/absent.xml',
            }),
        );
    });
    it.each([meta, meta + all])('沿关系链查找或与工作簿直连去重，不加载中间正文 %#', (links) => {
        const p = book(links, {}, chain);
        expect(p.richValueData()?.rv).toEqual([{ s: 4, v: ['008'], fb: undefined }]);
        expect(p.richValueStructure()?.path).toBe('/custom/s.xml');
        expect(p.richValueTypes()?.global?.keyFlags).toEqual([]);
        expect(p.richValueRels()?.rel).toEqual([{ rId: 'missing' }]);
        expect(p.richValueData()).toBe(p.richValueData());
        expect(p.richValueStructure()).toBe(p.richValueStructure());
        expect(p.richValueTypes()).toBe(p.richValueTypes());
        expect(p.richValueRels()).toBe(p.richValueRels());
        const d = p.richValueData();
        expect(d?.xmlDocument()).toBe(d?.xmlDocument());
        expect(d?.xmlDocument().root.name).toBe('rvData');
    });
    it('数据和结构正文损坏不妨碍按关系读取类型和图片引用', () => {
        const p = book(meta, { 'd.xml': '<bad/>', 's.xml': '<bad/>' }, chain);
        expect(p.richValueTypes()?.path).toBe('/custom/t.xml');
        expect(p.richValueRels()?.path).toBe('/custom/i.xml');
        expect(() => p.richValueData()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE_DATA', path: '/custom/d.xml' }),
        );
        expect(() => p.richValueStructure()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_RICH_VALUE_STRUCTURE',
                path: '/custom/s.xml',
            }),
        );
    });
    it.each([
        [relation(dataRel, 'd.xml') + relation(dataRel, 'd.xml', 'b'), '/custom/w.xml'],
        [relation(dataRel, 'absent.xml'), '/custom/absent.xml'],
        [relation(dataRel, 'https://example.org', 'a', 'TargetMode="External"'), '/custom/w.xml'],
    ])('在访问时拒绝损坏的关系 %#', (links, path) => {
        const p = book(links);
        expect(() => p.richValueData()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE_DATA', path }),
        );
    });
    it('两条路径指向不同目标时报错，失败不缓存', () => {
        const p = book(
            meta + all,
            { 'other.xml': valid['i.xml'] },
            { 'd.xml': relation(imageRel, 'other.xml') },
        );
        expect(p.richValueData()?.path).toBe('/custom/d.xml');
        const errors: unknown[] = [];
        for (let i = 0; i < 2; i++) {
            try {
                p.richValueRels();
            } catch (e) {
                errors.push(e);
            }
        }
        expect(errors).toHaveLength(2);
        expect(errors[0]).toMatchObject({ code: 'INVALID_RICH_VALUE_RELS', path: '/custom/w.xml' });
        expect(errors[0]).not.toBe(errors[1]);
    });
});

const ext =
    '<extLst xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><x:ext uri="item"><v:x xmlns:v="urn:vendor"/></x:ext></extLst>';
const alt =
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:vendor"><mc:Choice Requires="v"><bad/></mc:Choice></mc:AlternateContent>';
describe('富值声明', () => {
    it('索引不解引用，值按 Xstring 解码，回退正文保持字符串', () => {
        const d = book(all, {
            'd.xml': data(
                `<rv s=" +0009 "><fb>_x0041_</fb><v> _x0041_ </v><v/><v>01</v></rv>${alt}<rv s="0"><fb t="e">#N/A</fb><v>01</v></rv>${ext}`,
            ),
        }).richValueData();
        expect(d?.count).toBe(1);
        expect(d?.rv).toStrictEqual([
            { s: 9, fb: { t: undefined, value: '_x0041_' }, v: [' A ', '', '01'] },
            { s: 0, fb: { t: 'e', value: '#N/A' }, v: ['01'] },
        ]);
        expect(d?.extLst).toMatchObject([{ type: 'unknown', uri: 'item' }]);
        expect(d?.xmlDocument().findFirst('AlternateContent')).toBeDefined();
    });
    it('保留结构的类型名、键名、键类型及其省略状态', () => {
        const s = book(all, {
            's.xml': structures(
                `<s t="_x0041_"><k n="x_x0020_y">${alt}</k><k n="z" t="d"/><k n="bag" t="spb"/></s>${ext}`,
            ),
        }).richValueStructure();
        expect(s?.s).toStrictEqual([
            {
                t: '_x0041_',
                k: [
                    { n: 'x y', t: undefined },
                    { n: 'z', t: 'd' },
                    { n: 'bag', t: 'spb' },
                ],
            },
        ]);
        expect(s?.extLst[0]?.type).toBe('unknown');
    });
    it('分开保存全局和类型标志，不合并默认值', () => {
        const keys = `<keyFlags><key name="_Self"><flag name="X" value="0"/><flag name="Y" value="true">${alt}</flag></key></keyFlags>`;
        const t = book(all, {
            't.xml': types(
                `<global>${keys}${ext}</global><types><type name="_x0041_">${ext}</type><type name="B">${keys}</type></types>${ext}`,
            ),
        }).richValueTypes();
        expect(t?.global?.keyFlags).toEqual([
            {
                name: '_Self',
                flag: [
                    { name: 'X', value: false },
                    { name: 'Y', value: true },
                ],
            },
        ]);
        expect(t?.global?.extLst[0]?.type).toBe('unknown');
        expect(t?.types?.[0]).toMatchObject({
            name: '_x0041_',
            keyFlags: [],
            extLst: [{ type: 'unknown' }],
        });
        expect(t?.types?.[1]?.keyFlags).toEqual(t?.global?.keyFlags);
        expect(t?.extLst[0]?.type).toBe('unknown');
    });
    it.each([OFFICE_REL_NS, OFFICE_REL_STRICT_NS])('关系 ID 保留顺序和重复 %s', (ns) => {
        const i = book(all, {
            'i.xml': images(
                `<rel r:id="r2"/>${alt}<rel r:id=""/><rel r:id=" "/><rel r:id="r2"/>${ext}`,
                ns,
            ),
        }).richValueRels();
        expect(i?.rel).toEqual([{ rId: 'r2' }, { rId: '' }, { rId: ' ' }, { rId: 'r2' }]);
        expect(i?.extLst[0]?.type).toBe('unknown');
    });
    it('区分空类型列表和省略，保留显式零及计数差异', () => {
        const p = book(all, {
            'd.xml': data('', 'count="0"'),
            's.xml': structures(''),
            't.xml': types('<types/>'),
            'i.xml': images(''),
        });
        expect(p.richValueData()).toMatchObject({ count: 0, rv: [] });
        expect(p.richValueStructure()).toMatchObject({ count: 1, s: [] });
        expect(p.richValueTypes()?.types).toEqual([]);
        expect(book().richValueTypes()?.types).toBeUndefined();
        expect(p.richValueRels()?.rel).toEqual([]);
    });
});

describe('富值结构错误仅在访问对应部件时报告', () => {
    it.each([
        '<rvData/>',
        data('', ''),
        data('', 'count="1&#xA0;"'),
        data('', 'count="-1"'),
        data('<rv><v/></rv>'),
        data('<rv s="4294967296"><v/></rv>'),
        data('<rv s="0"/>'),
        data('<rv s="1"><v/><fb/></rv>'),
        data('<rv s="0"><fb/><fb/><v/></rv>'),
        data('<rv s="0"><fb t="i"/><v/></rv>'),
        data('<rv s="0"><v><bad/></v></rv>'),
        data(ext + ext),
        data(`${ext}<rv s="1"><v/></rv>`),
        data(`<rv xmlns="${SPREADSHEET_NS}" s="0"><v/></rv>`),
    ])('拒绝错误的数据声明 %#', (xml) => {
        const p = book(all, { 'd.xml': xml });
        expect(() => p.richValueData()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE_DATA', path: '/custom/d.xml' }),
        );
        expect(p.richValueStructure()?.s[0]?.t).toBe('_error');
    });
    it.each([
        structures('', ''),
        structures('<s/>'),
        structures('<s t="x"/>'),
        structures('<s><k n="a"/></s>'),
        structures('<s t="a"><k/></s>'),
        structures('<s t="a"><k n="a"/><k n="_x0041_"/></s>'),
        structures('<s t="a"><k n="Σ"/><k n="σ"/></s>'),
        structures('<s t="a"><k n="a" t="x"/></s>'),
        structures('<s t="a"><k n="a"><bad/></k></s>'),
        structures('<s t="a"><k xmlns="urn:foo" n="a"/></s>'),
    ])('拒绝错误的结构声明 %#', (xml) => {
        expect(() => book(all, { 's.xml': xml }).richValueStructure()).toThrowError(
            expect.objectContaining({
                code: 'INVALID_RICH_VALUE_STRUCTURE',
                path: '/custom/s.xml',
            }),
        );
    });
    it.each([
        types('<global/><global/>'),
        types('<types/><global/>'),
        types('<types/><types/>'),
        types('<types><type/></types>'),
        types('<global><keyFlags/></global>'),
        types(`<global>${ext}<keyFlags/></global>`),
        types('<global><keyFlags><key name="K"/></keyFlags></global>'),
        types('<global><keyFlags><key><flag name="a" value="1"/></key></keyFlags></global>'),
        ...[
            '<flag name="f"/>',
            '<flag value="1"/>',
            '<flag name="F" value="yes"/>',
            '<flag name="F" value="1&#xA0;"/>',
            '<flag name="F" value="0"><bad/></flag>',
        ].map((flag) =>
            types(
                `<types><type name="T"><keyFlags><key name="K">${flag}</key></keyFlags></type></types>`,
            ),
        ),
    ])('拒绝错误的类型标志 %#', (xml) => {
        expect(() => book(all, { 't.xml': xml }).richValueTypes()).toThrowError(
            expect.objectContaining({ code: 'INVALID_RICH_VALUE_TYPES', path: '/custom/t.xml' }),
        );
    });
    it.each(['<rel/>', '<rel id="r1"/>', '<rel r:id="r1"><x/></rel>', `${ext}<rel r:id="r1"/>`])(
        '拒绝错误的关系声明 %#',
        (xml) => {
            expect(() => book(all, { 'i.xml': images(xml) }).richValueRels()).toThrowError(
                expect.objectContaining({ code: 'INVALID_RICH_VALUE_RELS', path: '/custom/i.xml' }),
            );
        },
    );
});

const baseRel = 'http://schemas.microsoft.com/office/2017/06/relationships/';
const webNs = 'http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage';
const support = {
    richValueArray: [`${baseRel}rdArray`, 'arrayData', 'INVALID_RICH_VALUE_ARRAY'],
    supportingPropertyBagData: [
        `${baseRel}rdSupportingPropertyBag`,
        'supportingPropertyBags',
        'INVALID_SUPPORTING_PROPERTY_BAG_DATA',
    ],
    supportingPropertyBagStructure: [
        `${baseRel}rdSupportingPropertyBagStructure`,
        'spbStructures',
        'INVALID_SUPPORTING_PROPERTY_BAG_STRUCTURE',
    ],
    richStyles: [`${baseRel}richStyles`, 'richStyleSheet', 'INVALID_RICH_STYLES'],
    richValueWebImage: [
        'http://schemas.microsoft.com/office/2020/07/relationships/rdRichValueWebImage',
        'webImagesSrd',
        'INVALID_RICH_VALUE_WEB_IMAGE',
    ],
} as const;
type Key = keyof typeof support;
const routes = Object.keys(support) as Key[];
const edgeFor = (key: Key, target = `${key}.xml`) => relation(support[key][0], target, key);
const make = (key: Key, body: string, strict = false) => {
    const root = support[key][1];
    const rel = strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const sheet = strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const count =
        key === 'richValueArray' || key === 'supportingPropertyBagStructure' ? 'count="0"' : '';
    return `<${root} xmlns="${key === 'richValueWebImage' ? webNs : `${rd}2`}" xmlns:x="${sheet}" xmlns:r="${rel}" ${count}>${body}</${root}>`;
};
function auxiliary<K extends Key>(key: K, body: string, strict = false) {
    const p = book(edgeFor(key), { [`${key}.xml`]: make(key, body, strict) });
    return p[key] as ReturnType<typeof book>[K];
}
const spb = '<spbData count="0"/>';
const ref = '<address r:id="r1"/>';
const definitions = '<richProperties><rPr n="_x0041_" t="b"/></richProperties>';
const styles = '<richStyles><rSty dxfid="9"><rpv i="8">_x0041_</rpv></rSty><rSty/></richStyles>';
const dxf =
    '<dxfs count="1"><x:dxf><x:font><x:b/></x:font><x:extLst><x:ext uri="local"/></x:extLst></x:dxf></dxfs>';

describe('富值数组、辅助属性包、富值样式与网络图片', () => {
    it.each(routes)('独立定位 %s，重复、外部、悬空与冲突目标不选边', (key) => {
        const body = key === 'supportingPropertyBagData' ? spb : '';
        const files = { [`${key}.xml`]: make(key, body), 'second.xml': make(key, body) };
        const direct = edgeFor(key);
        expect(book('', files)[key]()).toBeUndefined();
        const p = book(direct, files);
        expect(p[key]()?.path).toBe(`/custom/${key}.xml`);
        expect(p[key]()).toBe(p[key]());
        const [type, , code] = support[key];
        for (const links of [
            direct + relation(type, 'second.xml', 'duplicate'),
            edgeFor(key, 'missing.xml'),
            relation(type, 'https://example.org', 'external', 'TargetMode="External"'),
        ]) {
            expect(book(links, files)[key]).toThrowError(expect.objectContaining({ code }));
        }
        const fromBag = key === 'richStyles' || key === 'supportingPropertyBagStructure';
        const parent = fromBag ? 'bags.xml' : 'd.xml';
        const host = fromBag
            ? edgeFor('supportingPropertyBagData', parent)
            : relation(dataRel, parent);
        const read = (nested: string, top = direct) =>
            book(host + top, { ...files, [parent]: '<broken' }, { [parent]: nested })[key];
        expect(read(direct)()?.path).toBe(`/custom/${key}.xml`);
        const missing = edgeFor(key, 'missing.xml');
        for (const bad of [missing, direct + relation(type, 'second.xml', 'duplicate')]) {
            expect(read(bad)).toThrowError(expect.objectContaining({ code }));
            expect(read(direct, bad)).toThrowError(expect.objectContaining({ code }));
        }
        expect(read(edgeFor(key, 'second.xml'))).toThrowError(expect.objectContaining({ code }));
        expect(book(direct, { [`${key}.xml`]: '<wrong/>' })[key]).toThrowError(
            expect.objectContaining({ code, path: `/custom/${key}.xml` }),
        );
    });
    it('数组按行列限定值的个数，省略状态、声明计数和索引独立保留', () => {
        const a = auxiliary(
            'richValueArray',
            `<a r="2" c="2"><v>01</v><v t="a">8</v><v t="s">_x0041_</v><v t="e"/></a><a r="1"><v t="r">99</v></a>${ext}`,
        )();
        expect(a?.count).toBe(0);
        expect(a?.a).toStrictEqual([
            {
                r: 2,
                c: 2,
                v: [
                    { t: undefined, value: '01' },
                    { t: 'a', value: '8' },
                    { t: 's', value: 'A' },
                    { t: 'e', value: '' },
                ],
            },
            { r: 1, c: undefined, v: [{ t: 'r', value: '99' }] },
        ]);
        expect(a?.extLst[0]?.node.rawStr()).toContain('urn:vendor');
    });
    it('辅助数组与数据各有计数和扩展，结构键区分大小写', () => {
        const data = auxiliary(
            'supportingPropertyBagData',
            `<spbArrays count="2"><a count="4"><v t="spb">9</v><v>_x0041_</v></a>${ext}</spbArrays><spbData count="1"><spb s="77"><v> 0 </v><v>_x0042_</v></spb>${ext}</spbData>`,
        )();
        expect(data?.spbArrays).toMatchObject({
            count: 2,
            a: [
                {
                    count: 4,
                    v: [
                        { t: 'spb', value: '9' },
                        { t: undefined, value: 'A' },
                    ],
                },
            ],
            extLst: [{ uri: 'item' }],
        });
        expect(data?.spbData).toMatchObject({
            count: 1,
            spb: [{ s: 77, v: [' 0 ', 'B'] }],
            extLst: [{ uri: 'item' }],
        });
        const s = auxiliary(
            'supportingPropertyBagStructure',
            `<s><k n="_x0041_" t="spba"/><k n="a"/></s><s><k n="A"/></s>${ext}`,
        )();
        expect(s?.s[0]?.k).toStrictEqual([
            { n: 'A', t: 'spba' },
            { n: 'a', t: undefined },
        ]);
        expect(s?.extLst[0]?.uri).toBe('item');
    });
    it.each([false, true])('富值样式区分属性名与值编码，DXF 保留自身扩展，Strict=%s', (strict) => {
        const p = auxiliary('richStyles', dxf + definitions + styles, strict)();
        expect(p?.dxfs).toMatchObject({
            count: 1,
            dxf: [{ font: { b: true }, extLst: [{ uri: 'local' }] }],
        });
        expect(p?.richProperties).toEqual([{ n: 'A', t: 'b' }]);
        expect(p?.richStyles).toStrictEqual([
            { dxfid: 9, rpv: [{ i: 8, value: '_x0041_' }] },
            { dxfid: undefined, rpv: [] },
        ]);
        expect(auxiliary('richStyles', '<dxfs/>')()?.dxfs).toStrictEqual({
            count: undefined,
            dxf: [],
        });
    });
    it.each([false, true])(
        '富值样式递归检查命名空间，未知扩展内容保持原样，Strict=%s',
        (strict) => {
            const other = strict ? SPREADSHEET_NS : SPREADSHEET_STRICT_NS;
            const read = (entry: string) =>
                auxiliary(
                    'richStyles',
                    `<dxfs><x:dxf xmlns:y="${other}">${entry}</x:dxf></dxfs>`,
                    strict,
                );
            for (const entry of [
                '<x:font><y:b/></x:font>',
                '<x:fill><y:patternFill patternType="solid"/></x:fill>',
                '<x:border><x:left><y:color rgb="FF000000"/></x:left></x:border>',
                '<x:extLst><y:ext uri="u"/></x:extLst>',
            ]) {
                expect(read(entry), entry).toThrowError(
                    expect.objectContaining({
                        code: 'INVALID_RICH_STYLES',
                        cause: expect.objectContaining({ code: 'INVALID_STYLES' }),
                    }),
                );
            }
            const ok = read('<x:extLst><x:ext uri="u"><y:b/></x:ext></x:extLst>')();
            const unknown = ok?.dxfs?.dxf[0]?.extLst[0];
            expect(unknown?.type === 'unknown' && unknown.node.rawStr()).toContain('<y:b/>');
        },
    );
    it.each([false, true])('网络图片只保留声明的三个关系，Strict=%s', (strict) => {
        const v = auxiliary(
            'richValueWebImage',
            `<webImageSrd>${ref}<moreImagesAddress r:id=""/><blip r:id="r1"/></webImageSrd><webImageSrd><address r:id=" "/></webImageSrd>`,
            strict,
        )();
        expect(v?.webImageSrd).toStrictEqual([
            { address: { rId: 'r1' }, moreImagesAddress: { rId: '' }, blip: { rId: 'r1' } },
            { address: { rId: ' ' }, moreImagesAddress: undefined, blip: undefined },
        ]);
    });
    it('未建模替代位置保留在 XML Tree，不选择分支', () => {
        const a = auxiliary('richValueArray', `<a r="2"><v/>${alt}</a>`)();
        expect(a?.a[0]?.v).toHaveLength(1);
        expect(a?.xmlDocument().root.rawStr()).toContain(alt);
        expect(auxiliary('supportingPropertyBagData', alt)()?.spbData).toBeUndefined();
        expect(
            auxiliary('richValueWebImage', `<webImageSrd>${alt}</webImageSrd>`)()?.webImageSrd[0],
        ).toStrictEqual({ address: undefined, moreImagesAddress: undefined, blip: undefined });
    });
    it.each([
        [
            'richValueArray',
            [
                '<a/>',
                '<a r="1"/>',
                '<a r="1" c="-1"><v/></a>',
                '<a r="1"><v t="spb"/></a>',
                '<a r="2"><v/></a>',
                '<a r="2" c="2"><v/><v/></a>',
                '<a r="0"><v/></a>',
                `<a r="0">${alt}</a>`,
                `<a r="1" c="0">${alt}</a>`,
                '<a r="1"><v><v/></v></a>',
                `${ext}<a r="1"><v/></a>`,
            ],
        ],
        [
            'supportingPropertyBagStructure',
            ['<s/>', '<s><k/></s>', '<s><k n="A"/><k n="_x0041_"/></s>', '<s><k n="b" t="r"/></s>'],
        ],
        [
            'supportingPropertyBagData',
            [
                '',
                spb + spb,
                `${spb}<spbArrays count="0"/>`,
                `${spb}${ext}`,
                '<spbData/>',
                '<spbData count="1"><spb s="1"/></spbData>',
                '<spbData count="1"><spb><v/></spb></spbData>',
                `<spbArrays count="1"><a count="1"><v t="spba"/></a></spbArrays>${spb}`,
            ],
        ],
        [
            'richStyles',
            [
                '<richProperties/>',
                '<richStyles/>',
                '<richStyles><rSty dxfid="-1"/></richStyles>',
                styles + definitions,
                styles + styles,
                definitions.replace(' t="b"', ''),
                definitions.replace('t="b"', 't="d"'),
                styles.replace(' i="8"', ''),
                '<dxfs><dxf/></dxfs>',
                '<dxfs count="-1"/>',
                dxf + dxf,
            ],
        ],
        [
            'richValueWebImage',
            [
                '<webImageSrd/>',
                '<webImageSrd><address/></webImageSrd>',
                `<webImageSrd>${ref}${ref}</webImageSrd>`,
                `<webImageSrd><blip r:id="x"/>${ref}</webImageSrd>`,
                `<webImageSrd>${ref}<blip xmlns:r="${OFFICE_REL_STRICT_NS}" r:id="b"/></webImageSrd>`,
            ],
        ],
    ] as const)('拒绝 %s 自身的结构与词法错误', (key, cases) => {
        for (const body of cases)
            expect(auxiliary(key, body), body).toThrowError(
                expect.objectContaining({ code: support[key][2] }),
            );
    });
    it('富值色标只有替代颜色时保留原始分支，不影响其他色标或宿主', () => {
        const color = '<x:color rgb="FFFFFFFF"/>';
        const branch = alt.replace('<bad/>', color);
        const fill = (first: string) =>
            `<x:fill><x:gradientFill><x:stop position="0">${first}</x:stop><x:stop position="1">${color}</x:stop></x:gradientFill></x:fill>`;
        const read = (first: string) =>
            auxiliary('richStyles', `<dxfs><x:dxf>${fill(first)}</x:dxf></dxfs>`);
        const part = read(branch)();
        expect(part?.dxfs?.dxf[0]?.fill?.gradientFill?.stops.map((s) => s.position)).toEqual([1]);
        expect(part?.xmlDocument().root.rawStr()).toContain(branch);
        expect(read(branch + color)()?.dxfs?.dxf[0]?.fill?.gradientFill?.stops).toHaveLength(2);
        for (const bad of ['', color + branch + color])
            expect(read(bad)).toThrowError(
                expect.objectContaining({ code: 'INVALID_RICH_STYLES' }),
            );
        for (const parent of ['dxfs', 'cfRule'] as const) {
            expect(() =>
                readXml(`<x:dxf xmlns:x="${SPREADSHEET_NS}">${fill(branch)}</x:dxf>`, (r) => {
                    const root = r.readRoot();
                    return readDxf(r, '/test.xml', parent, root.namespace);
                }),
            ).toThrowError(expect.objectContaining({ code: 'INVALID_STYLES' }));
        }
    });
    it('差量格式错误保留原样式错误链，不套用标准样式表的颜色放宽规则', () => {
        for (const entry of [
            '<x:font/><x:font/>',
            '<x:font><x:color rgb="112233"/></x:font>',
            '<font/>',
        ]) {
            expect(auxiliary('richStyles', `<dxfs><x:dxf>${entry}</x:dxf></dxfs>`)).toThrowError(
                expect.objectContaining({
                    code: 'INVALID_RICH_STYLES',
                    cause: expect.objectContaining({ code: 'INVALID_STYLES' }),
                }),
            );
        }
    });
});
