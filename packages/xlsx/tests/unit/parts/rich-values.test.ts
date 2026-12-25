import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';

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
