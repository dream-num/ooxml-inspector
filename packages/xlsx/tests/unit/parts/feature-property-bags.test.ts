import { readXml } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_NS,
    SPREADSHEET_STRICT_NS,
} from '../../../src/common/namespace.js';
import { openWorkbook } from '../../../src/index.js';
import { readDxf } from '../../../src/parts/styles/dxfs.js';

const ns = 'http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag';
const edgeType = 'http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag';
const xf = '{c7286773-470a-42a8-94c5-96b5cb345126}';
const dxf = '{0417FA29-78FA-4A13-93AC-8FF0FAFDF519}';
const error = 'INVALID_FEATURE_PROPERTY_BAGS';
const edge = (target = 'feature.xml', id = 'fp', mode = '') =>
    `<Relationship Id="${id}" Type="${edgeType}" Target="${target}" ${mode}/>`;
const ext = (uri: string, child: string) => `<ext uri="${uri}">${child}</ext>`;
const xfRef = ext(xf, '<p:xfComplement i="0"/>');
const dxfRef = ext(dxf, '<p:DXFComplement i="3"/>');
const styles = (a = xfRef, b = dxfRef) =>
    `<cellStyleXfs><xf><extLst>${xfRef}</extLst></xf></cellStyleXfs><cellXfs><xf><extLst>${a}</extLst></xf></cellXfs><dxfs><dxf><extLst>${b}</extLst></dxf></dxfs>`;
const bag = (body = '', type = 'other') => `<bag type="${type}">${body}</bag>`;
const unknown = '<extLst><x:ext uri="custom"><v:payload/></x:ext></extLst>';
function book(
    body = '',
    opts: { strict?: boolean; rels?: string; attrs?: string; style?: string; root?: string } = {},
) {
    const x = opts.strict ? SPREADSHEET_STRICT_NS : SPREADSHEET_NS;
    const rel = opts.strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const rels = (data: string) =>
        strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${data}</Relationships>`,
        );
    return openWorkbook(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
            ),
            '_rels/.rels': rels(
                `<Relationship Id="w" Type="${rel}/officeDocument" Target="b.xml"/>`,
            ),
            'b.xml': strToU8(
                `<workbook xmlns="${x}" xmlns:r="${rel}"><sheets><sheet name="A" sheetId="1" r:id="sheet"/></sheets></workbook>`,
            ),
            '_rels/b.xml.rels': rels(
                `<Relationship Id="sheet" Type="${rel}/worksheet" Target="s.xml"/><Relationship Id="styles" Type="${rel}/styles" Target="styles.xml"/>${opts.rels ?? edge()}`,
            ),
            's.xml': strToU8(`<worksheet xmlns="${x}"><sheetData/></worksheet>`),
            'styles.xml': strToU8(
                `<styleSheet xmlns="${x}" xmlns:p="${ns}">${opts.style ?? styles()}</styleSheet>`,
            ),
            'feature.xml': strToU8(
                opts.root ??
                    `<FeaturePropertyBags xmlns="${ns}" xmlns:x="${x}" xmlns:v="urn:unknown" xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" ${opts.attrs ?? ''}>${body}</FeaturePropertyBags>`,
            ),
        }),
    ).parts;
}
it.each([false, true])('保留混合数组、同名属性、扩展和计数。Strict=%s', (strict) => {
    const alt = '<m:AlternateContent><m:Fallback/></m:AlternateContent>';
    const body = `<bagExt>${unknown}</bagExt><bagExt/><bag type="T" att="" extRef="X" bagExtId="0"><i k="x"> +000123456789012345678901234567890 </i><s k="x">_x0041_</s><a k="list"><i>-000</i><b>1</b><d>INF</d><bagId>33</bagId><s/><rel>rId1</rel></a><b k="">false</b><d k="val">1.2E-2</d><rel k="ref">rId2</rel><bagId k="other">0</bagId><a k="empty"/>${alt}</bag>${unknown}`;
    const parts = book(body, { strict, attrs: 'count="0"' });
    const data = parts.featurePropertyBags();
    expect(data?.count).toBe(0);
    expect(data?.bags[0]).toEqual({
        type: 'T',
        att: '',
        extRef: 'X',
        bagExtId: 0,
        properties: [
            { k: 'x', type: 'i', value: '123456789012345678901234567890' },
            { k: 'x', type: 's', value: '_x0041_' },
            {
                k: 'list',
                type: 'a',
                items: [
                    { type: 'i', value: '0' },
                    { type: 'b', value: true },
                    { type: 'd', value: Number.POSITIVE_INFINITY },
                    { type: 'bagId', value: 33 },
                    { type: 's', value: '' },
                    { type: 'rel', value: 'rId1' },
                ],
            },
            { k: '', type: 'b', value: false },
            { k: 'val', type: 'd', value: 0.012 },
            { k: 'ref', type: 'rel', value: 'rId2' },
            { k: 'other', type: 'bagId', value: 0 },
            { k: 'empty', type: 'a', items: [] },
        ],
    });
    expect(data?.bagExts).toMatchObject([{ extLst: [{ uri: 'custom' }] }, { extLst: [] }]);
    expect(data?.extLst[0]?.node.rawStr()).toContain('<v:payload/>');
    expect(data?.xmlDocument().root.rawStr()).toContain(alt);
    expect(data?.xmlDocument()).toBe(data?.xmlDocument());
    expect(parts.featurePropertyBags()).toBe(data);
    const s = parts.styles();
    expect(s?.cellStyleXfs[0]?.extLst[0]?.type).toBe('unknown');
    expect(s?.cellXfs[0]?.extLst).toEqual([{ type: 'xfComplement', uri: xf, i: 0 }]);
    expect(s?.dxfs[0]?.extLst).toEqual([{ type: 'DXFComplement', uri: dxf, i: 3 }]);
});
it('校验已知键的类型，不追踪引用，不补复选框默认值', () => {
    const a = '<a k="MappedFeaturePropertyBags"><bagId>2</bagId><bagId>2</bagId></a>';
    const body =
        bag('', 'Checkbox') +
        bag('<bagId k="CellControl">0</bagId>', 'XFControls') +
        bag('<bagId k="XFControls">1</bagId>', 'XFComplement') +
        bag(a, 'XFComplements') +
        bag(a, 'DXFComplements') +
        bag('<i k="default">-4</i>', 'Checkbox');
    const p = book(body).featurePropertyBags();
    expect(p?.count).toBeUndefined();
    expect(p?.bags.map((b) => b.type)).toEqual([
        'Checkbox',
        'XFControls',
        'XFComplement',
        'XFComplements',
        'DXFComplements',
        'Checkbox',
    ]);
    expect(p?.bags[0]?.properties).toEqual([]);
    expect(p?.bags[5]?.properties[0]).toEqual({ type: 'i', k: 'default', value: '-4' });
    expect(p?.bags[4]?.properties[0]).toMatchObject({ items: [{ value: 2 }, { value: 2 }] });
});
it('不根据路径猜测，空集合独立于缺失关系，样式不要求有目标属性包', () => {
    for (const rels of ['', edge().replace('FeaturePropertyBag', 'featurePropertyBag')]) {
        const p = book('', { rels });
        expect(p.featurePropertyBags()).toBeUndefined();
        expect(p.styles()?.cellXfs[0]?.extLst[0]?.type).toBe('xfComplement');
    }
    expect(book().featurePropertyBags()?.bags).toEqual([]);
});
it.each([
    edge() + edge('feature.xml', 'second'),
    edge('missing.xml'),
    edge('https://example.org/', 'ext', 'TargetMode="External"'),
])('关系损坏只在下钻时失败并可重试 %#', (rels) => {
    const p = book('', { rels });
    expect(p.styles()).toBeDefined();
    const errors: unknown[] = [];
    for (let i = 0; i < 2; i++)
        try {
            p.featurePropertyBags();
        } catch (e) {
            errors.push(e);
        }
    expect(errors).toHaveLength(2);
    expect(errors[0]).toMatchObject({ code: error });
    expect(errors[1]).not.toBe(errors[0]);
});
it.each([
    '<bag/>',
    '<bag type="a" bagExtId="4294967296"/>',
    `${bag()}<bagExt/>`,
    unknown + bag(),
    unknown + unknown,
    '<bagExt><bad/></bagExt>',
    '<x:bag/>',
    bag('<b>0</b>'),
    bag('<d k="x">bad</d>'),
    bag('<b k="x">yes</b>'),
    bag('<i k="x">1.0</i>'),
    bag('<i k="x"/>'),
    bag('<bagId k="x">-1</bagId>'),
    bag('<bagId k="x">&#160;0</bagId>'),
    bag('<s k="x"><v:child/></s>'),
    bag('<a k="x"><a/></a>'),
    bag('<a k="x"><bagId>1.0</bagId></a>'),
    bag('<extra k="x"/>'),
    bag('', 'XFControls'),
    bag('', 'XFComplement'),
    bag('<b k="default">0</b>', 'Checkbox'),
    bag('<a k="MappedFeaturePropertyBags"/>', 'XFComplements'),
    bag('<a k="MappedFeaturePropertyBags"><s/></a>', 'DXFComplements'),
    `<bagExt>${unknown}</bagExt>${unknown.replace('<x:ext ', `<x:ext xmlns:x="${SPREADSHEET_STRICT_NS}" `)}`,
])('拒绝属性包的结构和词法错误 %#', (body) => {
    const p = book(body);
    expect(p.styles()).toBeDefined();
    expect(p.featurePropertyBags).toThrowError(
        expect.objectContaining({ code: error, path: '/feature.xml' }),
    );
});
it('校验根元素与可选计数', () => {
    for (const opts of [
        { root: '<FeaturePropertyBags/>' },
        { root: `<bag xmlns="${ns}"/>` },
        { attrs: 'count="-1"' },
    ])
        expect(book('', opts).featurePropertyBags).toThrowError(
            expect.objectContaining({ code: error }),
        );
});
it('扩展 URI 仅在对应宿主生效', () => {
    const s = book('', {
        style: styles(dxfRef + ext('unknown', '<p:xfComplement/>'), xfRef),
    }).styles();
    expect(s?.cellXfs[0]?.extLst.map((e) => e.type)).toEqual(['unknown', 'unknown']);
    expect(s?.dxfs[0]?.extLst[0]?.type).toBe('unknown');
});
it.each([
    styles(ext(xf, '')),
    styles(ext(xf, '<p:xfComplement/>')),
    styles(ext(xf, '<xfComplement i="0"/>')),
    styles(ext(xf, '<p:xfComplement i="0"/><p:xfComplement i="0"/>')),
    styles(ext(xf, '<p:xfComplement i="0"><bad/></p:xfComplement>')),
    styles(xfRef, ext(dxf, '<p:dxfComplement i="0"/>')),
    styles(xfRef, ext(dxf, '<p:DXFComplement i="-1"/>')),
])('已知格式扩展错误归样式部件 %#', (style) => {
    const p = book('', { style });
    expect(p.featurePropertyBags()?.bags).toEqual([]);
    expect(p.styles).toThrowError(
        expect.objectContaining({ code: 'INVALID_STYLES', path: '/styles.xml' }),
    );
});
it('不把替代分支内的键或数组项误判为缺失，直接声明仍需满足类型约束', () => {
    const alt = (value: string) =>
        `<m:AlternateContent><m:Choice Requires="v">${value}</m:Choice><m:Fallback/></m:AlternateContent>`;
    const key = alt('<bagId k="CellControl">0</bagId>');
    const item = alt('<bagId>2</bagId>');
    const mapped = (body: string) =>
        bag(`<a k="MappedFeaturePropertyBags">${body}</a>`, 'XFComplements');
    const part = book(bag(key, 'XFControls') + mapped(item)).featurePropertyBags();
    expect(part?.bags[0]?.properties).toEqual([]);
    expect(part?.bags[1]?.properties[0]).toMatchObject({ items: [] });
    expect(part?.xmlDocument().root.rawStr()).toContain(key);
    expect(part?.xmlDocument().root.rawStr()).toContain(item);
    for (const body of [mapped(`${item}<s/>`), bag(`${key}<i k="CellControl">0</i>`, 'XFControls')])
        expect(book(body).featurePropertyBags).toThrowError(
            expect.objectContaining({ code: error }),
        );
});
it.each([xf, dxf])('样式映射只在替代分支中出现时留给 XML Tree，后续扩展照常读取 %s', (uri) => {
    const name = uri === xf ? 'xfComplement' : 'DXFComplement';
    const alt = `<m:AlternateContent xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006"><m:Choice Requires="p"><p:${name} i="2"/></m:Choice><m:Fallback/></m:AlternateContent>`;
    const entries = ext(uri, alt) + ext('other', '');
    const s = book('', { style: uri === xf ? styles(entries) : styles(xfRef, entries) }).styles();
    expect((uri === xf ? s?.cellXfs[0] : s?.dxfs[0])?.extLst).toMatchObject([
        { type: 'unknown', uri: 'other' },
    ]);
    expect(s?.xmlDocument().root.rawStr()).toContain(alt);
});
it('只有属性键值对声明 k，数组项不接受 k', () => {
    expect(book(bag('<a k="v"><i k="extra">1</i></a>')).featurePropertyBags).toThrowError(
        expect.objectContaining({ code: error }),
    );
});
it.each(['-1', '0', '1', '2', '3'])('保留 Checkbox 显式整数 default=%s', (value) => {
    const data = book(bag(`<i k="default">${value}</i>`, 'Checkbox')).featurePropertyBags();
    expect(data?.bags[0]?.properties).toEqual([{ type: 'i', k: 'default', value }]);
});
it.each(['cfRule', 'namedSheetView'] as const)(
    '内联格式不解析样式表专属的 DXF 映射，宿主为 %s',
    (host) => {
        const inlineNs =
            host === 'cfRule'
                ? 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
                : 'http://schemas.microsoft.com/office/spreadsheetml/2019/namedsheetviews';
        const xml = `<v:dxf xmlns:v="${inlineNs}" xmlns="${SPREADSHEET_NS}" xmlns:p="${ns}"><extLst>${ext(dxf, '<p:DXFComplement/>')}</extLst></v:dxf>`;
        const entry = readXml(xml, (r) => {
            r.readRoot();
            return readDxf(r, '/inline.xml', host, host === 'cfRule' ? SPREADSHEET_NS : undefined);
        }).extLst[0];
        expect(entry?.type).toBe('unknown');
        if (entry?.type === 'unknown') expect(entry.node.rawStr()).toContain('<p:DXFComplement/>');
    },
);
