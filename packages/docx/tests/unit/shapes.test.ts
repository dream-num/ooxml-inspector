import { describe, expect, it } from 'vitest';
import { DrawingMlError, type WordGraphic } from '../../src/index.js';
import { readRun } from '../../src/parts/shared/run.js';
import { alternate, group, inline, namespaces, picture, shape, textbox, wne } from '../drawing.js';
import { strictWord, word } from '../package.js';
import { hostError, readShared } from './shared.js';

function graphic(payload: string, strict = false): WordGraphic {
    const xml = `<w:drawing ${namespaces(strict)}>${inline(payload)}</w:drawing>`;
    const [entry] = readShared('r', xml, readRun, strict ? strictWord : word).content;
    const item = entry?.type === 'drawing' && entry.drawing.items[0];
    if (!item || item.type !== 'inline') throw new Error('缺少行内绘图');
    return item.graphic;
}

function ext(prefix: string, uri: string) {
    return `<${prefix}:extLst><a:ext uri="${uri}"><x:data v="42"/></a:ext></${prefix}:extLst>`;
}

const frame = (payload: string) => `<wpg:graphicFrame>
    <wpg:cNvPr id="6" name="F"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="1" y="2"/></wpg:xfrm>
    <a:graphic><a:graphicData uri="urn:frame">${payload}</a:graphicData></a:graphic>
    ${ext('wpg', 'frame')}</wpg:graphicFrame>`;
const linked = '<wps:linkedTxbx id="7" seq="1"/>';
const main2006 = 'http://schemas.openxmlformats.org/drawingml/2006/main';

describe('图形数据的直属载荷', () => {
    const chart = '<c:chart r:id="ch"/>';
    const chartEx = '<cx:chart old:id="ex"/>';

    it('标准图表和扩展图表分别保留关系标识', () => {
        expect(graphic(chart + chartEx, true)).toMatchObject({ chartRId: 'ch', chartExRId: 'ex' });
    });

    it('图片和标准图表可同时声明', () => {
        expect(graphic(picture() + chart)).toMatchObject({
            picture: { blipFill: { blip: { embed: 'im' } } },
            chartRId: 'ch',
        });
    });

    it('形状与组合也可和其他载荷共存', () => {
        expect(graphic(group() + shape() + picture() + chart + chartEx)).toMatchObject({
            group: { items: [] },
            shape: { bodyPr: {} },
            picture: { cNvPr: { id: 2 } },
            chartRId: 'ch',
            chartExRId: 'ex',
        });
    });

    it.each([shape(), group(), chartEx])('拒绝同类载荷重复 %#', (xml) =>
        expect(() => graphic(xml + chart + xml)).toThrowError(hostError),
    );
});

describe('形状与文本框', () => {
    it.each([false, true])('纯几何形状按宿主变体读取样式和文字属性，Strict=%s', (strict) => {
        const xml = `<wps:wsp normalEastAsianFlow="0">
            <wps:cNvSpPr><a:spLocks noMove="1"/></wps:cNvSpPr>
            <wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>
            <wps:style><a:lnRef idx="1"/><a:fillRef idx="2"/><a:effectRef idx="0"/><a:fontRef idx="minor"/></wps:style>
            <wps:bodyPr lIns="2pt" vert="vert" numCol="2"><a:noAutofit/></wps:bodyPr></wps:wsp>`;
        expect(graphic(xml, strict).shape).toMatchObject({
            normalEastAsianFlow: false,
            cNvPr: undefined,
            cNvSpPr: { txBox: undefined, spLocks: { noMove: true } },
            cNvCnPr: undefined,
            spPr: { prstGeom: { prst: 'rect' } },
            style: { fillRef: { idx: 2 }, fontRef: { idx: 'minor' } },
            txbx: undefined,
            linkedTxbx: undefined,
            extLst: undefined,
            bodyPr: { lIns: '2pt', vert: 'vert', numCol: 2 },
        });
    });

    it('Strict 宿主按实际命名空间读取微软形状中的 2006 DrawingML', () => {
        const xml = `<wps:wsp xmlns:d="${main2006}">
            <wps:cNvPr id="2" name="S"><d:hlinkClick old:id="link"/></wps:cNvPr>
            <wps:cNvSpPr><d:spLocks noMove="1"/></wps:cNvSpPr>
            <wps:spPr><d:prstGeom prst="rect"><d:avLst/></d:prstGeom>
                <d:extLst><d:ext uri="props"/></d:extLst></wps:spPr>
            <wps:style><d:lnRef idx="1"/><d:fillRef idx="2"><d:schemeClr val="accent1"/></d:fillRef>
                <d:effectRef idx="0"/><d:fontRef idx="minor"/></wps:style>
            <wps:extLst><d:ext uri="shape"><x:data/></d:ext></wps:extLst>
            <wps:bodyPr><d:normAutofit fontScale="80000"/><d:extLst><d:ext uri="body"/></d:extLst></wps:bodyPr>
        </wps:wsp>`;
        const result = graphic(xml, true).shape;
        expect(result).toMatchObject({
            cNvPr: { hlinkClick: { rId: 'link' } },
            cNvSpPr: { spLocks: { noMove: true } },
            spPr: { prstGeom: { prst: 'rect', avLst: [] }, extLst: [{ uri: 'props' }] },
            style: { fillRef: { idx: 2, color: { val: 'accent1' } }, fontRef: { idx: 'minor' } },
            extLst: [{ uri: 'shape' }],
            bodyPr: { autofit: { fontScale: 80000 }, extLst: [{ uri: 'body' }] },
        });
        expect(result?.extLst?.[0]?.node.namespace).toBe(main2006);
    });

    it('两套命名空间共用几何与扩展列表的基数限制', () => {
        const withProps = (children: string) =>
            shape().replace(
                '<wps:spPr/>',
                `<wps:spPr xmlns:d="${main2006}">${children}</wps:spPr>`,
            );
        const duplicate = '<a:prstGeom prst="rect"/><d:prstGeom prst="ellipse"/>';
        expect(() => graphic(withProps(duplicate), true)).toThrowError(hostError);
        expect(() => graphic(withProps('<d:extLst/><a:extLst/>'), true)).toThrowError(hostError);
    });

    it('连接符保留端点声明', () => {
        const xml = shape().replace(
            '<wps:cNvSpPr/>',
            '<wps:cNvCnPr><a:stCxn id="5" idx="2"/></wps:cNvCnPr>',
        );
        expect(graphic(xml).shape).toMatchObject({
            cNvSpPr: undefined,
            cNvCnPr: { stCxn: { id: 5, idx: 2 } },
        });
    });

    it('首框复用段落、表格、修订与块级内容控件，不插入末段', () => {
        const blocks = `<w:p><w:r><w:t>A</w:t></w:r></w:p>
            <w:ins w:id="2" w:author="甲"><w:r><w:t>增</w:t></w:r></w:ins>
            <w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>
            <w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>`;
        const xml = shape(textbox(blocks)).replace('<wps:cNvSpPr/>', '<wps:cNvSpPr txBox="1"/>');
        expect(graphic(xml).shape).toMatchObject({
            cNvSpPr: { txBox: true },
            txbx: {
                id: undefined,
                blocks: [
                    {
                        type: 'paragraph',
                        paragraph: { content: [{ run: { content: [{ text: 'A' }] } }] },
                    },
                    { type: 'ins', id: '2', content: [{ run: { content: [{ text: '增' }] } }] },
                    { type: 'sdt', sdtContent: [{ type: 'paragraph' }] },
                    {
                        type: 'table',
                        table: { rows: [{ cells: [{ blocks: [{ type: 'paragraph' }] }] }] },
                    },
                ],
            },
        });
    });

    it('区分省略、空容器与两种内容容器依次出现', () => {
        expect(graphic(shape('<wps:txbx/>')).shape?.txbx).toMatchObject({
            txbxContent: [],
            blocks: [],
        });
        expect(
            graphic(shape('<wps:txbx id="0"><w:txbxContent/></wps:txbx>')).shape?.txbx,
        ).toMatchObject({
            id: 0,
            txbxContent: [{ namespace: word, blockCount: 0 }],
            blocks: [],
        });
        expect(
            graphic(
                shape(
                    '<wps:txbx><w:txbxContent/><wne:txbxContent><w:p/></wne:txbxContent></wps:txbx>',
                ),
            ).shape?.txbx,
        ).toMatchObject({
            txbxContent: [
                { namespace: word, blockCount: 0 },
                { namespace: wne, blockCount: 1 },
            ],
            blocks: [{ type: 'paragraph' }],
        });
    });

    it('保留首框、后续框与各自的扩展，不配对或重编号', () => {
        const first = shape(
            `${ext('wps', 'shape')}<wps:txbx id="7"><w:txbxContent/>${ext('wps', 'first')}</wps:txbx>`,
        ).replace('<wps:bodyPr/>', `<wps:bodyPr>${ext('a', 'body')}</wps:bodyPr>`);
        const result = graphic(first).shape;
        expect(result?.txbx?.id).toBe(7);
        const next = graphic(
            shape(`<wps:linkedTxbx id="7" seq="1">${ext('wps', 'next')}</wps:linkedTxbx>`),
        ).shape;
        expect(next).toMatchObject({ txbx: undefined, linkedTxbx: { id: 7, seq: 1 } });
        const entries = [
            result?.extLst,
            result?.txbx?.extLst,
            result?.bodyPr.extLst,
            next?.linkedTxbx?.extLst,
        ];
        expect(entries.map((list) => list?.[0]?.uri)).toEqual(['shape', 'first', 'body', 'next']);
        for (const list of entries) expect(list?.[0]?.node.rawStr()).toContain('<x:data v="42"/>');
        expect(
            graphic(shape('<wps:linkedTxbx id="65535" seq="0"><wps:extLst/></wps:linkedTxbx>'))
                .shape?.linkedTxbx,
        ).toEqual({ id: 65535, seq: 0, extLst: [] });
    });

    it.each([
        shape().replace('<wps:bodyPr/>', ''),
        shape().replace('<wps:spPr/>', ''),
        shape().replace('<wps:cNvSpPr/>', ''),
        shape().replace('<wps:spPr/>', '<wps:cNvCnPr/><wps:spPr/>'),
        shape('<wps:spPr/>'),
        shape('<wps:bodyPr/>'),
        shape(textbox('') + linked),
        shape(linked + textbox('')),
        shape(linked.repeat(2)),
        shape(`${textbox('')}<wps:extLst/>`),
        shape('<wps:extLst/><wps:extLst/>'),
        shape('<wps:txbx id="-1"/>'),
        shape('<wps:txbx id="65536"/>'),
        shape('<wps:linkedTxbx id="7"/>'),
        shape('<wps:linkedTxbx seq="1"/>'),
        shape('<wps:linkedTxbx id="2" seq="65536"/>'),
        shape('<wps:linkedTxbx id="2" seq="1.5"/>'),
        shape('<wps:linkedTxbx id="2" seq="1"><w:txbxContent/></wps:linkedTxbx>'),
        shape('<wps:txbx><wne:txbxContent/><w:txbxContent/></wps:txbx>'),
        shape('<wps:txbx><w:txbxContent/><wne:txbxContent/><wne:txbxContent/></wps:txbx>'),
        shape(textbox('<w:sectPr/>')),
        shape(textbox('<w:r/>')),
        shape(textbox('<w:drawing/>')),
    ])('拒绝缺项、顺序、词法、块位置和互斥错误 %#', (xml) =>
        expect(() => graphic(xml)).toThrowError(hostError),
    );

    it('跨文本框继续累计表格和兼容分支的深度', () => {
        const table = (content: string) =>
            `<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>${content}</w:tc></w:tr></w:tbl>`;
        const nested = (blocks: string) =>
            shape(
                textbox(
                    `<w:p><w:r><w:drawing>${inline(shape(textbox(blocks)))}</w:drawing></w:r></w:p>`,
                ),
            );
        let tables = '<w:p/>';
        let branches = '<w:t/>';
        for (let i = 0; i < 32; i++) {
            tables = table(tables);
            branches = alternate(branches);
        }
        const inside = shape(textbox(tables));
        const outside = table(`<w:p><w:r><w:drawing>${inline(inside)}</w:drawing></w:r></w:p>`);
        expect(() => graphic(shape(textbox(outside)))).toThrowError(/Table nesting exceeds 32/);
        const payload = nested(`<w:p><w:r>${branches}</w:r></w:p>`);
        const xml = `<w:drawing ${namespaces()}>${alternate(inline(payload))}</w:drawing>`;
        expect(() => readShared('r', xml, readRun)).toThrowError(
            /AlternateContent nesting exceeds 32/,
        );
    });

    it.each([false, true])('标准 wp 组合中的形状要求内容容器，Strict=%s', (strict) => {
        const standard = group(shape(textbox('<w:p/>')))
            .replaceAll('wpg:', 'wp:')
            .replaceAll('wps:', 'wp:')
            .replaceAll('w:txbxContent', 'wp:txbxContent');
        expect(graphic(standard, strict).group?.items[0]).toMatchObject({
            type: 'shape',
            shape: { txbx: { blocks: [{ type: 'paragraph' }] } },
        });
        expect(() =>
            graphic(standard.replace('<wp:txbxContent><w:p/></wp:txbxContent>', ''), strict),
        ).toThrowError(hostError);
    });

    it('绘图经文本框和控件递归，外层计为第一层', () => {
        const wrap = (xml: string) =>
            shape(
                textbox(
                    `<w:sdt><w:sdtContent><w:p><w:r><w:drawing>${inline(xml)}</w:drawing></w:r></w:p></w:sdtContent></w:sdt>`,
                ),
            );
        let xml = shape();
        for (let i = 1; i < 32; i++) xml = wrap(xml);
        expect(graphic(xml).shape?.txbx?.blocks).toHaveLength(1);
        expect(() => graphic(wrap(xml))).toThrowError(/Drawing nesting exceeds 32/);
    });
});

describe('组合与图形框', () => {
    it('Strict 宿主保留微软组合内 2006 DrawingML 的变换与各层扩展', () => {
        const xml = `<wpg:wgp xmlns:a="${main2006}">
            <wpg:cNvPr id="3" name="G">${ext('a', 'name')}</wpg:cNvPr>
            <wpg:cNvGrpSpPr><a:grpSpLocks noUngrp="1"/></wpg:cNvGrpSpPr>
            <wpg:grpSpPr><a:xfrm><a:chOff x="3" y="4"/><a:chExt cx="5" cy="6"/></a:xfrm>
                ${ext('a', 'props')}</wpg:grpSpPr>
            ${frame('<c:chart r:id="ch"/>')}${ext('wpg', 'group')}</wpg:wgp>`;
        expect(graphic(xml, true).group).toMatchObject({
            cNvPr: { extLst: [{ uri: 'name' }] },
            cNvGrpSpPr: { grpSpLocks: { noUngrp: true } },
            grpSpPr: {
                xfrm: { chOff: { x: 3, y: 4 }, chExt: { cx: 5, cy: 6 } },
                extLst: [{ uri: 'props' }],
            },
            items: [
                {
                    graphicFrame: {
                        xfrm: { off: { x: 1, y: 2 } },
                        graphic: { chartRId: 'ch' },
                        extLst: [{ uri: 'frame' }],
                    },
                },
            ],
            extLst: [{ uri: 'group' }],
        });
    });

    it.each([false, true])('保留组坐标、成员原序、组内图片与框内图表，Strict=%s', (strict) => {
        const nested = group(shape() + picture(), 'grpSp').replace(
            '<wpg:cNvGrpSpPr/>',
            '<wpg:cNvPr id="3" name="G"/><wpg:cNvGrpSpPr/>',
        );
        const member = shape().replace(
            '<wps:cNvSpPr/>',
            '<wps:cNvPr id="2" name="S"/><wps:cNvSpPr/>',
        );
        const xml = group(
            member + nested + frame('<c:chart r:id="ch"/>') + ext('wpg', 'group'),
        ).replace(
            '<wpg:grpSpPr/>',
            `<wpg:grpSpPr><a:xfrm><a:chOff x="3" y="4"/><a:chExt cx="5" cy="6"/></a:xfrm>${ext('a', 'props')}</wpg:grpSpPr>`,
        );
        expect(graphic(xml, strict).group).toMatchObject({
            cNvPr: undefined,
            grpSpPr: {
                extLst: [{ type: 'unknown', uri: 'props' }],
                xfrm: { chOff: { x: 3, y: 4 }, chExt: { cx: 5, cy: 6 } },
            },
            items: [
                { type: 'shape', shape: { cNvPr: { id: 2, name: 'S' } } },
                {
                    type: 'group',
                    group: {
                        cNvPr: { id: 3 },
                        items: [
                            { type: 'shape' },
                            { type: 'picture', picture: { blipFill: { blip: { embed: 'im' } } } },
                        ],
                    },
                },
                {
                    type: 'graphicFrame',
                    graphicFrame: {
                        cNvPr: { id: 6 },
                        xfrm: { off: { x: 1, y: 2 } },
                        graphic: { chartRId: 'ch' },
                        extLst: [{ uri: 'frame' }],
                    },
                },
            ],
            extLst: [{ type: 'unknown', uri: 'group' }],
        });
    });

    it('组合最多 32 层，图形框与文本框不能重置组合深度', () => {
        let nested = '';
        for (let i = 1; i < 32; i++) nested = group(nested, 'grpSp');
        expect(graphic(group(nested + nested)).group?.items).toHaveLength(2);
        expect(() => graphic(group(group(nested, 'grpSp')))).toThrowError(
            /Group nesting exceeds 32/,
        );
        expect(() => graphic(group(frame(group(nested))))).toThrowError(/Group nesting exceeds 32/);
        const inside = shape(
            textbox(`<w:p><w:r><w:drawing>${inline(group(nested))}</w:drawing></w:r></w:p>`),
        );
        expect(() => graphic(group(inside))).toThrowError(/Group nesting exceeds 32/);
    });

    it.each([
        group().replace('<wpg:cNvGrpSpPr/>', ''),
        group().replace('<wpg:grpSpPr/>', ''),
        group(group()),
        group(`<wpg:extLst/>${shape()}`),
        group('<wpg:grpSpPr/>'),
        group(
            frame('').replace('<wpg:xfrm>', '<wpg:other>').replace('</wpg:xfrm>', '</wpg:other>'),
        ),
        group(frame('').replace('<wpg:cNvFrPr/>', '')),
        group('<wpg:graphicFrame/>'),
    ])('拒绝组合或图形框的结构错误 %#', (xml) =>
        expect(() => graphic(xml)).toThrowError(hostError),
    );

    it.each([
        shape('<wps:style/>'),
        shape().replace('bodyPr', 'bodyPr numCol="17"'),
        shape().replace('cNvSpPr', 'cNvSpPr txBox="on"'),
        shape('<wps:extLst><a:ext/></wps:extLst>'),
        group().replace('<wpg:grpSpPr/>', '<wpg:grpSpPr><a:xfrm rot="bad"/></wpg:grpSpPr>'),
        group(shape().replace('spPr/>', 'spPr><a:xfrm rot="bad"/></wps:spPr>')),
    ])('DrawingML 错误保留页眉路径与原始原因 %#', (xml) => {
        expect(() => graphic(xml)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_HEADER',
                path: '/word/header2.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
});
