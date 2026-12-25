import { describe, expect, it } from 'vitest';
import { DrawingMlError } from '../../src/index.js';
import { readRun } from '../../src/parts/shared/run.js';
import { alternate, anchor, docPr, extent, inline, namespaces, picture } from '../drawing.js';
import { strictWord, word } from '../package.js';
import { hostError, readShared } from './shared.js';

function run(xml: string, strict = false) {
    return readShared('r', xml, readRun, strict ? strictWord : word).content;
}
function items(xml: string, strict = false) {
    const [entry] = run(`<w:drawing ${namespaces(strict)}>${xml}</w:drawing>`, strict);
    if (entry?.type !== 'drawing') throw new Error('缺少绘图');
    return entry.drawing.items;
}
const effect = '<wp:effectExtent l="-2" t="0" r="0.1mm" b="3"/>';
const polygon =
    '<wp:wrapPolygon edited="1"><wp:start x="0" y="0"/><wp:lineTo x="1" y="2"/><wp:lineTo x="2" y="1"/></wp:wrapPolygon>';

describe('共享绘图读取器', () => {
    it.each([false, true])('按宿主变体读取图片、图表和扩展图表，Strict=%s', (strict) => {
        const first = inline(picture())
            .replace('<wp:inline>', '<wp:inline distT="0" distB="1" distL="2" distR="3">')
            .replace(
                docPr,
                `${effect}${docPr}<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="true"/></wp:cNvGraphicFramePr>`,
            );
        expect(
            items(
                first +
                    anchor(undefined, '<c:chart r:id="ch"/>') +
                    inline('<cx:chart old:id="ex"/>'),
                strict,
            ),
        ).toMatchObject([
            {
                type: 'inline',
                distT: 0,
                distB: 1,
                distL: 2,
                distR: 3,
                extent: { cx: 914400, cy: 0 },
                effectExtent: { l: -2, t: 0, r: '0.1mm', b: 3 },
                docPr: { id: 1, name: 'D' },
                cNvGraphicFramePr: { graphicFrameLocks: { noChangeAspect: true } },
                graphic: {
                    uri: 'urn:test',
                    picture: {
                        cNvPr: { id: 2, name: 'P' },
                        cNvPicPr: { picLocks: { noCrop: true } },
                        blipFill: { blip: { embed: 'im' } },
                        spPr: { xfrm: { off: { x: -1, y: 2 }, ext: { cx: 3, cy: 4 } } },
                    },
                },
            },
            {
                type: 'anchor',
                simplePos: undefined,
                simplePosPoint: { x: '-1pt', y: 3 },
                positionH: { relativeFrom: 'column', align: 'left' },
                positionV: { relativeFrom: 'paragraph', posOffset: -2147483648 },
                wrap: { type: 'wrapNone' },
                relativeHeight: 4294967295,
                behindDoc: false,
                locked: false,
                hidden: undefined,
                layoutInCell: true,
                allowOverlap: true,
                graphic: { chartRId: 'ch' },
            },
            {
                type: 'inline',
                distL: undefined,
                effectExtent: undefined,
                cNvGraphicFramePr: undefined,
                graphic: { chartExRId: 'ex' },
            },
        ]);
    });
    it('区分两层效果范围与间距，保留简单定位开关、水平偏移与垂直对齐', () => {
        const xml = anchor(
            `<wp:wrapSquare distT="4" distR="5" wrapText="bothSides">${effect}</wp:wrapSquare>`,
        )
            .replace('relativeHeight=', 'simplePos="1" hidden="0" distT="6" relativeHeight=')
            .replace('<wp:align>left</wp:align>', '<wp:posOffset>+2147483647</wp:posOffset>')
            .replace('<wp:posOffset>-2147483648</wp:posOffset>', '<wp:align> bottom </wp:align>')
            .replace(extent, extent + effect.replace('-2', '9'));
        expect(items(xml)[0]).toMatchObject({
            simplePos: true,
            hidden: false,
            distT: 6,
            positionH: { posOffset: 2147483647 },
            positionV: { align: 'bottom' },
            effectExtent: { l: 9 },
            wrap: {
                type: 'wrapSquare',
                wrapText: 'bothSides',
                distT: 4,
                distR: 5,
                effectExtent: { l: -2 },
            },
        });
    });
    it('上下环绕保留间距与效果范围', () => {
        expect(
            items(anchor(`<wp:wrapTopAndBottom distB="42">${effect}</wp:wrapTopAndBottom>`))[0],
        ).toMatchObject({
            wrap: { type: 'wrapTopAndBottom', distT: undefined, distB: 42, effectExtent: { b: 3 } },
        });
    });
    it.each(['wrapTight', 'wrapThrough'])('%s 按序保留环绕多边形', (type) => {
        expect(
            items(anchor(`<wp:${type} distL="5" wrapText="largest">${polygon}</wp:${type}>`))[0],
        ).toMatchObject({
            wrap: {
                type,
                distL: 5,
                wrapText: 'largest',
                wrapPolygon: {
                    edited: true,
                    start: { x: 0, y: 0 },
                    lineTo: [
                        { x: 1, y: 2 },
                        { x: 2, y: 1 },
                    ],
                },
            },
        });
    });
    it('空绘图与未知载荷不提升后代', () => {
        expect(items('')).toEqual([]);
        expect(items(inline('<wp14:other><pic:pic/></wp14:other>'))[0]).toMatchObject({
            graphic: { uri: 'urn:test', picture: undefined },
        });
    });
    it.each([
        inline().replace(extent, ''),
        inline().replace(docPr, ''),
        inline().replace(extent, extent + extent),
        inline().replace(docPr, docPr + effect),
        inline().replace(' uri="urn:test"', ''),
        inline().replace('<wp:inline>', '<wp:inline distT="-1">'),
        inline().replace(/<a:graphic>.*<\/a:graphic>/, ''),
        inline().replace(/<a:graphicData.*<\/a:graphicData>/, ''),
        inline('<c:chart/>'),
        inline('<cx:chart r:id=" "/>'),
        inline('<c:chart r:id="c"/>'.repeat(2)),
        inline(picture().repeat(2)),
        inline(picture().replace('<pic:cNvPr id="2" name="P"/>', '')),
        inline(picture().replace(/<pic:spPr>.*<\/pic:spPr>/, '')),
        anchor().replace('locked="false"', ''),
        anchor().replace('="false"', '="off"'),
        anchor().replace('4294967295', '4294967296'),
        anchor().replace('<wp:simplePos x="-1pt" y="3"/>', ''),
        anchor().replace('column', 'line'),
        anchor().replace('paragraph', 'character'),
        anchor().replace('>left<', '>top<'),
        anchor().replace('-2147483648', '-2147483649'),
        anchor().replace('<wp:align>left</wp:align>', ''),
        anchor().replace('</wp:align>', '</wp:align><wp:posOffset>1</wp:posOffset>'),
        anchor(''),
        anchor('<wp:wrapNone/><wp:wrapNone/>'),
        anchor('<wp:wrapSquare/>'),
        anchor('<wp:wrapSquare wrapText="bad"/>'),
        anchor('<wp:wrapTight wrapText="left"/>'),
        anchor(
            `<wp:wrapThrough wrapText="right">${polygon.replace('<wp:lineTo x="2" y="1"/>', '')}</wp:wrapThrough>`,
        ),
        '<w:drawing/>',
        alternate(inline(), '<wp:anchor/>'),
    ])('拒绝结构或词法错误 %#', (xml) => expect(() => items(xml)).toThrowError(hostError));
    it.each([inline('<cx:chart r:id="ex"/>'), inline('<c:chart old:id="ch"/>')])(
        'Strict 区分标准与扩展关系属性 %#',
        (xml) => expect(() => items(xml, true)).toThrowError(hostError),
    );
    it.each([
        inline().replace('cx="914400"', 'cx="-1"'),
        inline().replace(' id="1"', ''),
        inline(picture().replace('noCrop="1"', 'noCrop="on"')),
    ])('下层错误附页眉路径和原因 %#', (xml) => {
        expect(() => items(xml)).toThrowError(
            expect.objectContaining({
                code: 'INVALID_HEADER',
                path: '/word/header2.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
});

describe('对象位置的兼容分支', () => {
    it('保留原文、局部绑定、多个选择项及文本回退，区分空回退与省略', () => {
        const xml = `<mc:AlternateContent><mc:Choice Requires=" w  u " xmlns:u="urn:u"><w:drawing ${namespaces()}>${alternate(inline(), '')}</w:drawing></mc:Choice><mc:Choice Requires="w"/><mc:Fallback><w:t>文本</w:t></mc:Fallback></mc:AlternateContent>`;
        expect(run(xml + alternate(''))).toMatchObject([
            {
                type: 'alternateContent',
                alternateContent: {
                    choices: [
                        {
                            requires: ' w  u ',
                            requiresNamespaces: [word, 'urn:u'],
                            content: [
                                {
                                    type: 'drawing',
                                    drawing: {
                                        items: [
                                            {
                                                type: 'alternateContent',
                                                choices: [
                                                    {
                                                        requires: 'w',
                                                        requiresNamespaces: [word],
                                                        items: [{ type: 'inline' }],
                                                    },
                                                ],
                                                fallback: { items: [] },
                                            },
                                        ],
                                    },
                                },
                            ],
                        },
                        { requires: 'w', content: [] },
                    ],
                    fallback: { content: [{ type: 'text', text: '文本' }] },
                },
            },
            { type: 'alternateContent', alternateContent: { fallback: undefined } },
        ]);
    });
    it.each([
        '',
        '<mc:Choice/>',
        '<mc:Choice Requires=" "/>',
        '<mc:Choice Requires="bad"/>',
        '<mc:Choice Requires="xmlns"/>',
        '<mc:Fallback/>',
        '<mc:Choice Requires="w"/><mc:Fallback/><mc:Choice Requires="w"/>',
        '<mc:Choice Requires="w"/><mc:Fallback/><mc:Fallback/>',
        '<mc:Choice mc:Requires="w"/>',
    ])('两处均拒绝非法分支 %#', (body) => {
        const xml = `<mc:AlternateContent>${body}</mc:AlternateContent>`;
        expect(() => run(xml)).toThrowError(hostError);
        expect(() => items(xml)).toThrowError(hostError);
    });
    it('片段分支需要完整绘图包装', () => {
        expect(() => run(alternate(`<wp:inline ${namespaces()}/>`))).toThrowError(hostError);
    });

    it('允许内容前的属性兼容分支并拒绝内容后的属性分支', () => {
        expect(
            run(`${alternate('<w:rPr><w:b/></w:rPr>', '<w:rPr/>')}<w:t>Text</w:t>`),
        ).toHaveLength(2);
        expect(run(`${alternate('')}<w:rPr/>`)).toHaveLength(1);
        expect(() => run(`<w:t>A</w:t>${alternate('<w:rPr/>')}`)).toThrowError(hostError);
        expect(() => run(`${alternate('<w:rPr/><w:rPr/>')}`)).toThrowError(hostError);
    });

    it('允许 wp:positionH / wp:positionV 内通过 mc:AlternateContent 声明定位', () => {
        const mcePos = `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"><mc:Choice Requires="wp14"><wp:posOffset>127000</wp:posOffset></mc:Choice><mc:Fallback><wp:posOffset>0</wp:posOffset></mc:Fallback></mc:AlternateContent>`;
        const xml = `<wp:anchor ${namespaces()} relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column">${mcePos}</wp:positionH><wp:positionV relativeFrom="paragraph">${mcePos}</wp:positionV><wp:extent cx="1" cy="2"/><wp:wrapNone/><wp:docPr id="1" name="D"/><a:graphic><a:graphicData uri="urn:other"/></a:graphic></wp:anchor>`;
        const [item] = items(xml);
        expect(item).toMatchObject({
            type: 'anchor',
            positionH: { relativeFrom: 'column', align: undefined, posOffset: undefined },
            positionV: { relativeFrom: 'paragraph', align: undefined, posOffset: undefined },
        });
    });
    it.each([0, 16, 32])('两处合计限制为 32 层，片段内 %i 层', (outer) => {
        function nest(xml: string, count: number) {
            let result = xml;
            for (let i = 0; i < count; i++) result = alternate('', result);
            return result;
        }
        const valid = nest(
            `<w:drawing ${namespaces()}>${nest(inline(), 32 - outer)}</w:drawing>`,
            outer,
        );
        expect(run(valid + valid)).toHaveLength(2);
        expect(() => run(alternate(valid))).toThrowError(hostError);
    });
});
