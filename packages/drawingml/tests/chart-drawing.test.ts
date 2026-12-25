import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { drawingTextBodyToPlainText, parseChartDrawingPart } from '../src/index.js';

function parse(content: string, strict = false, root = 'userShapes') {
    const base = strict
        ? 'http://purl.oclc.org/ooxml/drawingml'
        : 'http://schemas.openxmlformats.org/drawingml/2006';
    const pkg = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml"/></Types>',
            ),
            'drawing.xml': strToU8(
                `<c:${root} xmlns:c="${base}/chart" xmlns:d="${base}/chartDrawing" xmlns:a="${base}/main">${content}</c:${root}>`,
            ),
        }),
    );
    const part = pkg.part('/drawing.xml');
    if (!part) throw new Error('Missing drawing');
    return parseChartDrawingPart(part);
}

const from = '<d:from><d:x>1e-1</d:x><d:y>0.1</d:y></d:from>';
const to = '<d:to><d:x>0.4</d:x><d:y>0.2</d:y></d:to>';
const shape = `<d:sp macro="" textlink="A1" fPublished="0">
<d:nvSpPr><d:cNvPr id="2" name="Note"/><d:cNvSpPr txBox="1"/></d:nvSpPr>
<d:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></d:spPr>
<d:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Review total</a:t></a:r></a:p></d:txBody></d:sp>`;
const rel = (body: string) => `<d:relSizeAnchor>${body}</d:relSizeAnchor>`;
describe('图表绘图', () => {
    it.each([false, true])('按顺序读取锚点与文本框，Strict=%s', (strict) => {
        const part = parse(
            `${rel(from + to + shape)}<d:absSizeAnchor>${from}<d:ext cx="0" cy="14000"/><d:pic/></d:absSizeAnchor>`,
            strict,
        );
        expect(part.anchors).toMatchObject([
            {
                type: 'relSizeAnchor',
                from: { x: 0.1, y: 0.1 },
                to: { x: 0.4, y: 0.2 },
                object: {
                    type: 'sp',
                    cNvPr: { id: 2, name: 'Note' },
                    cNvSpPr: { txBox: true },
                    macro: '',
                    textlink: 'A1',
                    fPublished: false,
                    fLocksText: undefined,
                },
            },
            {
                type: 'absSizeAnchor',
                from: { x: 0.1, y: 0.1 },
                ext: { cx: 0, cy: 14000 },
                object: { type: 'pic' },
            },
        ]);
        const first = part.anchors[0];
        if (first?.type !== 'relSizeAnchor') throw new Error('Missing anchor');
        const obj = first.object;
        if (obj?.type !== 'sp' || !obj.txBody) throw new Error('Missing shape text');
        expect(drawingTextBodyToPlainText(obj.txBody)).toBe('Review total');
        expect(part.xmlDocument()).toBe(part.xmlDocument());
        expect(part.xmlDocument().findFirst('pic')).toBeDefined();
    });
    it('区分空绘图与非法根', () => {
        expect(parse('').anchors).toEqual([]);
        expect(() => parse('', false, 'chartSpace')).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART' }),
        );
    });
    it.each([
        from + shape,
        to + from + shape,
        from + to,
        `${from + to + shape}<d:pic/>`,
        `${from + to}<d:sp/>`,
        from.replace('1e-1', '-0.01') + to + shape,
        from + to.replace('0.4', '1.1') + shape,
        from + to.replace('0.4', 'NaN') + shape,
        from + to + shape.replace('fPublished="0"', 'fPublished="no"'),
    ])('拒绝错误锚点或形状 %#', (body) => {
        expect(() => parse(rel(body))).toThrow(
            expect.objectContaining({ code: 'INVALID_CHART', path: '/drawing.xml' }),
        );
    });
});

const alt = (content: string, other = '', requires = 'v v') =>
    `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:v="urn:v"><mc:Choice Requires="${requires}">${content}</mc:Choice>${other}</mc:AlternateContent>`;
it('锚点和对象分别保留全部分支、前缀绑定与空回退', () => {
    const obj = alt(shape, '<mc:Choice Requires="v"><d:pic/></mc:Choice><mc:Fallback/>');
    expect(parse(alt(rel(from + to + obj))).anchors).toMatchObject([
        {
            type: 'alternateContent',
            fallback: undefined,
            choices: [
                {
                    requires: 'v v',
                    requiresNamespaces: ['urn:v', 'urn:v'],
                    anchors: [
                        {
                            object: {
                                type: 'alternateContent',
                                choices: [
                                    { objects: [{ type: 'sp' }] },
                                    { objects: [{ type: 'pic' }] },
                                ],
                                fallback: { objects: [] },
                            },
                        },
                    ],
                },
            ],
        },
    ]);
});
it.each([
    rel(from + to + alt(`${shape}<d:pic/>`)),
    rel(from + to + alt(shape, '<mc:Fallback><d:pic/><d:pic/></mc:Fallback>')),
    alt('', '', 'bad'),
    alt('', '<mc:Fallback/><mc:Fallback/>'),
    rel(from + to + alt(shape, '<mc:Fallback><d:sp/></mc:Fallback>')),
    Array.from({ length: 33 }).reduce<string>((body) => alt(body), ''),
])('拒绝非法兼容分支 %#', (xml) => {
    expect(() => parse(xml)).toThrow(expect.objectContaining({ code: 'INVALID_CHART' }));
});
