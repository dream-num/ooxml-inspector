import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, parseDiagramDrawingPart } from '../src/index.js';

const dsp = 'http://schemas.microsoft.com/office/drawing/2008/diagram';
const group = '<nvGrpSpPr><cNvPr id="0" name=""/><cNvGrpSpPr/></nvGrpSpPr><grpSpPr/>';
const shape = '<nvSpPr><cNvPr id="0" name=""/><cNvSpPr/></nvSpPr><spPr><a:xfrm rot="20"/></spPr>';
const ext = '<extLst><a:ext uri="urn:test"><x:v xmlns:x="urn:test"/></a:ext></extLst>';
function parse(body: string) {
    const part = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
            ),
            'drawing.xml': strToU8(
                `<drawing xmlns="${dsp}" xmlns:a="${DRAWINGML_MAIN_NS}">${body}</drawing>`,
            ),
        }),
    ).part('/drawing.xml');
    if (!part) throw new Error('缺少图示绘图');
    return parseDiagramDrawingPart(part);
}
it('缓存形状与组合按出现顺序保留，图形和文字使用各自变换', () => {
    const part = parse(
        `<spTree>${group}<sp modelId="0">${shape}<txBody><a:bodyPr/><a:p/></txBody><txXfrm rot="0"/>${ext}</sp><grpSp>${group}<sp modelId="-1">${shape}</sp>${ext}</grpSp><sp modelId="2">${shape}</sp><extLst/></spTree>`,
    );
    expect(part.spTree.children).toMatchObject([
        {
            type: 'sp',
            modelId: 0,
            cNvPr: { id: 0 },
            spPr: { xfrm: { rot: 20 } },
            txXfrm: { rot: 0 },
            extLst: [{ uri: 'urn:test' }],
        },
        { type: 'grpSp', children: [{ modelId: -1 }], extLst: [{ node: { name: 'ext' } }] },
        { type: 'sp', modelId: 2, txXfrm: undefined, extLst: undefined },
    ]);
    expect(part.spTree.extLst).toEqual([]);
    expect(part.xmlDocument()).toBe(part.xmlDocument());
});
it.each([
    '',
    '<spTree/>',
    `<spTree>${group}<sp>${shape}</sp></spTree>`,
    `<spTree>${group}<sp modelId="x">${shape}</sp></spTree>`,
    `<spTree>${group}<sp modelId="0"><spPr/></sp></spTree>`,
    `<spTree>${group}${ext}<grpSp>${group}</grpSp></spTree>`,
    `<spTree>${group}<sp modelId="1">${shape}<txXfrm/><txXfrm/></sp></spTree>`,
    `<spTree>${group}<a:sp/></spTree>`,
])('拒绝缓存结构错误 %s', (body) => {
    expect(() => parse(body)).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING', path: '/drawing.xml' }),
    );
});
it('限制组合递归深度', () => {
    const nested = (n: number) =>
        `<spTree>${group}${(`<grpSp>${group}`).repeat(n)}${'</grpSp>'.repeat(n)}</spTree>`;
    expect(parse(nested(32)).spTree.children).toHaveLength(1);
    expect(() => parse(nested(33))).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING' }),
    );
});

const mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
function alternate(body: string) {
    return `<mc:AlternateContent xmlns:mc="${mc}" xmlns:x="urn:custom">${body}</mc:AlternateContent>`;
}
it('按原序保留组合中的兼容分支、命名空间绑定和空回退', () => {
    const item = `<sp modelId="42">${shape}</sp>`;
    const inner = alternate('<mc:Choice Requires="x"/>');
    const wrapper = alternate(
        `<mc:Choice Requires=" x ">${item}</mc:Choice><mc:Choice Requires="x" xmlns:x="urn:other">${inner}</mc:Choice><mc:Fallback/>`,
    );
    const result = parse(`<spTree>${group}${item}${wrapper}${item}</spTree>`);
    expect(result.spTree.children).toMatchObject([
        { type: 'sp' },
        {
            type: 'alternateContent',
            choices: [
                { requires: ' x ', requiresNamespaces: ['urn:custom'], objects: [{ modelId: 42 }] },
                {
                    requiresNamespaces: ['urn:other'],
                    objects: [{ type: 'alternateContent', fallback: undefined }],
                },
            ],
            fallback: { objects: [] },
        },
        { type: 'sp' },
    ]);
});
it.each([
    '',
    '<mc:Choice/>',
    '<mc:Choice Requires="missing"/>',
    '<mc:Fallback/>',
    '<mc:Choice Requires="x"/><mc:Fallback><sp/></mc:Fallback>',
    '<mc:Choice Requires="x" xml:lang="zh"/>',
])('拒绝无效兼容包装和无效分支载荷 %s', (body) => {
    expect(() => parse(`<spTree>${group}${alternate(body)}</spTree>`)).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING' }),
    );
});

it('组合与兼容包装共用深度预算', () => {
    const wrapped = alternate('<mc:Choice Requires="x"/>');
    const tree = (n: number) =>
        `<spTree>${group}${(`<grpSp>${group}`).repeat(n)}${wrapped}${'</grpSp>'.repeat(n)}</spTree>`;
    expect(parse(tree(31)).spTree.children).toHaveLength(1);
    expect(() => parse(tree(32))).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING' }),
    );
});
