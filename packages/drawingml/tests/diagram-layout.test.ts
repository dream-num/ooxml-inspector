import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../src/common/namespace.js';
import {
    DRAWINGML_DIAGRAM_NS,
    DRAWINGML_DIAGRAM_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    parseDiagramLayoutPart,
} from '../src/index.js';

function parse(content: string, strict = false) {
    const part = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
            ),
            'layout.xml': strToU8(
                `<layoutDef xmlns="${strict ? DRAWINGML_DIAGRAM_STRICT_NS : DRAWINGML_DIAGRAM_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}" xmlns:r="${strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS}" defStyle="">${content}</layoutDef>`,
            ),
        }),
    ).part('/layout.xml');
    if (!part) throw new Error('缺少布局定义');
    return parseDiagramLayoutPart(part);
}
const ext = '<extLst><a:ext uri="urn:test"><x:v xmlns:x="urn:test"/></a:ext></extLst>';
const cond = '<if func="var" arg="dir" op="equ" val="norm"/>';
it.each([false, true])('保留布局节点的交错声明、重复参数和嵌入数据，Strict=%s', (strict) => {
    const part = parse(
        `<sampData useDef="0"><dataModel><ptLst><pt modelId="0"/></ptLst></dataModel></sampData><clrData/><layoutNode name="" chOrder="b"><varLst><dir/></varLst><alg type="snake" rev="0"><param type="grDir" val="tL"/><param type="grDir" val=" "/>${ext}</alg><shape type="conn" r:blip="" hideGeom="false" rot="-1.5"><adjLst><adj idx="1" val="1E-2"/></adjLst></shape>${ext}<presOf axis="ch  desOrSelf" st="-1 2" cnt="" hideLastTrans="true 0" ptType="node all"/><alg type="sp"/></layoutNode><extLst/>`,
        strict,
    );
    expect(part.defStyle).toBe('');
    expect(part.sampData).toMatchObject({ useDef: false, dataModel: { ptLst: [{ modelId: 0 }] } });
    expect(part.styleData).toBeUndefined();
    expect(part.clrData).toStrictEqual({ useDef: undefined, dataModel: undefined });
    expect(part.layoutNode.children).toMatchObject([
        { kind: 'varLst', dir: { val: undefined } },
        {
            kind: 'alg',
            type: 'snake',
            rev: 0,
            param: [{ val: 'tL' }, { val: ' ' }],
            extLst: [{ uri: 'urn:test' }],
        },
        {
            kind: 'shape',
            type: 'conn',
            blip: '',
            hideGeom: false,
            rot: -1.5,
            adjLst: [{ idx: 1, val: 0.01 }],
        },
        { kind: 'extLst', extLst: [{ node: { name: 'ext' } }] },
        {
            kind: 'presOf',
            axis: ['ch', 'desOrSelf'],
            st: [-1, 2],
            cnt: [],
            hideLastTrans: [true, false],
            ptType: ['node', 'all'],
            step: undefined,
        },
        { kind: 'alg', param: [], rev: undefined },
    ]);
    expect(part.extLst).toEqual([]);
    expect(part.xmlDocument()).toBe(part.xmlDocument());
});
it('保留条件、循环、约束和规则，不填充默认值', () => {
    const node = parse(
        `<layoutNode><forEach ref="x" axis="self"><choose>${cond}<if func="cnt" op="gt" val="1"><layoutNode/></if><else/></choose></forEach><constrLst><constr type="w" for="ch" refForName="" refType="h" op="equ" fact=".3"/></constrLst><ruleLst><rule type="h" val="INF" max="-INF" fact="NaN"/><rule type="w"/></ruleLst></layoutNode>`,
    ).layoutNode;
    expect(node.children).toMatchObject([
        {
            kind: 'forEach',
            ref: 'x',
            children: [
                {
                    kind: 'choose',
                    if: [
                        { arg: 'dir', val: 'norm' },
                        { val: '1', children: [{ kind: 'layoutNode' }] },
                    ],
                    else: { children: [] },
                },
            ],
        },
        {
            kind: 'constrLst',
            constr: [{ type: 'w', for: 'ch', refForName: '', refType: 'h', op: 'equ', fact: 0.3 }],
        },
        { kind: 'ruleLst', rule: [{ val: 'INF', max: '-INF', fact: 'NaN' }, { fact: undefined }] },
    ]);
});
it.each([
    '<choose/>',
    '<choose><else/></choose>',
    `<choose>${cond}<else/>${cond}</choose>`,
    '<choose><if func="var" op="equ" val="bad"/></choose>',
    '<forEach><varLst/></forEach>',
    '<presOf cnt="-1"/>',
    '<presOf axis="ch fake"/>',
    '<forEach hideLastTrans="yes"/>',
    '<alg/>',
    '<alg type="sp"><param type="grDir"/></alg>',
    '<shape type="bogus"/>',
    '<shape><adjLst><adj idx="0" val="1"/></adjLst></shape>',
    '<ruleLst><rule type="h" val="0x1"/></ruleLst>',
    '<constrLst><constr/></constrLst>',
    '<unknown/>',
])('拒绝非法布局声明 %s', (xml) => {
    expect(() => parse(`<layoutNode>${xml}</layoutNode>`)).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING', path: '/layout.xml' }),
    );
});
it.each([
    '',
    '<layoutNode/><layoutNode/>',
    '<layoutNode/><sampData/>',
    '<styleData><dataModel/></styleData><layoutNode/>',
])('校验根与示例数据结构 %s', (xml) => {
    expect(() => parse(xml)).toThrowError(expect.objectContaining({ code: 'INVALID_DRAWING' }));
});
it('嵌套布局与循环共享深度限制', () => {
    const nested = (n: number) =>
        `<layoutNode>${'<forEach>'.repeat(n)}${'</forEach>'.repeat(n)}</layoutNode>`;
    expect(parse(nested(31)).layoutNode.children).toHaveLength(1);
    expect(() => parse(nested(32))).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING' }),
    );
});

const numberingUri = '{4F341089-5ED1-44EC-B178-C955D00A3D55}';
const styleUri = '{68A01E43-0DF5-4B5B-8FA6-DAF915123BFB}';
const shapeUri = '{B698B0E9-8C71-41B9-8309-B3DCBF30829C}';
function entry(uri: string, body: string) {
    return `<a:ext xmlns:n="http://schemas.microsoft.com/office/drawing/2016/11/diagram" xmlns:s="http://schemas.microsoft.com/office/drawing/2016/12/diagram" uri="${uri}">${body}</a:ext>`;
}
function numbering(content: string) {
    return entry(numberingUri, `<n:autoBuNodeInfoLst>${content}</n:autoBuNodeInfoLst>`);
}
function level(bullet: string) {
    return `<n:autoBuNodeInfo lvl="1" ptType="sibTrans"><n:buPr prefix="" leadZeros="0">${bullet}</n:buPr></n:autoBuNodeInfo>`;
}
const listStyle = entry(
    styleUri.toLowerCase(),
    '<s:lstStyle><a:lvl1pPr><a:defRPr b="1"/></a:lvl1pPr></s:lstStyle>',
);
const shapeStyle = entry(shapeUri, '<s:spPr><a:noFill/></s:spPr>');

it('在布局根和形状上分别识别格式，保留顺序、重复项和未知扩展', () => {
    const part = parse(
        `<layoutNode><shape><extLst>${shapeStyle + listStyle}</extLst></shape></layoutNode><extLst>${listStyle + shapeStyle + numbering('') + listStyle}</extLst>`,
    );
    expect(part.extLst).toMatchObject([
        {
            type: 'lstStyle',
            uri: styleUri.toLowerCase(),
            lstStyle: { lvl1pPr: { defRPr: { b: true } } },
        },
        { type: 'unknown', uri: shapeUri },
        { type: 'autoBuNodeInfoLst', autoBuNodeInfo: [] },
        { type: 'lstStyle' },
    ]);
    const shape = part.layoutNode.children[0];
    if (shape?.kind !== 'shape') throw new Error('缺少布局形状');
    expect(shape.extLst).toMatchObject([
        { type: 'spPr', spPr: { fill: { type: 'noFill' } } },
        { type: 'unknown', uri: styleUri.toLowerCase() },
    ]);
});
it('Strict 的布局扩展保留完整原始节点', () => {
    const part = parse(
        `<layoutNode><shape><extLst>${shapeStyle}</extLst></shape></layoutNode><extLst>${listStyle + numbering('')}</extLst>`,
        true,
    );
    expect(part.extLst?.map((e) => e.type)).toEqual(['unknown', 'unknown']);
    const shape = part.layoutNode.children[0];
    if (shape?.kind !== 'shape') throw new Error('缺少布局形状');
    expect(shape.extLst?.[0]).toMatchObject({ type: 'unknown', node: expect.anything() });
});
it('保留同层编号、过渡类型、显式空前缀与四种项目符号', () => {
    const items = `${level('<a:buAutoNum type="arabicPlain" startAt="3"/>')}<n:autoBuNodeInfo lvl="1" ptType="parTrans"><n:buPr><a:buNone/></n:buPr></n:autoBuNodeInfo>${level('<a:buChar char="★"/>')}${level('<a:buBlip><a:blip r:embed="pic"/></a:buBlip>')}`;
    const part = parse(`<layoutNode/><extLst>${numbering(items)}</extLst>`);
    expect(part.extLst).toMatchObject([
        {
            type: 'autoBuNodeInfoLst',
            autoBuNodeInfo: [
                {
                    lvl: 1,
                    ptType: 'sibTrans',
                    buPr: {
                        prefix: '',
                        leadZeros: false,
                        bullet: { type: 'buAutoNum', autoNumType: 'arabicPlain', startAt: 3 },
                    },
                },
                {
                    lvl: 1,
                    ptType: 'parTrans',
                    buPr: { prefix: undefined, leadZeros: undefined, bullet: { type: 'buNone' } },
                },
                { buPr: { bullet: { type: 'buChar', char: '★' } } },
                { buPr: { bullet: { type: 'buBlip', blip: { embed: 'pic' } } } },
            ],
        },
    ]);
});
const oneLevel = level('<a:buNone/>');
it.each([
    entry(styleUri, ''),
    entry(styleUri, '<s:lstStyle/><s:lstStyle/>'),
    entry(styleUri, '<a:lstStyle/>'),
    entry(numberingUri, '<s:autoBuNodeInfoLst/>'),
    numbering('<n:buPr/>'),
    numbering(oneLevel.replace('lvl="1"', '')),
    numbering(oneLevel.replace('lvl="1"', 'lvl="-1"')),
    numbering(oneLevel.replace('ptType="sibTrans"', '')),
    numbering(oneLevel.replace('sibTrans', 'node')),
    numbering(oneLevel.replace('leadZeros="0"', 'leadZeros="2"')),
    numbering('<n:autoBuNodeInfo lvl="0" ptType="parTrans"/>'),
    numbering(level('')),
    numbering(level('<a:buChar/>')),
    numbering(level('<a:buNone/><a:buNone/>')),
    numbering(level('<a:buAutoNum type="x"/>')),
    numbering(level('<a:buBlip/>')),
    numbering(level('<n:buNone/>')),
])('拒绝错误的布局根扩展 %#', (payload) => {
    expect(() => parse(`<layoutNode/><extLst>${payload}</extLst>`)).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING', path: '/layout.xml' }),
    );
});
it('拒绝错误命名空间的布局形状扩展', () => {
    expect(() =>
        parse(
            `<layoutNode><shape><extLst>${entry(shapeUri, '<a:spPr/>')}</extLst></shape></layoutNode>`,
        ),
    ).toThrowError(expect.objectContaining({ code: 'INVALID_DRAWING', path: '/layout.xml' }));
});
