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
