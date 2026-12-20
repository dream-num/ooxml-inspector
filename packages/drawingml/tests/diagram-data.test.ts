import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import {
    DRAWINGML_DIAGRAM_NS,
    DRAWINGML_DIAGRAM_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    drawingTextBodyToPlainText,
    parseDiagramDataPart,
} from '../src/index.js';

function parse(content: string, strict = false) {
    const part = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
            ),
            'data.xml': strToU8(
                `<dataModel xmlns="${strict ? DRAWINGML_DIAGRAM_STRICT_NS : DRAWINGML_DIAGRAM_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}">${content}</dataModel>`,
            ),
        }),
    ).part('/data.xml');
    if (!part) throw new Error('缺少图示数据');
    return parseDiagramDataPart(part);
}
const guid = '{2F286137-2531-BC44-A4A5-AEE1B35DE254}';
const cxn = '<cxn modelId="0" srcId="-1" destId="5" srcOrd="0" destOrd="1" presId=""/>';
const ext = '<extLst><a:ext uri="urn:test"><x:v xmlns:x="urn:test"/></a:ext></extLst>';
it.each([false, true])('图示点与连接保留声明、列表及标识符，Strict=%s', (strict) => {
    const part = parse(
        `<ptLst><pt modelId="-1" type="doc" cxnId="0"><prSet phldr="0" custScaleX="${strict ? '75%' : '75000'}" presAssocID="${guid}" custAng="-9" loCatId=""><presLayoutVars><chMax val="-1"/><dir/><animOne val="branch"/></presLayoutVars></prSet><spPr/><t><a:bodyPr/><a:p><a:r><a:t>节点</a:t></a:r></a:p></t>${ext}</pt><pt modelId="0" type="node"/><pt modelId="${guid}"/></ptLst><cxnLst>${cxn}</cxnLst><bg><a:noFill/><a:effectLst/></bg><whole><a:ln/></whole><extLst/>`,
        strict,
    );
    expect(part.ptLst.map((p) => p.modelId)).toEqual([-1, 0, guid]);
    expect(part.ptLst.map((p) => p.type)).toEqual(['doc', 'node', undefined]);
    const first = part.ptLst[0];
    expect(first?.prSet).toMatchObject({
        custScaleX: 75000,
        custAng: -9,
        loCatId: '',
        phldr: false,
        presAssocID: guid,
        presLayoutVars: {
            chMax: { val: -1 },
            dir: { val: undefined },
            animOne: { val: 'branch' },
            animLvl: undefined,
        },
    });
    expect(first?.cxnId).toBe(0);
    expect(first?.spPr).toBeDefined();
    if (!first?.t) throw new Error('缺少图示文字');
    expect(drawingTextBodyToPlainText(first.t)).toBe('节点');
    expect(first.extLst?.[0]?.node.name).toBe('ext');
    expect(part.cxnLst).toMatchObject([
        { modelId: 0, srcId: -1, destId: 5, srcOrd: 0, destOrd: 1, presId: '', type: undefined },
    ]);
    expect(part.bg?.fill).toBeDefined();
    expect(part.bg?.effectLst).toBeDefined();
    expect(part.whole?.ln).toBeDefined();
    expect(part.extLst).toEqual([]);
    expect(part.xmlDocument()).toBe(part.xmlDocument());
    expect(part.diagnostics).toEqual([]);
});
it('保留空列表与省略的区别', () => {
    expect(parse('<ptLst/>')).toMatchObject({ ptLst: [], cxnLst: undefined, extLst: undefined });
    expect(parse('<ptLst/><cxnLst/>').cxnLst).toEqual([]);
});
it('保留 prSet 中的非标准扩展并诊断', () => {
    const model = parse(`<ptLst><pt modelId="1"><prSet>${ext}</prSet></pt></ptLst>`);
    expect(model.ptLst[0]?.prSet?.extLst?.[0]).toMatchObject({
        uri: 'urn:test',
        node: { name: 'ext' },
    });
    expect(model.diagnostics).toMatchObject([
        { code: 'UNEXPECTED_ELEMENT', element: 'extLst', path: '/data.xml' },
    ]);
});
it.each([
    '',
    '<ptLst/><ptLst/>',
    '<bg/><ptLst/>',
    '<ptLst><pt/></ptLst>',
    '<ptLst><pt modelId="0"/><pt modelId="+00"/></ptLst>',
    `<ptLst/><cxnLst>${cxn}${cxn}</cxnLst>`,
    `<ptLst/><cxnLst>${cxn.replace('destOrd="1"', '')}</cxnLst>`,
    '<ptLst><pt modelId="2147483648"/></ptLst>',
    '<ptLst><pt modelId="bad"/></ptLst>',
    '<ptLst><pt modelId="1" type="bad"/></ptLst>',
    '<ptLst><pt modelId="1"><prSet><presLayoutVars><chMax val="-2"/></presLayoutVars></prSet></pt></ptLst>',
    '<ptLst/><whole><a:effectLst/><a:ln/></whole>',
    '<ptLst/><bg><a:noFill/><a:grpFill/></bg>',
    '<ptLst/><extLst><a:ext/></extLst>',
])('拒绝非法图示结构或词法 %s', (xml) => {
    expect(() => parse(xml)).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING', path: '/data.xml' }),
    );
});
it('Strict 自定义比例必须带百分号', () => {
    expect(() =>
        parse('<ptLst><pt modelId="1"><prSet custScaleX="50000"/></pt></ptLst>', true),
    ).toThrowError(expect.objectContaining({ code: 'INVALID_DRAWING' }));
});
