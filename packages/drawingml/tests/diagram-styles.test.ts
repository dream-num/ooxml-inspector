import { openPackage } from '@ooxml-inspector/opc';
import { strToU8, zipSync } from 'fflate';
import { expect, it } from 'vitest';
import {
    DRAWINGML_DIAGRAM_NS,
    DRAWINGML_DIAGRAM_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    parseDiagramColorsPart,
    parseDiagramQuickStylePart,
} from '../src/index.js';

function part(root: string, content: string, strict = false) {
    const entry = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
            ),
            'style.xml': strToU8(
                `<${root} uniqueId="" xmlns="${strict ? DRAWINGML_DIAGRAM_STRICT_NS : DRAWINGML_DIAGRAM_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}">${content}</${root}>`,
            ),
        }),
    ).part('/style.xml');
    if (!entry) throw new Error('缺少图示定义');
    return entry;
}
const meta =
    '<title val=""/><title lang="" val="B"/><desc val="说明"/><catLst><cat type="accent1" pri="0"/></catLst>';
const ext = '<extLst><a:ext uri="urn:test"><x:v xmlns:x="urn:test"/></a:ext></extLst>';
it.each([false, true])('配色保留重复标签、原色与变换、空列表，Strict=%s', (strict) => {
    const data = parseDiagramColorsPart(
        part(
            'colorsDef',
            `${meta}<styleLbl name="node"><fillClrLst hueDir="ccw" meth="cycle"><a:schemeClr val="accent1"><a:shade val="50%"/></a:schemeClr><a:srgbClr val="abcdef"/></fillClrLst><txLinClrLst/>${ext}</styleLbl><styleLbl name="node"/><extLst/>`,
            strict,
        ),
    );
    expect(data.title).toStrictEqual([
        { val: '', lang: undefined },
        { val: 'B', lang: '' },
    ]);
    expect(data.catLst).toEqual([{ type: 'accent1', pri: 0 }]);
    expect(data.styleLbl.map((x) => x.name)).toEqual(['node', 'node']);
    expect(data.styleLbl[0]?.fillClrLst).toMatchObject({
        meth: 'cycle',
        hueDir: 'ccw',
        colors: [
            { type: 'schemeClr', val: 'accent1', transforms: [{ type: 'shade', val: 50000 }] },
            { type: 'srgbClr' },
        ],
    });
    expect(data.styleLbl[0]?.txLinClrLst).toStrictEqual({
        meth: undefined,
        hueDir: undefined,
        colors: [],
    });
    expect(data.styleLbl[0]?.linClrLst).toBeUndefined();
    expect(data.styleLbl[0]?.extLst?.[0]?.node.name).toBe('ext');
    expect(data.extLst).toEqual([]);
    expect(data.xmlDocument()).toBe(data.xmlDocument());
    expect(parseDiagramColorsPart(part('colorsDef', '', strict)).styleLbl).toEqual([]);
});
it.each([false, true])('快速样式保留三维、平面与空文字属性，Strict=%s', (strict) => {
    const data = parseDiagramQuickStylePart(
        part(
            'styleDef',
            `${meta}<styleLbl name=""><sp3d/><txPr><a:flatTx z="0"/></txPr><extLst/></styleLbl><styleLbl name=""><txPr><a:sp3d extrusionH="10"/></txPr></styleLbl><styleLbl name="empty"><txPr/></styleLbl>${ext}`,
            strict,
        ),
    );
    expect(data.uniqueId).toBe('');
    expect(data.minVer).toBeUndefined();
    expect(data.styleLbl[0]?.txPr?.flatTx).toEqual({ z: 0 });
    expect(data.styleLbl[1]?.txPr?.sp3d?.extrusionH).toBe(10);
    expect(data.styleLbl[2]?.txPr).toStrictEqual({ sp3d: undefined, flatTx: undefined });
    expect(data.extLst?.[0]?.uri).toBe('urn:test');
});
it.each([
    '<title/>',
    '<desc val=""/><title val=""/>',
    '<catLst><cat type="x" pri="-1"/></catLst>',
    '<catLst/><catLst/>',
    '<styleLbl/>',
    '<styleLbl name=""><fillClrLst hueDir="right"/></styleLbl>',
    '<styleLbl name=""><linClrLst/><fillClrLst/></styleLbl>',
    '<styleLbl name=""><txFillClrLst><a:ln/></txFillClrLst></styleLbl>',
])('拒绝非法颜色定义 %s', (xml) => {
    expect(() => parseDiagramColorsPart(part('colorsDef', xml))).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING' }),
    );
});
it.each([
    '',
    '<styleLbl name=""><txPr><a:flatTx/><a:sp3d/></txPr></styleLbl>',
    '<styleLbl name=""><style/></styleLbl>',
    '<styleLbl name=""/><scene3d/>',
    '<styleLbl name=""><txPr><sp3d/></txPr></styleLbl>',
])('拒绝非法快速样式 %s', (xml) => {
    expect(() => parseDiagramQuickStylePart(part('styleDef', xml))).toThrowError(
        expect.objectContaining({ code: 'INVALID_DRAWING' }),
    );
});
