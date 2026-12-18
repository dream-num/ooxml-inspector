import {
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
    DrawingMlError,
} from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import { XmlDocument } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { PRESENTATION_NS, PRESENTATION_STRICT_NS } from '../../../src/common/namespace.js';
import { parseSlidePart } from '../../../src/parts/slide/index.js';

const path = '/slide.xml';
const canvas =
    '<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>';
const master = '<a:masterClrMapping/>';
const mapping = {
    bg1: 'lt1',
    tx1: 'dk1',
    bg2: 'lt2',
    tx2: 'dk2',
    accent1: 'accent6',
    accent2: 'accent5',
    accent3: 'accent4',
    accent4: 'accent3',
    accent5: 'accent2',
    accent6: 'accent1',
    hlink: 'folHlink',
    folHlink: 'hlink',
};
const attributes = Object.entries(mapping).map(([key, value]) => `${key}=" ${value}&#x9;"`);
const slots = attributes.join(' ');
function override(body: string) {
    return `<p:clrMapOvr>${body}</p:clrMapOvr>`;
}
function xml(body: string, attrs = '', strict = false) {
    return `<p:sld xmlns:p="${strict ? PRESENTATION_STRICT_NS : PRESENTATION_NS}" xmlns:a="${strict ? DRAWINGML_MAIN_STRICT_NS : DRAWINGML_MAIN_NS}" xmlns:x="urn:foreign" ${attrs}>${body}</p:sld>`;
}
function parse(source: string) {
    const part = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>',
            ),
            'slide.xml': strToU8(source),
        }),
    ).part(path);
    if (!part) throw new Error('缺少测试幻灯片');
    return parseSlidePart(part);
}

describe('单页幻灯片', () => {
    it('保留省略态，按需从私有字节快照读取并缓存 XML 树', () => {
        const spy = vi.spyOn(XmlDocument, 'parseBytes');
        try {
            const slide = parse(xml(canvas));
            expect(slide).toMatchObject({
                path,
                cSld: { spTree: { children: [] } },
                show: undefined,
                showMasterSp: undefined,
                showMasterPhAnim: undefined,
                clrMapOvr: undefined,
                extLst: [],
                extLstMod: undefined,
            });
            slide.rawPart.bytes().fill(0);
            expect(spy).not.toHaveBeenCalled();
            const doc = slide.xmlDocument();
            expect(doc.root.name).toBe('sld');
            expect(slide.xmlDocument()).toBe(doc);
            expect(spy).toHaveBeenCalledTimes(1);
        } finally {
            spy.mockRestore();
        }
    });
    it('读取布尔属性、母版映射与扩展，跳过外部元素、切换和时间线', () => {
        const slide = parse(
            xml(
                `<a:other/>${canvas}${override('<x:v/><a:masterClrMapping><x:v/></a:masterClrMapping>')}<p:transition><p:fade/></p:transition><p:timing><p:tnLst/></p:timing><p:extLst mod="false"><p:ext uri=" x "><x:v/></p:ext><p:ext uri="y"/></p:extLst>`,
                'show=" 0 " showMasterSp="1" showMasterPhAnim="false"',
            ),
        );
        expect(slide).toMatchObject({
            show: false,
            showMasterSp: true,
            showMasterPhAnim: false,
            clrMapOvr: { type: 'master' },
            extLstMod: false,
            extLst: [{ uri: 'x', type: 'unknown' }, { uri: 'y' }],
        });
        expect(slide.extLst[0]?.node.children()[0]?.namespace).toBe('urn:foreign');
        expect(slide.xmlDocument().findFirst('fade')).toBeDefined();
        expect(slide.xmlDocument().findFirst('tnLst')).toBeDefined();
    });
    it.each([true, false])('按对应命名空间读取全部颜色槽位，Strict=%s', (strict) => {
        const choice = `<a:overrideClrMapping ${slots}><x:other/><a:extLst><a:ext uri="a"/></a:extLst></a:overrideClrMapping>`;
        const slide = parse(
            xml(`${canvas}${override(choice)}<p:extLst mod="1"/>`, 'show="true"', strict),
        );
        expect(slide.clrMapOvr).toEqual({ type: 'override', mapping });
        expect(slide.extLstMod).toBe(true);
        expect(slide.show).toBe(true);
    });
    it('跳过包裹切换动画的根级 mc:AlternateContent 并保留后续根级扩展', () => {
        const mce =
            '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"><mc:Choice Requires="p14"><p:transition spd="med"><p14:vortex/></p:transition></mc:Choice><mc:Fallback><p:transition spd="med"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>';
        const ext =
            '<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" val="12345"/></p:ext></p:extLst>';
        const slide = parse(xml(`${canvas}${override(master)}${mce}${ext}`));
        expect(slide.clrMapOvr).toEqual({ type: 'master' });
        expect(slide.extLst).toHaveLength(1);
        expect(slide.extLst[0]?.uri).toBe('{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}');
        expect(slide.xmlDocument().findFirst('AlternateContent')).toBeDefined();
    });

    const invalid = expect.objectContaining({ name: 'PptxError', code: 'INVALID_SLIDE', path });
    it.each([
        ['错误根名', `<p:sldLayout xmlns:p="${PRESENTATION_NS}"/>`],
        ['错误命名空间', xml(canvas).replace(PRESENTATION_NS, 'urn:wrong')],
        ['缺少画布', xml('')],
        ['画布缺少形状树', xml('<p:cSld/>')],
        ['画布顺序', xml(`<p:transition/>${canvas}`)],
        ['未知元素', xml(`${canvas}<p:bad/>`)],
        ['颜色映射顺序', xml(`${canvas}<p:transition/>${override(master)}`)],
        ['切换顺序', xml(`${canvas}<p:timing/><p:transition/>`)],
        ['时间线顺序', xml(`${canvas}<p:extLst/><p:timing/>`)],
        ['扩展布尔值', xml(`${canvas}<p:extLst mod="yes"/>`)],
        ['扩展缺少 URI', xml(`${canvas}<p:extLst><p:ext/></p:extLst>`)],
        ['扩展列表子元素', xml(`${canvas}<p:extLst><p:bad/></p:extLst>`)],
        ...['show', 'showMasterSp', 'showMasterPhAnim'].map(
            (name) => [name, xml(canvas, `${name}="yes"`)] as const,
        ),
        ...[canvas, override(master), '<p:transition/>', '<p:timing/>', '<p:extLst/>'].map(
            (child) =>
                [
                    `重复${child.slice(0, 14)}`,
                    xml((child === canvas ? '' : canvas) + child + child),
                ] as const,
        ),
    ] as const)('拒绝%s', (_, source) => {
        expect(() => parse(source)).toThrow(invalid);
    });
    it.each([
        '',
        '<x:other/>',
        '<a:bad/>',
        master + master,
        `${master}<a:overrideClrMapping ${slots}/>`,
        '<a:masterClrMapping><a:extLst/></a:masterClrMapping>',
        `<a:masterClrMapping xmlns:a="${DRAWINGML_MAIN_STRICT_NS}"/>`,
        `<a:overrideClrMapping ${slots}><a:bad/></a:overrideClrMapping>`,
        `<a:overrideClrMapping ${slots}><a:extLst/><a:extLst/></a:overrideClrMapping>`,
        `<a:overrideClrMapping ${slots.replace('lt1', 'bg1')}/>`,
        `<a:overrideClrMapping ${slots.replace('lt1', '&#xA0;lt1')}/>`,
        ...attributes.map((attr) => `<a:overrideClrMapping ${slots.replace(attr, '')}/>`),
    ])('拒绝非法颜色映射 #%#', (choice) => {
        expect(() => parse(xml(canvas + override(choice)))).toThrow(invalid);
    });
    it('画布内的 DrawingML 错误保留原始原因', () => {
        expect(() => parse(xml(canvas.replace('id="1"', 'id="-1"')))).toThrow(
            expect.objectContaining({
                code: 'INVALID_SLIDE',
                path,
                cause: expect.any(DrawingMlError),
            }),
        );
    });
});
