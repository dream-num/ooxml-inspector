import { readXml } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import {
    drawingTextBodyToPlainText,
    readDrawingTextBody,
    readDrawingTextListStyle,
} from '../src/main/text-body.js';

describe.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])('文本列表样式 %s', (ns) => {
    function read(children: string) {
        return readXml(
            `<c:rich xmlns:c="urn:chart" xmlns:a="${ns}" xmlns:x="urn:external">${children}</c:rich>`,
            (r) => {
                r.readRoot();
                return readDrawingTextBody(r, ns, 'INVALID_CHART', '/chart.xml');
            },
        );
    }

    function readStyle(children: string) {
        return readXml(
            `<p:defaultTextStyle xmlns:p="urn:host" xmlns:a="${ns}">${children}</p:defaultTextStyle>`,
            (r) =>
                readDrawingTextListStyle(
                    r,
                    r.readRoot(),
                    ns,
                    'INVALID_DRAWING',
                    '/presentation.xml',
                ),
        );
    }

    it('直接读取宿主元素中的默认段落、级别与扩展', () => {
        expect(
            readStyle(
                '<a:defPPr algn="l"/><a:lvl9pPr marL="100"/><a:extLst><a:ext uri="x"><p:v/></a:ext></a:extLst>',
            ),
        ).toMatchObject({
            defPPr: { algn: 'l' },
            lvl9pPr: { marL: 100 },
            extLst: [{ uri: 'x' }],
        });
    });

    it('拒绝宿主元素中逆序的段落级别', () => {
        expect(() => readStyle('<a:lvl2pPr/><a:lvl1pPr/>')).toThrow(
            expect.objectContaining({ code: 'INVALID_DRAWING', path: '/presentation.xml' }),
        );
    });

    it('区分省略、空列表样式与空的级别声明', () => {
        expect(read('<a:bodyPr/><a:p/>').lstStyle).toBeUndefined();
        expect(read('<a:bodyPr/><a:lstStyle/><a:p/>').lstStyle).toMatchObject({
            defPPr: undefined,
            lvl4pPr: undefined,
            extLst: [],
        });
        expect(
            read('<a:bodyPr/><a:lstStyle><a:lvl4pPr/></a:lstStyle><a:p/>').lstStyle?.lvl4pPr,
        ).toMatchObject({
            algn: undefined,
            lvl: undefined,
            extLst: [],
        });
    });

    it('同名外来元素不占级别，列表和段落各自保留格式与扩展', () => {
        const body = read(`<a:bodyPr/><x:lstStyle/><a:lstStyle>
            <a:defPPr algn="r"><a:buNone/></a:defPPr>
            <x:lvl2pPr><a:lvl1pPr/></x:lvl2pPr>
            <a:lvl3pPr lvl="7" rtl="1"><a:buAutoNum type="arabicPeriod" startAt="3"/>
                <a:defRPr sz="1400"><a:latin typeface="Arial"/></a:defRPr>
                <a:extLst><a:ext uri="level"><x:item/></a:ext></a:extLst>
            </a:lvl3pPr>
            <a:extLst><a:ext uri="list"><x:item/></a:ext></a:extLst>
        </a:lstStyle>
        <a:p><a:pPr lvl="2"/><a:r><a:t>Text</a:t></a:r></a:p>`);
        expect(body.lstStyle).toMatchObject({
            defPPr: { algn: 'r', bullet: { type: 'buNone' } },
            lvl1pPr: undefined,
            lvl2pPr: undefined,
            lvl3pPr: {
                lvl: 7,
                rtl: true,
                bullet: { type: 'buAutoNum', autoNumType: 'arabicPeriod', startAt: 3 },
                defRPr: { sz: 1400, latin: { typeface: 'Arial' } },
                extLst: [{ uri: 'level', type: 'unknown' }],
            },
            extLst: [{ uri: 'list', type: 'unknown', node: { name: 'ext' } }],
        });
        expect(body.paragraphs[0]?.pPr).toMatchObject({
            lvl: 2,
            algn: undefined,
            bullet: undefined,
            defRPr: undefined,
        });
        expect(drawingTextBodyToPlainText(body)).toBe('Text');
    });

    it('九个级别均按名称保留', () => {
        const levels = Array.from({ length: 9 }, (_, i) => `<a:lvl${i + 1}pPr lvl="${i}"/>`).join(
            '',
        );
        const { lstStyle } = read(`<a:bodyPr/><a:lstStyle>${levels}</a:lstStyle><a:p/>`);
        for (let i = 0; i < 9; i++) expect(lstStyle).toHaveProperty(`lvl${i + 1}pPr.lvl`, i);
    });

    const invalid = expect.objectContaining({
        name: 'DrawingMlError',
        code: 'INVALID_CHART',
        path: '/chart.xml',
    });
    it.each([
        '<a:lvl0pPr/>',
        '<a:lvl10pPr/>',
        '<a:lvl01pPr/>',
        '<a:pPr/>',
        '<a:defPPr/><a:defPPr/>',
        '<a:lvl3pPr/><a:lvl3pPr/>',
        '<a:lvl9pPr/><a:lvl1pPr/>',
        '<a:lvl2pPr/><a:defPPr/>',
        '<a:extLst/><a:lvl4pPr/>',
        '<a:extLst/><a:extLst/>',
        '<a:extLst><a:ext/></a:extLst>',
        '<a:defPPr><a:buChar/></a:defPPr>',
        '<a:lvl2pPr><a:buNone/><a:buChar char="*"/></a:lvl2pPr>',
    ])('拒绝不合法的列表声明 %s', (xml) => {
        expect(() => read(`<a:bodyPr/><a:lstStyle>${xml}</a:lstStyle><a:p/>`)).toThrowError(
            invalid,
        );
    });

    it.each([
        ['defPPr', 'algn="bad"'],
        ['lvl6pPr', 'lvl="9"'],
        ['lvl9pPr', 'rtl="on"'],
    ])('错误信息定位到实际段落属性元素 %s', (tag, attr) => {
        expect(() =>
            read(`<a:bodyPr/><a:lstStyle><a:${tag} ${attr}/></a:lstStyle><a:p/>`),
        ).toThrowError(`<a:${tag}`);
    });
    it.each([
        '<a:lstStyle/><a:bodyPr/><a:p/>',
        '<a:bodyPr/><a:lstStyle/><a:lstStyle/><a:p/>',
        '<a:bodyPr/><a:p/><a:lstStyle/>',
    ])('列表样式必须在主体属性和段落之间 %s', (xml) => {
        expect(() => read(xml)).toThrowError(invalid);
    });
});
