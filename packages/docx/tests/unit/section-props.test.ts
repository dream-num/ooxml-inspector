import { describe, expect, it } from 'vitest';
import { readSectionProperties } from '../../src/parts/shared/section-props.js';
import { strictWord, word } from '../package.js';
import { hostError, readShared } from './shared.js';

function section(children: string, ns = word) {
    return readShared('sectPr', children, readSectionProperties, ns);
}

const header = '<w:headerReference w:type="default" r:id="h"/>';
const footer = '<w:footerReference w:type="first" r:id="f"/>';
const margins =
    'w:top="-1pt" w:right="720" w:bottom="-10" w:left="2cm" w:header="10" w:footer="0" w:gutter="1mm"';

describe('共享节属性', () => {
    it('区分省略、空元素和显式关闭', () => {
        expect(section('')).toStrictEqual({
            headerReferences: [],
            footerReferences: [],
            type: undefined,
            pgSz: undefined,
            pgMar: undefined,
            pgNumType: undefined,
            cols: undefined,
            titlePg: undefined,
            docGrid: undefined,
        });
        expect(
            section('<w:type/><w:pgSz/><w:pgNumType/><w:cols/><w:titlePg/><w:docGrid/>'),
        ).toMatchObject({
            type: { val: undefined },
            pgSz: { w: undefined, h: undefined, orient: undefined, code: undefined },
            pgNumType: {
                fmt: undefined,
                start: undefined,
                chapStyle: undefined,
                chapSep: undefined,
            },
            cols: {
                num: undefined,
                space: undefined,
                equalWidth: undefined,
                sep: undefined,
                columns: [],
            },
            titlePg: true,
            docGrid: { type: undefined, linePitch: undefined, charSpace: undefined },
        });
        expect(section('<w:titlePg w:val="off"/>').titlePg).toBe(false);
    });
    it.each([word, strictWord])('保留交错、重复引用和页面声明 %s', (ns) => {
        const result = section(
            `${header}${footer}<w:headerReference w:type="even" x:id="wrong" r:id="e"/>${header}<w:footerReference w:type="default" r:id="f2"/>${footer}
        <w:footnotePr><w:pos w:val="beneathText"/></w:footnotePr><w:endnotePr/><w:type w:val="continuous"/>
        <w:pgSz w:w="29.7cm" w:h="11906" w:orient="landscape" w:code=" 9 "/><w:pgMar ${margins}/>
        <w:pgNumType w:fmt="upperRoman" w:start="-3" w:chapStyle="2" w:chapSep="emDash"/>
        <w:cols w:num="2" w:space="720" w:equalWidth="0" w:sep="true"><w:col w:w="6cm" w:space="30"/><w:col/></w:cols>
        <w:titlePg w:val="0"/><w:docGrid w:type="linesAndChars" w:linePitch="312" w:charSpace="-4096"/>
        <w:sectPrChange w:id="0"><w:sectPr><w:type w:val="oddPage"/></w:sectPr></w:sectPrChange>`,
            ns,
        );
        expect(result).toStrictEqual({
            headerReferences: [
                { type: 'default', rId: 'h' },
                { type: 'even', rId: 'e' },
                { type: 'default', rId: 'h' },
            ],
            footerReferences: [
                { type: 'first', rId: 'f' },
                { type: 'default', rId: 'f2' },
                { type: 'first', rId: 'f' },
            ],
            footnotePr: { pos: 'beneathText' },
            endnotePr: {},
            type: { val: 'continuous' },
            pgSz: { w: '29.7cm', h: 11906, orient: 'landscape', code: 9 },
            pgMar: {
                top: '-1pt',
                right: 720,
                bottom: -10,
                left: '2cm',
                header: 10,
                footer: 0,
                gutter: '1mm',
            },
            pgNumType: { fmt: 'upperRoman', start: -3, chapStyle: 2, chapSep: 'emDash' },
            cols: {
                num: 2,
                space: 720,
                equalWidth: false,
                sep: true,
                columns: [
                    { w: '6cm', space: 30 },
                    { w: undefined, space: undefined },
                ],
            },
            sectPrChange: {
                id: '0',
                sectPr: expect.objectContaining({ type: { val: 'oddPage' } }),
            },
            titlePg: false,
            docGrid: { type: 'linesAndChars', linePitch: 312, charSpace: -4096 },
        });
    });
    it('按直接子栏计数，不展开兼容分支或补全栏数', () => {
        const cols = section(
            `<w:cols><mc:AlternateContent><w:col w:w="-1"/></mc:AlternateContent>${'<w:col/>'.repeat(45)}</w:cols>`,
        ).cols;
        expect(cols?.columns).toHaveLength(45);
        expect(cols?.num).toBeUndefined();
        expect(() => section(`<w:cols>${'<w:col/>'.repeat(46)}</w:cols>`)).toThrowError(hostError);
    });
    it.each(['top', 'right', 'bottom', 'left', 'header', 'footer', 'gutter'])(
        '页边距要求 %s',
        (attr) => {
            const rest = margins
                .split(' ')
                .filter((a) => !a.startsWith(`w:${attr}=`))
                .join(' ');
            expect(() => section(`<w:pgMar ${rest}/>`)).toThrowError(hostError);
        },
    );
    it.each([
        '<w:footnotePr><w:titlePg/></w:footnotePr>',
        '<w:endnotePr/><w:footnotePr/>',
        '<w:footnotePr/><w:footnotePr/>',
        '<w:type/><w:endnotePr/>',
        '<w:footnote w:id="0"/>',
        '<w:endnote w:id="0"/>',
        header.repeat(6) + footer,
        `<w:footnotePr/>${header}`,
        '<w:pgSz/><w:type/>',
        '<w:titlePg/><w:titlePg/>',
        '<w:sectPrChange w:id="1"/><w:docGrid/>',
        '<w:headerReference r:id="x"/>',
        '<w:footerReference w:type="default" id="x"/>',
        '<w:headerReference w:type="odd" r:id="x"/>',
        '<w:type w:val=" evenPage"/>',
        '<w:pgSz w:w="-1"/>',
        '<w:pgSz w:h=" 4mm"/>',
        '<w:pgSz w:orient="vertical"/>',
        '<w:pgSz w:code="1.1"/>',
        `<w:pgMar ${margins.replace('720', '-1')}/>`,
        '<w:pgNumType w:fmt="Decimal"/>',
        '<w:pgNumType w:chapSep="dash"/>',
        '<w:pgNumType w:start="&#160;2"/>',
        '<w:cols w:equalWidth=" on"/>',
        '<w:cols w:num="1pt"/>',
        '<w:cols><w:col w:space="-1cm"/></w:cols>',
        '<w:cols><w:p/></w:cols>',
        '<w:titlePg w:val=""/>',
        '<w:docGrid w:type="grid"/>',
        '<w:docGrid w:linePitch="2pt"/>',
        '<w:docGrid w:charSpace="1.5"/>',
    ])('拒绝非法声明 %s', (xml) => expect(() => section(xml)).toThrowError(hostError));
    it.each([word, strictWord])('拒绝另一变体的关系命名空间 %s', (ns) => {
        expect(() => section('<w:footerReference w:type="even" x:id="other"/>', ns)).toThrowError(
            hostError,
        );
    });
    it.each(['<w:titlePg w:val="on"/>', '<w:cols w:sep="off"/>'])(
        'Strict 不接受扩展开关 %s',
        (xml) => expect(() => section(xml, strictWord)).toThrowError(hostError),
    );
});
