import { openPackage } from '@ooxml-inspector/opc';
import { XmlError } from '@ooxml-inspector/xml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS } from '../src/common/namespace.js';
import { DrawingMlError } from '../src/errors.js';
import { parseTableStylesPart } from '../src/main/table-styles.js';

const id = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
const wrap = (body: string, ns = DRAWINGML_MAIN_NS) =>
    `<tblStyleLst xmlns="${ns}" def="${id}">${body}</tblStyleLst>`;
const style = (body: string) =>
    `<tblStyle styleId="${id}" styleName="  Sample ">${body}</tblStyle>`;
function parse(xml: string) {
    const part = openPackage(
        zipSync({
            '[Content_Types].xml': strToU8(
                '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"/></Types>',
            ),
            'styles.xml': strToU8(xml),
        }),
    ).part('/styles.xml');
    if (!part) expect.fail('样式 Part 缺失');
    return parseTableStylesPart(part);
}

describe('表格样式 Part', () => {
    it.each([DRAWINGML_MAIN_NS, DRAWINGML_MAIN_STRICT_NS])(
        '保留区域、主题引用、直接格式与扩展 %s',
        (ns) => {
            const ext = '<extLst><ext uri="custom"><item xmlns="urn:test"/></ext></extLst>';
            const part = parse(
                wrap(
                    style(`<tblBg><fillRef idx="0"/><effect><effectLst/></effect></tblBg>
 <wholeTbl><tcTxStyle i="def"><fontRef idx="major"><srgbClr val="ABCDEF"/></fontRef><schemeClr val="dk1"/>${ext}</tcTxStyle>
 <tcStyle><tcBdr><insideV><lnRef idx="2"/></insideV><tr2bl><ln w="3"/></tr2bl>${ext}</tcBdr><fill><noFill/></fill></tcStyle></wholeTbl>
 <firstRow><tcTxStyle b="off"/><tcStyle><fillRef idx="1"/></tcStyle></firstRow><nwCell/>${ext}`) +
                        style('<tblBg><fill><grpFill/></fill><effectRef idx="3"/></tblBg>').replace(
                            id,
                            '{00000000-0000-0000-0000-000000000000}',
                        ),
                    ns,
                ),
            );
            expect(part.xmlDocument()).toBe(part.xmlDocument());
            expect(part.diagnostics).toEqual([]);
            expect(part.tblStyle).toHaveLength(2);
            const first = part.tblStyle[0];
            expect(first).toMatchObject({
                styleId: id,
                styleName: '  Sample ',
                tblBg: { fillRef: { idx: 0 } },
                wholeTbl: {
                    tcTxStyle: {
                        i: 'def',
                        b: undefined,
                        fontRef: { idx: 'major', color: { val: 'ABCDEF' } },
                        color: { val: 'dk1' },
                        extLst: [{ uri: 'custom' }],
                    },
                    tcStyle: {
                        tcBdr: {
                            insideV: { lnRef: { idx: 2 } },
                            tr2bl: { ln: { w: 3 } },
                            extLst: [{ uri: 'custom' }],
                        },
                        fill: { type: 'noFill' },
                    },
                },
                firstRow: { tcTxStyle: { b: 'off' }, tcStyle: { fillRef: { idx: 1 } } },
                nwCell: { tcStyle: undefined },
            });
            expect(first?.extLst[0]?.node.children()[0]?.namespace).toBe('urn:test');
            expect(part.tblStyle[1]?.tblBg).toMatchObject({
                fill: { type: 'grpFill' },
                effectRef: { idx: 3 },
            });
        },
    );
    it('内联字体保留三类字体、补充字体和扩展，缺少必填项抛绘图错误', () => {
        const withFont = (font: string) =>
            wrap(style(`<wholeTbl><tcTxStyle><font>${font}</font></tcTxStyle></wholeTbl>`));
        const fonts =
            '<latin typeface="A"/><ea typeface=""/><cs typeface="C"/><font script="Hans" typeface="B"/><extLst><ext uri="x"/></extLst>';
        expect(parse(withFont(fonts)).tblStyle[0]?.wholeTbl?.tcTxStyle).toMatchObject({
            fontRef: undefined,
            font: {
                latin: { typeface: 'A' },
                ea: { typeface: '' },
                cs: { typeface: 'C' },
                fonts: [{ script: 'Hans', typeface: 'B' }],
                extLst: [{ uri: 'x' }],
            },
        });
        expect(() => parse(withFont(''))).toThrow(
            expect.objectContaining({ code: 'INVALID_DRAWING' }),
        );
    });
    it('空列表仍保留默认 ID，不解析其指向', () => {
        expect(parse(wrap(''))).toMatchObject({ def: id, tblStyle: [] });
    });
    it('保留 XML 语法错误', () => {
        expect(() => parse(wrap('').slice(0, -1))).toThrow(XmlError);
    });
    it.each([
        wrap('', 'urn:test'),
        wrap('').replace(id, 'bad'),
        wrap('<tblStyle/>'),
        wrap(`<tblStyle styleId="${id}"/>`),
        wrap('<other/>'),
        ...[
            '<wholeTbl/><wholeTbl/>',
            '<firstRow/><lastRow/>',
            '<tblBg><fill/></tblBg>',
            '<tblBg><effect><effectLst/><effectDag/></effect></tblBg>',
            '<wholeTbl><tcTxStyle b="true"/></wholeTbl>',
            '<wholeTbl><tcTxStyle><fontRef idx="bad"/></tcTxStyle></wholeTbl>',
            ...[
                '<fillRef idx="-1"/>',
                '<fill><noFill/></fill><fillRef idx="2"/>',
                '<tcBdr><left/></tcBdr>',
                '<tcBdr><left><ln/><lnRef idx="2"/></left></tcBdr>',
                '<tcBdr><bottom/><top/></tcBdr>',
            ].map((x) => `<firstRow><tcStyle>${x}</tcStyle></firstRow>`),
        ].map((x) => wrap(style(x))),
    ])('非法表格样式 %#', (xml) => {
        expect(() => parse(xml)).toThrow(DrawingMlError);
    });
});
