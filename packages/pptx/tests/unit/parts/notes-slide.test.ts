import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { OpcError } from '@ooxml-inspector/opc';
import { XmlError } from '@ooxml-inspector/xml';
import { describe, expect, it, vi } from 'vitest';
import { parseNotesSlidePart } from '../../../src/parts/notes-slide/index.js';
import {
    canvas,
    ext,
    invalidSequences,
    mce,
    part,
    slots,
    snapshot,
    xml,
} from '../layout-master.js';

const mapping = '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
const invalid = expect.objectContaining({
    name: 'PptxError',
    code: 'INVALID_NOTES_SLIDE',
    path: '/test.xml',
});
function parse(body = canvas, attrs = '', strict = false) {
    return parseNotesSlidePart(part(xml('notes', body, attrs, strict)));
}

describe('备注页声明', () => {
    it('保留省略态并按需缓存 XML 快照', () => {
        expect(snapshot(() => parse(), 'notes')).toMatchObject({
            cSld: { spTree: { children: [] } },
            clrMapOvr: undefined,
            showMasterSp: undefined,
            showMasterPhAnim: undefined,
            extLst: [],
            extLstMod: undefined,
        });
    });
    it.each([true, false])('读取布尔属性、颜色映射与扩展并跳过非宿主子树，Strict=%s', (strict) => {
        const model = parse(
            `<a:cSld/>${canvas}${mce}${mapping}${ext}`,
            'showMasterSp="0" showMasterPhAnim="true"',
            strict,
        );
        expect(model).toMatchObject({
            showMasterSp: false,
            showMasterPhAnim: true,
            clrMapOvr: { type: 'master' },
            extLstMod: true,
            extLst: [{ type: 'unknown', uri: 'test' }],
        });
        expect(model.extLst[0]?.node.children()[0]?.name).toBe('x');
        expect(model.xmlDocument().findFirst('transition')).toBeDefined();
        expect(
            parse(
                `${canvas}<p:clrMapOvr><a:overrideClrMapping ${slots}/></p:clrMapOvr><p:extLst mod="false"/>`,
                'showMasterSp="1" showMasterPhAnim="false"',
                strict,
            ),
        ).toMatchObject({
            showMasterSp: true,
            showMasterPhAnim: false,
            clrMapOvr: { type: 'override', mapping: { bg1: 'lt1', tx1: 'dk1' } },
            extLstMod: false,
            extLst: [],
        });
    });
    it.each([xml('sld', canvas), '<notes/>', '<notes xmlns="urn:other"/>'])(
        '拒绝非法根节点 #%#',
        (source) => {
            expect(() => parseNotesSlidePart(part(source))).toThrow(invalid);
        },
    );
    it('原样透出 XML 语法错误', () => {
        expect(() => parse(`${canvas}<p:extLst>`)).toThrow(XmlError);
    });
    it('原样透出 OPC 读取错误', () => {
        const raw = part('');
        const error = new OpcError('CORRUPT_ZIP', '读取失败');
        vi.spyOn(raw, 'bytes').mockImplementation(() => {
            throw error;
        });
        const run = vi.fn(() => parseNotesSlidePart(raw));
        expect(run).toThrow(OpcError);
        expect(run.mock.results[0]?.value).toBe(error);
    });
    it.each(['showMasterSp="yes"', 'showMasterPhAnim="2"', 'show="1"'])(
        '拒绝非法属性 %s',
        (attrs) => {
            expect(() => parse(canvas, attrs)).toThrow(invalid);
        },
    );
    it.each([
        '',
        '<p:cSld/>',
        ...invalidSequences([canvas, mapping, ext]),
        ...[
            '<p:transition/>',
            '<p:timing/>',
            '<p:hf/>',
            '<p:other/>',
            '<p:clrMapOvr/>',
            '<p:clrMapOvr><a:overrideClrMapping/></p:clrMapOvr>',
            '<p:extLst mod="yes"/>',
            '<p:extLst><p:ext/></p:extLst>',
            '<p:extLst><p:other/></p:extLst>',
        ].map((s) => canvas + s),
    ])('拒绝缺失、乱序、重复或非法子元素 #%#', (body) => {
        expect(() => parse(body)).toThrow(invalid);
    });
    it('保留画布内的 DrawingML 错误', () => {
        expect(() => parse(canvas.replace('id="1"', 'id="-1"'))).toThrow(
            expect.objectContaining({
                code: 'INVALID_NOTES_SLIDE',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
});
