import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { XmlError } from '@ooxml-inspector/xml';
import { describe, expect, it } from 'vitest';
import { parseHandoutMasterPart } from '../../../src/parts/handout-master/index.js';
import { parseNotesMasterPart } from '../../../src/parts/notes-master/index.js';
import {
    canvas,
    ext,
    invalidSequences,
    mce,
    part,
    requiredMaster,
    slots,
    snapshot,
    xml,
} from '../layout-master.js';

describe.each([
    ['备注母版', 'notesMaster', parseNotesMasterPart, 'INVALID_NOTES_MASTER'],
    ['讲义母版', 'handoutMaster', parseHandoutMasterPart, 'INVALID_HANDOUT_MASTER'],
] as const)('%s', (_, root, read, code) => {
    const parse = (body: string, strict = false) => read(part(xml(root, body, '', strict)));
    const error = { name: 'PptxError', code, path: '/test.xml' };
    const notes = root === 'notesMaster';
    it('保留省略态并按需缓存 XML 树', () => {
        const model = snapshot(() => parse(requiredMaster), root);
        expect(model).toMatchObject({
            cSld: { spTree: { children: [] } },
            clrMap: { bg1: 'lt1', tx2: 'dk2' },
            hf: undefined,
            extLst: [],
            extLstMod: undefined,
        });
        if (notes) expect(model).toHaveProperty('notesStyle', undefined);
    });
    it.each([false, true])('读取页眉页脚、样式和扩展并跳过其他命名空间，Strict=%s', (strict) => {
        const style = notes
            ? '<p:notesStyle><a:lvl1pPr><a:defRPr sz="1200"/></a:lvl1pPr></p:notesStyle>'
            : '';
        const model = parse(`<a:hf/>${requiredMaster}${mce}<p:hf hdr="0"/>${style}${ext}`, strict);
        expect(model).toMatchObject({
            clrMap: { bg1: 'lt1' },
            hf: { hdr: false },
            extLstMod: true,
            extLst: [{ uri: 'test', node: { name: 'ext' } }],
        });
        if (notes)
            expect(model).toMatchObject({ notesStyle: { lvl1pPr: { defRPr: { sz: 1200 } } } });
    });
    it.each([
        xml('sldMaster', requiredMaster),
        `<x:${root} xmlns:x="urn:other"/>`,
        ...[
            canvas,
            `<p:clrMap ${slots}/>`,
            ...invalidSequences([
                canvas,
                `<p:clrMap ${slots}/>`,
                '<p:hf/>',
                ...(notes ? ['<p:notesStyle/>'] : []),
                ext,
            ]),
            ...[
                'transition',
                'timing',
                'sldLayoutIdLst',
                'txStyles',
                ...(notes ? [] : ['notesStyle']),
            ].map((name) => `${requiredMaster}<p:${name}/>`),
        ].map((body) => xml(root, body)),
    ])('拒绝非法根、缺失、乱序、重复或不允许的元素 #%#', (source) => {
        expect(() => read(part(source))).toThrow(expect.objectContaining(error));
    });
    it('包装画布内的 DrawingML 错误并透出 XML 语法错误', () => {
        expect(() => parse(requiredMaster.replace('id="1"', 'id="-1"'))).toThrow(
            expect.objectContaining({ ...error, cause: expect.any(DrawingMlError) }),
        );
        expect(() => parse(`${requiredMaster}<p:hf>`)).toThrow(XmlError);
    });
});

it('区分空备注样式与省略，并保留样式错误来源', () => {
    const read = (body: string) =>
        parseNotesMasterPart(part(xml('notesMaster', requiredMaster + body)));
    expect(read('<p:notesStyle/>').notesStyle).toMatchObject({ lvl1pPr: undefined });
    expect(() => read('<p:notesStyle><a:lvl1pPr/><a:defPPr/></p:notesStyle>')).toThrow(
        expect.objectContaining({
            name: 'PptxError',
            code: 'INVALID_NOTES_MASTER',
            path: '/test.xml',
            cause: expect.any(DrawingMlError),
        }),
    );
    expect(() => read('<p:notesStyle><a:defPPr></p:notesStyle>')).toThrow(XmlError);
});
