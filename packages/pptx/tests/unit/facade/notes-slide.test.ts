import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { PptxError, openPresentation } from '../../../src/index.js';
import { canvas, contentTypes, xml } from '../layout-master.js';

function rel(id: string, kind: string, target: string, external = false) {
    return `<Relationship Id="${id}" Type="${OFFICE_REL_NS}/${kind}" Target="${target}"${external ? ' TargetMode="External"' : ''}/>`;
}
const notesRel = rel('n', 'notesSlide', 'custom.xml');

function deck(firstRels = notesRel, notesBody = canvas, strict = false) {
    function rels(body: string) {
        return strToU8(
            `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${strict ? body.replaceAll(OFFICE_REL_NS, OFFICE_REL_STRICT_NS) : body}</Relationships>`,
        );
    }
    const doc = (root: string, body: string) => strToU8(xml(root, body, '', strict));
    const pres = openPresentation(
        zipSync({
            '[Content_Types].xml': contentTypes,
            '_rels/.rels': rels(rel('root', 'officeDocument', 'deck.xml')),
            'deck.xml': doc(
                'presentation',
                '<p:sldIdLst><p:sldId id="256" r:id="a"/><p:sldId id="257" r:id="b"/></p:sldIdLst><p:notesSz cx="1" cy="1"/>',
            ),
            '_rels/deck.xml.rels': rels(rel('a', 'slide', 'a.xml') + rel('b', 'slide', 'b.xml')),
            'a.xml': doc('sld', canvas),
            'b.xml': doc('sld', canvas),
            '_rels/a.xml.rels': rels(firstRels),
            '_rels/b.xml.rels': rels(rel('n', 'notesSlide', 'CUSTOM.XML')),
            'custom.xml': doc('notes', notesBody),
        }),
    );
    const [first, second] = pres.slides();
    if (!first || !second) expect.fail('缺少幻灯片');
    return { first, second };
}

describe('单页备注关系', () => {
    it.each([true, false])('按关系定位并按规范路径共享备注页，Strict=%s', (strict) => {
        const { first, second } = deck(notesRel, canvas, strict);
        const notes = first.parts.notesSlide();
        expect(notes).toMatchObject({ path: '/custom.xml', cSld: { spTree: { children: [] } } });
        expect(first.parts.notesSlide()).toBe(notes);
        expect(second.parts.notesSlide()).toBe(notes);
        expect(first.notesSlide()?.parts.notesSlide).toBe(notes);
        expect(second.notesSlide()).toBe(first.notesSlide());
    });
    it('无备注关系时缓存 undefined', () => {
        const { first } = deck(rel('m', 'notesMaster', 'custom.xml'));
        const spy = vi.spyOn(first.rawPart, 'relationships');
        expect(first.parts.notesSlide()).toBeUndefined();
        expect(first.parts.notesSlide()).toBeUndefined();
        expect(first.notesSlide()).toBeUndefined();
        expect(spy).toHaveBeenCalledTimes(1);
    });
    it.each([
        ['多条关系', notesRel + rel('n2', 'notesSlide', 'custom.xml'), canvas],
        ['外部目标', rel('n', 'notesSlide', 'https://example.org/notes.xml', true), canvas],
        ['缺失目标', rel('n', 'notesSlide', 'missing.xml'), canvas],
        ['非法声明', notesRel, '<p:cSld/>'],
    ] as const)('%s 仅在访问时抛错，失败可重试', (_, relations, body) => {
        const { first } = deck(relations, body);
        const load = vi.fn(first.parts.notesSlide);
        for (let i = 0; i < 2; i++) {
            expect(load).toThrow(expect.objectContaining({ code: 'INVALID_NOTES_SLIDE' }));
            expect(load.mock.results[i]?.value).toBeInstanceOf(PptxError);
        }
        expect(load.mock.results[1]?.value).not.toBe(load.mock.results[0]?.value);
    });
    it('画布内 DrawingML 错误经门面透出为 INVALID_NOTES_SLIDE 并保留 cause', () => {
        const { first } = deck(notesRel, canvas.replace('id="1"', 'id="-1"'));
        expect(() => first.parts.notesSlide()).toThrow(
            expect.objectContaining({
                name: 'PptxError',
                code: 'INVALID_NOTES_SLIDE',
                path: '/custom.xml',
                cause: expect.any(DrawingMlError),
            }),
        );
    });
});
