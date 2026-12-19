import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { PptxError, openPresentation } from '../../../src/index.js';
import { canvas, contentTypes, requiredMaster, xml } from '../layout-master.js';
import { rel } from './slide-deck.js';

const notesRel = rel('m', 'notesMaster', 'MASTER.XML', false, OFFICE_REL_STRICT_NS);
function rels(body: string) {
    return strToU8(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${body}</Relationships>`,
    );
}
function deck({
    ids = '<p:notesMasterIdLst><p:notesMasterId r:id="n"/></p:notesMasterIdLst><p:handoutMasterIdLst><p:handoutMasterId r:id="h"/></p:handoutMasterIdLst>',
    masterRels = rel('n', 'notesMaster', 'master.xml') + rel('h', 'handoutMaster', 'print.xml'),
    slideRels = rel('notes', 'notesSlide', 'notes.xml'),
    notesRels = notesRel,
} = {}) {
    return openPresentation(
        zipSync({
            '[Content_Types].xml': contentTypes,
            '_rels/.rels': rels(rel('root', 'officeDocument', 'deck.xml')),
            'deck.xml': strToU8(
                xml(
                    'presentation',
                    `${ids}<p:sldIdLst><p:sldId id="256" r:id="s"/></p:sldIdLst><p:notesSz cx="1" cy="1"/>`,
                ),
            ),
            '_rels/deck.xml.rels': rels(masterRels + rel('s', 'slide', 'slide.xml')),
            'slide.xml': strToU8(xml('sld', canvas)),
            '_rels/slide.xml.rels': rels(slideRels),
            'notes.xml': strToU8(xml('notes', canvas)),
            '_rels/notes.xml.rels': rels(notesRels),
            'master.xml': strToU8(xml('notesMaster', requiredMaster)),
            'print.xml': strToU8(xml('handoutMaster', requiredMaster)),
        }),
    );
}

function retry(read: () => unknown, code: string) {
    const load = vi.fn(read);
    for (let i = 0; i < 2; i++) {
        expect(load).toThrow(expect.objectContaining({ code }));
        expect(load.mock.results[i]?.value).toBeInstanceOf(PptxError);
    }
    expect(load.mock.results[1]?.value).not.toBe(load.mock.results[0]?.value);
}

describe('演示文稿与备注页的母版关系', () => {
    it('先经备注页加载，再经主 Part 按规范路径共享实例', () => {
        const pres = deck();
        const [slide] = pres.slides();
        if (!slide) expect.fail('缺少幻灯片');
        const notes = slide.parts.notesMaster();
        expect(notes?.path).toBe('/master.xml');
        expect(slide.parts.notesMaster()).toBe(notes);
        expect(pres.parts.notesMaster()).toBe(notes);
        expect(pres.parts.notesMaster()).toBe(notes);
        const handout = pres.parts.handoutMaster();
        expect(handout?.path).toBe('/print.xml');
        expect(pres.parts.handoutMaster()).toBe(handout);
    });
    it('主 Part 省略引用时忽略多余关系，备注页仍可独立加载', () => {
        const pres = deck({ ids: '' });
        expect(pres.parts.notesMaster()).toBeUndefined();
        expect(pres.parts.handoutMaster()).toBeUndefined();
        expect(pres.slideAt(0)?.parts.notesMaster()?.path).toBe('/master.xml');
    });
    it.each([{ slideRels: '' }, { notesRels: '' }])(
        '缺少备注页或其母版关系时不回退到主 Part #%#',
        (options) => {
            const pres = deck(options);
            expect(pres.parts.notesMaster()).toBeDefined();
            const [slide] = pres.slides();
            if (!slide) expect.fail('缺少幻灯片');
            expect(slide.parts.notesMaster()).toBeUndefined();
        },
    );
    describe.each([
        ['notesMaster', 'n', 'INVALID_NOTES_MASTER'],
        ['handoutMaster', 'h', 'INVALID_HANDOUT_MASTER'],
    ] as const)('主 Part 的 %s', (kind, id, code) => {
        it.each([
            ['关系缺失', ''],
            ['类型不符', rel(id, 'theme', 'master.xml')],
            ['外部目标', rel(id, kind, 'https://example.org/master.xml', true)],
            ['目标缺失', rel(id, kind, 'missing.xml')],
            ['根元素非法', rel(id, kind, 'slide.xml')],
        ] as const)('%s 时仅在访问时抛错且可重试', (_, masterRels) => {
            retry(deck({ masterRels }).parts[kind], code);
        });
    });
    it.each([
        ['多条关系', notesRel + rel('other', 'notesMaster', 'master.xml')],
        ['外部目标', rel('m', 'notesMaster', 'https://example.org/master.xml', true)],
        ['目标缺失', rel('m', 'notesMaster', 'missing.xml')],
        ['根元素非法', rel('m', 'notesMaster', 'slide.xml')],
    ] as const)('备注页母版%s时仅在访问时抛错且可重试', (_, notesRels) => {
        const [slide] = deck({ notesRels }).slides();
        if (!slide) expect.fail('缺少幻灯片');
        retry(slide.parts.notesMaster, 'INVALID_NOTES_MASTER');
    });
});
