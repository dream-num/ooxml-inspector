import { DrawingMlError } from '@ooxml-inspector/drawingml';
import { strToU8, zipSync } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { PptxError, openPresentation } from '../../../src/index.js';
import { canvas, contentTypes, requiredMaster, theme, xml } from '../layout-master.js';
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
    notesTheme = '',
    handoutTheme = '',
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
            '_rels/master.xml.rels': rels(notesTheme),
            '_rels/print.xml.rels': rels(handoutTheme),
            'theme.xml': strToU8(theme(true)),
            'print.xml': strToU8(xml('handoutMaster', requiredMaster)),
        }),
    );
}

function retry(read: () => unknown, code: string, path?: string) {
    const load = vi.fn(read);
    for (let i = 0; i < 2; i++) {
        expect(load).toThrow(
            expect.objectContaining(path === undefined ? { code } : { code, path }),
        );
        expect(load.mock.results[i]?.value).toBeInstanceOf(
            code === 'INVALID_THEME' ? DrawingMlError : PptxError,
        );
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
            const { parts } = deck({ masterRels });
            retry(parts[kind], code);
            retry(kind === 'notesMaster' ? parts.notesMasterTheme : parts.handoutMasterTheme, code);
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
        retry(slide.parts.notesMasterTheme, 'INVALID_NOTES_MASTER');
    });
});

describe('备注与讲义母版的独立主题关系', () => {
    const notesTheme = rel('t', 'theme', 'THEME.XML', false, OFFICE_REL_STRICT_NS);
    const handoutTheme = rel('p', 'theme', 'theme.xml');
    it('不同母版和备注页按规范路径共享主题，主文稿无主题时也可读取', () => {
        const pres = deck({ notesTheme, handoutTheme });
        const slide = pres.slideAt(0);
        const target = pres.rawPackage.part('/theme.xml');
        if (!target || !slide) expect.fail('缺少主题或幻灯片');
        const bytes = vi.spyOn(target, 'bytes');
        expect(pres.parts.notesMaster()).toBeDefined();
        expect(pres.parts.handoutMaster()).toBeDefined();
        expect(pres.parts.theme()).toBeUndefined();
        expect(bytes).not.toHaveBeenCalled();
        const loaded = slide.parts.notesMasterTheme();
        expect(loaded?.rawPart).toBe(target);
        expect(pres.parts.handoutMasterTheme()).toBe(loaded);
        expect(pres.parts.notesMasterTheme()).toBe(loaded);
        expect(slide.parts.notesMasterTheme()).toBe(loaded);
        expect(bytes).toHaveBeenCalledTimes(1);
    });
    it('无对应母版引用时忽略孤立关系，单页仍可经备注页读取', () => {
        const pres = deck({ ids: '', notesTheme, handoutTheme });
        expect(pres.parts.notesMasterTheme()).toBeUndefined();
        expect(pres.parts.handoutMasterTheme()).toBeUndefined();
        expect(pres.slideAt(0)?.parts.notesMasterTheme()?.path).toBe('/theme.xml');
    });
    it('缺少主题关系时不回退主文稿主题', () => {
        const pres = deck({
            masterRels:
                rel('n', 'notesMaster', 'master.xml') +
                rel('h', 'handoutMaster', 'print.xml') +
                handoutTheme,
        });
        expect(pres.parts.theme()?.path).toBe('/theme.xml');
        expect(pres.parts.notesMasterTheme()).toBeUndefined();
        expect(pres.parts.handoutMasterTheme()).toBeUndefined();
        expect(pres.slideAt(0)?.parts.notesMasterTheme()).toBeUndefined();
    });
    it.each([
        [notesTheme + handoutTheme, '/master.xml', '/print.xml'],
        [rel('t', 'theme', 'https://example.org/t', true), '/master.xml', '/print.xml'],
        [rel('t', 'theme', 'missing.xml'), '/missing.xml', '/missing.xml'],
        [rel('t', 'theme', 'slide.xml'), '/slide.xml', '/slide.xml'],
    ])('主题关系或结构异常时按需报错并重试 %s', (bad, notesPath, printPath) => {
        const pres = deck({ notesTheme: bad, handoutTheme: bad });
        const slide = pres.slideAt(0);
        if (!slide) expect.fail('缺少幻灯片');
        retry(pres.parts.notesMasterTheme, 'INVALID_THEME', notesPath);
        retry(slide.parts.notesMasterTheme, 'INVALID_THEME', notesPath);
        retry(pres.parts.handoutMasterTheme, 'INVALID_THEME', printPath);
    });
});
