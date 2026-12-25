import { describe, expect, it, vi } from 'vitest';
import { P14_NS } from '../../../src/parts/shared/p14.js';
import { deck } from './slide-deck.js';

const first = '{585ab639-0869-ee42-94f0-29ceb58cde57}';
const second = '{A7980ED3-AFA9-4B4C-9F2C-B8BF727FCD26}';

function section(id: string, name: string, ids: number[]) {
    const slides = ids.map((id) => `<s:sldId id="${id}"/>`).join('');
    return `<s:section id="${id}" name="${name}"><s:sldIdLst>${slides}</s:sldIdLst></s:section>`;
}

function list(body: string) {
    return `<p:ext uri="{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"><s:sectionLst>${body}</s:sectionLst></p:ext>`;
}

function extLst(...extensions: string[]) {
    return `<p:extLst xmlns:s="${P14_NS}">${extensions.join('')}</p:extLst>`;
}

describe('演示文稿节门面', () => {
    it('有幻灯片但未声明节时缓存空列表', () => {
        const pres = deck();
        const sections = pres.sections();
        expect(sections).toEqual([]);
        expect(pres.sections()).toBe(sections);
    });

    it('忽略其他扩展，按节的声明顺序保留空名称、同名节和空节', () => {
        const third = '{00000000-0000-0000-0000-000000000003}';
        const pres = deck({
            presentationExtLst: extLst(
                '<p:ext uri="other"><s:sectionLst/></p:ext>',
                list(
                    section(first, '', []) +
                        section(second, '同名', [500]) +
                        section(third, '同名', [256]),
                ),
            ),
        });
        const sections = pres.sections();
        expect(pres.sections()).toBe(sections);
        expect(sections.map((s) => [s.id, s.name, s.slideIds])).toEqual([
            [first, '', []],
            [second, '同名', [500]],
            [third, '同名', [256]],
        ]);
        const empty = sections[0]?.slides();
        expect(empty).toEqual([]);
        expect(sections[0]?.slides()).toBe(empty);
    });

    it.each([
        ['标识互不重叠', second, 256],
        ['仅重复节 GUID', first, 256],
        ['仅重复页标识', second, 500],
        ['同时重复节 GUID 和页标识', first, 500],
    ] as const)('多个节列表%s时保留原始扩展，枚举节时抛错', (_, id, slideId) => {
        const pres = deck({
            presentationExtLst: extLst(
                list(section(first, '甲', [500])),
                list(section(id, '乙', [slideId])),
            ),
        });
        expect(pres.parts.presentation.extLst.map((entry) => entry.type)).toEqual([
            'sectionLst',
            'sectionLst',
        ]);
        expect(() => pres.sections()).toThrow(
            expect.objectContaining({ code: 'INVALID_PRESENTATION', path: '/deck.xml' }),
        );
    });

    it('跳过悬空标识，不将未归属的页面补入节中', () => {
        const pres = deck({
            presentationExtLst: extLst(list(section(first, '甲', [258, 256]))),
        });
        const [item] = pres.sections();
        expect(item?.slideIds).toEqual([258, 256]);
        expect(item?.slides().map((slide) => slide.slideId)).toEqual([256]);
        expect(pres.slideCount).toBe(2);
    });

    it('保留悬空页标识，按节内顺序仅返回命中的幻灯片', () => {
        const pres = deck({
            presentationExtLst: extLst(list(section(first, '倒序', [256, 258, 500]))),
        });
        const [item] = pres.sections();
        if (!item) expect.fail('缺少节');
        expect(item.slideIds).toEqual([256, 258, 500]);
        const slides = item.slides();
        expect(slides.map((slide) => slide.slideId)).toEqual([256, 500]);
        expect(item.slides()).toBe(slides);
    });

    it('枚举节不读取幻灯片，访问单节只加载该节的页面', () => {
        const pres = deck({
            presentationExtLst: extLst(
                list(section(first, '甲', [500]) + section(second, '乙', [256])),
            ),
        });
        const one = pres.rawPackage.part('/pages/one.xml');
        const two = pres.rawPackage.part('/second.xml');
        if (!one || !two) expect.fail('缺少幻灯片 Part');
        const readOne = vi.spyOn(one, 'bytes');
        const readTwo = vi.spyOn(two, 'bytes');
        const [a, b] = pres.sections();
        expect(readOne).not.toHaveBeenCalled();
        expect(readTwo).not.toHaveBeenCalled();
        expect(b?.slides()[0]?.slideId).toBe(256);
        expect(readTwo).toHaveBeenCalledTimes(1);
        expect(readOne).not.toHaveBeenCalled();
        expect(a?.slides()[0]?.slideId).toBe(500);
        expect(readOne).toHaveBeenCalledTimes(1);
    });

    it('命中的页面缺少关系时立即抛错，重试时重新查找关系', () => {
        const pres = deck({
            presentationExtLst: extLst(list(section(first, '缺关系', [500, 256, 258]))),
            secondRel: '',
        });
        const [item] = pres.sections();
        if (!item) expect.fail('缺少节');
        const lookup = vi.spyOn(pres, 'slideById');
        const relationship = vi.spyOn(pres.rawPart, 'relationship');
        for (let i = 0; i < 2; i++) {
            expect(() => item.slides()).toThrow(
                expect.objectContaining({ code: 'MISSING_SLIDE_PART', path: '/deck.xml' }),
            );
        }
        expect(relationship.mock.calls.filter(([id]) => id === 'second')).toHaveLength(2);
        expect(lookup.mock.calls).toEqual([[500], [256], [500], [256]]);
    });
});
