import { strToU8 } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import type { FHyperlink, FSlide, FTextHyperlink } from '../../../src/index.js';
import { canvas, slots, xml } from '../layout-master.js';
import { deck, graphicFrame, group, nv, rel, rels, slide } from './slide-deck.js';

const jump = 'ppaction://hlinksldjump';
const next = 'ppaction://hlinkshowjump?jump=nextslide';
const click = `<a:hlinkClick r:id="page" action="${jump}"/>`;
const hover = '<a:hlinkHover r:id="url" tooltip="A &amp; B" invalidUrl="" tgtFrame="_blank"/>';
const run = `<a:r><a:rPr>${click}<a:hlinkMouseOver r:id="url"/></a:rPr><a:t> A &amp; B </a:t></a:r>`;

function linked(object: string, links: string) {
    return object.replace('name=""/>', `name="">${links}</p:cNvPr>`);
}

function shape(links = '', paragraphs = '') {
    const body = paragraphs ? `<p:txBody><a:bodyPr/>${paragraphs}</p:txBody>` : '';
    return `<p:sp>${linked(nv('Sp'), links)}<p:spPr/>${body}</p:sp>`;
}

function table(paragraphs = '') {
    const body = paragraphs ? `<a:txBody><a:bodyPr/>${paragraphs}</a:txBody>` : '';
    return graphicFrame(`<a:tbl><a:tblGrid><a:gridCol w="1"/></a:tblGrid>
        <a:tr h="1"><a:tc>${body}</a:tc></a:tr></a:tbl>`);
}

function textHosts(page: Pick<FSlide, 'objects' | 'shapes'> | undefined) {
    const first = page?.shapes()[0];
    const frame = page?.objects().find((obj) => obj.kind === 'graphicFrame');
    const cell = frame?.table()?.cell(0, 0);
    if (!first || !cell) expect.fail('缺少形状或单元格');
    return [first, cell] as const;
}

function canvases(broken: boolean) {
    const paragraphs = `<a:p>${run}</a:p>`;
    const links = click + hover;
    const objects = [
        shape(links, paragraphs),
        linked(`<p:pic>${nv('Pic')}<p:blipFill/><p:spPr/></p:pic>`, links),
        linked(`<p:cxnSp>${nv('CxnSp')}<p:spPr/></p:cxnSp>`, links),
        linked(`<p:grpSp>${group}${shape(links)}</p:grpSp>`, links),
        linked(table(paragraphs), links),
    ].join('');
    const tree = canvas.replace('</p:spTree>', `${objects}</p:spTree>`);
    function targets(name: string, ns = OFFICE_REL_NS) {
        const page = rel('page', 'slide', '/SECOND.xml', false, ns);
        return broken
            ? page
            : page + rel('url', 'hyperlink', `https://example.org/${name}`, true, ns);
    }
    const pres = deck({
        objects,
        chartRel:
            targets('slide') +
            rel('l', 'slideLayout', '../l.xml') +
            rel('n', 'notesSlide', '../n.xml'),
        extraParts: {
            'l.xml': strToU8(xml('sldLayout', tree, '', true)),
            'm.xml': strToU8(xml('sldMaster', `${tree}<p:clrMap ${slots}/>`)),
            'n.xml': strToU8(xml('notes', tree, '', true)),
            '_rels/l.xml.rels': rels(
                rel('m', 'slideMaster', 'm.xml') + targets('layout', OFFICE_REL_STRICT_NS),
            ),
            '_rels/m.xml.rels': rels(targets('master')),
            '_rels/n.xml.rels': rels(targets('notes', OFFICE_REL_STRICT_NS)),
        },
    });
    const page = pres.slideAt(0);
    const layout = page?.layout();
    const master = layout?.master();
    const notes = page?.notesSlide();
    if (!page || !layout || !master || !notes) expect.fail('缺少画布');
    return {
        pres,
        hosts: [
            [page, 'slide', 'INVALID_SLIDE'],
            [layout, 'layout', 'INVALID_SLIDE_LAYOUT'],
            [master, 'master', 'INVALID_SLIDE_MASTER'],
            [notes, 'notes', 'INVALID_NOTES_SLIDE'],
        ] as const,
    };
}

describe('画布对象与文本链接', () => {
    it('无链接的形状、连接符、表格、行和单元格均可用 JSON.stringify 序列化', () => {
        const objects = `${shape()}<p:cxnSp>${nv('CxnSp')}<p:spPr/></p:cxnSp>${table()}`;
        const page = deck({ objects }).slideAt(0);
        if (!page) expect.fail('缺少幻灯片');
        const [, connector, frame] = page.objects();
        if (connector?.kind !== 'connector' || frame?.kind !== 'graphicFrame')
            expect.fail('缺少连接符或图形框');
        const grid = frame.table();
        const row = grid?.rows()[0];
        const cell = grid?.cell(0, 0);
        const shapes = page.shapes();
        const first = shapes[0];
        if (!first || !grid || !row || !cell) expect.fail('缺少形状或表格内容');
        first.textHyperlinks();
        cell.textHyperlinks();
        for (const [name, value] of Object.entries({ shapes, first, connector, grid, row, cell })) {
            expect.soft(() => JSON.stringify(value), name).not.toThrow();
        }
    });

    it.each([false, true])('四类画布分别解析同名关系，悬停关系缺失=%s', (broken) => {
        const { pres, hosts } = canvases(broken);
        for (const [host, name, code] of hosts) {
            const objects = host.objects();
            expect(objects.map((o) => o.kind)).toEqual([
                'shape',
                'picture',
                'connector',
                'group',
                'graphicFrame',
            ]);
            const nested = objects.flatMap((o) => (o.kind === 'group' ? o.children() : []));
            expect(nested).toHaveLength(1);
            const error = { code, path: host.path };
            const url = `https://example.org/${name}`;
            for (const obj of [...objects, ...nested]) {
                if (obj.kind === 'contentPart') expect.fail('意外的内容部件');
                const link: FHyperlink | undefined = obj.hlinkClick();
                expect(link).toMatchObject({
                    target: '/SECOND.xml',
                    isExternal: false,
                    action: jump,
                });
                expect(link?.partModel).toBe(obj.partModel.cNvPr.hlinkClick);
                expect(obj.hlinkClick()).toBe(link);
                expect(link?.targetSlide()).toBe(pres.slideAt(1));
                if (broken) {
                    expect(() => obj.hlinkHover()).toThrowError(expect.objectContaining(error));
                } else {
                    const value = obj.hlinkHover();
                    expect(value).toMatchObject({
                        target: url,
                        isExternal: true,
                        action: undefined,
                        tooltip: 'A & B',
                        invalidUrl: '',
                        tgtFrame: '_blank',
                    });
                    expect(value?.targetSlide()).toBeUndefined();
                    expect(value?.partModel).toBe(obj.partModel.cNvPr.hlinkHover);
                    expect(obj.hlinkHover()).toBe(value);
                }
            }
            for (const text of textHosts(host)) {
                if (broken) {
                    expect(() => text.textHyperlinks()).toThrowError(
                        expect.objectContaining(error),
                    );
                } else {
                    const links: readonly FTextHyperlink[] = text.textHyperlinks();
                    expect(links).toMatchObject([
                        { trigger: 'click', hyperlink: { target: '/SECOND.xml' } },
                        { trigger: 'mouseOver', hyperlink: { target: url } },
                    ]);
                    expect(links[0]?.hyperlink.targetSlide()).toBe(pres.slideAt(1));
                }
            }
        }
    });

    it('形状和单元格按段落、片段及触发顺序保留原文、域和重复链接', () => {
        const paragraphs = `<a:p>${run}<a:br/><a:r><a:t>忽略</a:t></a:r>
            <a:fld id="{00000000-0000-0000-0000-000000000001}"><a:rPr>${click}</a:rPr><a:t>42</a:t></a:fld></a:p>
            <a:p><a:fld id="{00000000-0000-0000-0000-000000000002}"><a:rPr><a:hlinkMouseOver action="ppaction://noaction"/></a:rPr></a:fld>${run}</a:p>`;
        const pres = deck({
            objects: shape('', paragraphs) + table(paragraphs),
            chartRel:
                rel('page', 'slide', '../second.xml') +
                rel('url', 'hyperlink', 'https://example.org/', true),
        });
        for (const host of textHosts(pres.slideAt(0))) {
            const links = host.textHyperlinks();
            expect(host.textHyperlinks()).toBe(links);
            expect(links.map(({ trigger, text }) => [trigger, text])).toEqual([
                ['click', ' A & B '],
                ['mouseOver', ' A & B '],
                ['click', '42'],
                ['mouseOver', ''],
                ['click', ' A & B '],
                ['mouseOver', ' A & B '],
            ]);
            expect(links[0]?.hyperlink.partModel).toBe(
                host.partModel.txBody?.paragraphs[0]?.runs[0]?.rPr?.hlinkClick,
            );
            expect(links[3]?.hyperlink).toMatchObject({
                action: 'ppaction://noaction',
                target: undefined,
                isExternal: false,
            });
        }
    });

    it.each(['', '<a:p><a:r><a:t>普通文本</a:t></a:r></a:p>'])(
        '无链接或无文本框时返回空数组（%s）',
        (body) => {
            const page = deck({ objects: shape('', body) + table(body) }).slideAt(0);
            expect(page?.shapes()[0]?.hlinkClick()).toBeUndefined();
            expect(page?.shapes()[0]?.hlinkHover()).toBeUndefined();
            for (const host of textHosts(page)) {
                const links = host.textHyperlinks();
                expect(links).toEqual([]);
                expect(host.textHyperlinks()).toBe(links);
            }
        },
    );

    it('对象失败和文本列表中途失败均可重试，只缓存完整成功结果', () => {
        const body = `<a:p>${run}</a:p>`;
        const page = deck({
            objects: shape(click + hover, body) + table(body),
            chartRel:
                rel('page', 'slide', '../second.xml') +
                rel('url', 'hyperlink', 'https://example.org/', true),
        }).slideAt(0);
        if (!page) expect.fail('缺少幻灯片');
        const [first, cell] = textHosts(page);
        const pageRel = page.rawPart.relationship('page');
        const lookup = vi.spyOn(page.rawPart, 'relationship');
        for (const read of [() => first.hlinkClick(), () => first.hlinkHover()]) {
            lookup.mockReturnValueOnce(undefined);
            expect(read).toThrowError(expect.objectContaining({ code: 'INVALID_SLIDE' }));
            const result = read();
            expect(result).toBeDefined();
            expect(read()).toBe(result);
        }
        for (const host of [first, cell]) {
            lookup.mockReturnValueOnce(pageRel).mockReturnValueOnce(undefined);
            expect(() => host.textHyperlinks()).toThrowError(
                expect.objectContaining({ code: 'INVALID_SLIDE' }),
            );
            lookup.mockClear();
            const links = host.textHyperlinks();
            expect(links).toHaveLength(2);
            expect(host.textHyperlinks()).toBe(links);
            expect(lookup.mock.calls).toEqual([['page'], ['url']]);
        }
        lookup.mockRestore();
    });
});

describe('指定页与相对跳页动作', () => {
    it.each([undefined, ''])('r:id 为 %s 时即使仅有一条跳页关系也不补引用', (id) => {
        const actions = [jump, next, 'ppaction://noaction'];
        const objects = actions
            .map((action) => {
                const declaration = `<a:hlinkClick ${id === undefined ? '' : 'r:id=""'} action="${action}"/>`;
                return shape(
                    declaration,
                    `<a:p><a:r><a:rPr>${declaration}</a:rPr><a:t>跳转</a:t></a:r></a:p>`,
                );
            })
            .join('');
        const page = deck({ objects, chartRel: rel('page', 'slide', '../second.xml') }).slideAt(0);
        if (!page) expect.fail('缺少幻灯片');
        const lookup = vi.spyOn(page.rawPart, 'relationship');
        expect(
            page.shapes().map((s) => {
                const link = s.hlinkClick();
                expect(link).toMatchObject({
                    target: undefined,
                    isExternal: false,
                    partModel: { rId: id },
                });
                expect(link?.targetSlide()).toBeUndefined();
                const text = s.textHyperlinks()[0]?.hyperlink;
                expect(text).toMatchObject({
                    action: link?.action,
                    target: undefined,
                    isExternal: false,
                    partModel: { rId: id },
                });
                expect(text?.targetSlide()).toBeUndefined();
                return link?.action;
            }),
        ).toEqual(actions);
        expect(lookup).not.toHaveBeenCalled();
        lookup.mockRestore();
    });

    it.each([
        ['', '/pages/one.xml'],
        [rel('page', 'hyperlink', '../second.xml'), '/pages/one.xml'],
        [rel('page', 'slide', 'https://example.org/', true), '/pages/one.xml'],
        [rel('page', 'slide', '../missing.xml'), '/missing.xml'],
    ])('拒绝指定页动作的无效关系 %s', (chartRel, path) => {
        const objects = shape(click, `<a:p>${run.replace(jump, `${jump}?x=1`)}</a:p>`);
        const first = deck({ objects, chartRel }).slideAt(0)?.shapes()[0];
        if (!first) expect.fail('缺少形状');
        const error = expect.objectContaining({ code: 'INVALID_SLIDE', path });
        expect(() => first.hlinkClick()).toThrowError(error);
        expect(() => first.textHyperlinks()).toThrowError(error);
    });

    it('只在调用 targetSlide 时读取目标页，随后与按页序访问共享实例', () => {
        const pres = deck({
            objects: shape(click.replace(jump, `${jump}?x=1`)),
            chartRel: rel('page', 'slide', '../second.xml'),
        });
        const part = pres.rawPackage.part('/second.xml');
        if (!part) expect.fail('缺少第二页');
        const bytes = vi.spyOn(part, 'bytes');
        const link = pres.slideAt(0)?.shapes()[0]?.hlinkClick();
        expect(link?.target).toBe('/second.xml');
        expect(bytes).not.toHaveBeenCalled();
        const second = link?.targetSlide();
        expect(bytes).toHaveBeenCalledTimes(1);
        expect(second).toBe(pres.slideAt(1));
        expect(link?.targetSlide()).toBe(second);
        expect(bytes).toHaveBeenCalledTimes(1);
        bytes.mockRestore();
    });

    it('多个页序条目指向同一 Part 时，第二个条目的自引用也跳到文档顺序首项', () => {
        const pres = deck({
            objects: shape(click),
            secondRel: rel('second', 'slide', 'pages/one.xml'),
            chartRel: rel('page', 'slide', 'one.xml'),
        });
        const second = pres.slideAt(1);
        const target = second?.shapes()[0]?.hlinkClick()?.targetSlide();
        const first = pres.slideAt(0);
        if (!first || !second) expect.fail('缺少幻灯片');
        expect(second).not.toBe(first);
        expect(second.parts.slide).toBe(first.parts.slide);
        expect(target).toBe(first);
    });

    it('目标页解析失败在跳转时透出，可通过同一链接重试', () => {
        const pres = deck({
            objects: shape(click),
            chartRel: rel('page', 'slide', '../second.xml'),
        });
        const part = pres.rawPackage.part('/second.xml');
        if (!part) expect.fail('缺少第二页');
        const bytes = vi.spyOn(part, 'bytes').mockReturnValueOnce(strToU8('<invalid/>'));
        const link = pres.slideAt(0)?.shapes()[0]?.hlinkClick();
        expect(() => link?.targetSlide()).toThrowError(
            expect.objectContaining({ code: 'INVALID_SLIDE', path: part.path }),
        );
        expect(link?.targetSlide()).toBe(pres.slideAt(1));
        bytes.mockRestore();
    });

    it('普通内部链接在目标缺失时仍保留规范路径', () => {
        const page = deck({
            objects: shape('<a:hlinkClick r:id="missing"/>'),
            chartRel: rel('missing', 'hyperlink', '../missing.xml'),
        }).slideAt(0);
        const link = page?.shapes()[0]?.hlinkClick();
        expect(link).toMatchObject({ target: '/missing.xml', isExternal: false });
        expect(link?.targetSlide()).toBeUndefined();
    });

    it('仅内部 slide 关系按页列表定位，保留普通内部链接和未列出的目标', () => {
        const objects =
            shape(click) +
            shape(`<a:hlinkClick r:id="other" action="${jump}Extra"/>`) +
            shape('<a:hlinkClick r:id="self"/>');
        const pres = deck({
            objects,
            chartRel:
                rel('page', 'slide', '../orphan.xml') +
                rel('other', 'hyperlink', '../second.xml') +
                rel('self', 'slide', './one.xml'),
            extraParts: { 'orphan.xml': slide() },
        });
        const page = pres.slideAt(0);
        const [orphan, other, self] = page?.shapes().map((s) => s.hlinkClick()) ?? [];
        expect(orphan?.target).toBe('/orphan.xml');
        expect(orphan?.targetSlide()).toBeUndefined();
        expect(other?.target).toBe('/second.xml');
        expect(other?.targetSlide()).toBeUndefined();
        expect(self?.targetSlide()).toBe(page);
    });
});
