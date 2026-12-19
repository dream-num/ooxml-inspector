import { strToU8 } from 'fflate';
import { expect, it, vi } from 'vitest';
import { OFFICE_REL_STRICT_NS } from '../../../src/common/namespace.js';
import { deck, graphicFrame, group, nv, rel, slide } from './slide-deck.js';

const mediaNs = 'http://schemas.microsoft.com/office/2007/relationships';
function extension(attrs: string) {
    return `<p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ${attrs}/></p:ext></p:extLst>`;
}
function props(base: string, body: string) {
    return base.replace('<p:nvPr/>', `<p:nvPr>${body}</p:nvPr>`);
}
function pic(body: string) {
    return `<p:pic>${props(nv('Pic'), body)}<p:blipFill/><p:spPr/></p:pic>`;
}
it.each([true, false])(
    '收集组合与所有分支中的内部媒体，保留顺序与重复引用，Strict=%s',
    (strict) => {
        const video = pic(
            `<a:videoFile r:link="video"/>${extension('r:link="extB" r:embed="extA"')}`,
        );
        const audio = pic('<a:audioFile r:link="audio"/>');
        const children = `<p:grpSp>${props(group, '<a:wavAudioFile r:embed="audio"/>')}<mc:AlternateContent><mc:Choice Requires="cx">${video}</mc:Choice><mc:Fallback>${audio}</mc:Fallback></mc:AlternateContent></p:grpSp>`;
        const pres = deck({
            first: slide(children, strict),
            chartRel:
                rel('audio', 'audio', '../a.xml', false, OFFICE_REL_STRICT_NS) +
                rel('video', 'video', '../b.xml') +
                rel('extA', 'media', '../A.XML', false, mediaNs) +
                rel('extB', 'media', '../b.xml', false, mediaNs),
            chartB: strToU8('not XML'),
        });
        const b = pres.rawPackage.part('/b.xml');
        const page = pres.slideAt(0);
        if (!page || !b) expect.fail('缺少媒体或幻灯片');
        const bytes = vi.spyOn(b, 'bytes');
        const targets = page.parts.shapeMedia();
        expect(targets.map((p) => p.path)).toEqual([
            '/a.xml',
            '/b.xml',
            '/a.xml',
            '/b.xml',
            '/a.xml',
        ]);
        expect(targets[0]).toBe(targets[2]);
        expect(targets[1]).toBe(b);
        expect(page.parts.shapeMedia()).toBe(targets);
        expect(bytes).not.toHaveBeenCalled();
    },
);
it('根组合与 OLE 预览图的 QuickTime 声明可分别指向音频和视频', () => {
    const preview = pic('<a:quickTimeFile r:link="v"/>');
    const frame = graphicFrame(`<p:oleObj r:id="unrelated"><p:embed/>${preview}</p:oleObj>`);
    const page = deck({
        first: strToU8(
            props(new TextDecoder().decode(slide(frame)), '<a:quickTimeFile r:link="sound"/>'),
        ),
        chartRel: rel('sound', 'audio', '../a.xml') + rel('v', 'video', '../b.xml'),
    }).slideAt(0);
    expect(page?.parts.shapeMedia().map((p) => p.path)).toEqual(['/a.xml', '/b.xml']);
});
it('跳过 CD、无引用扩展、外部目标和未引用关系', () => {
    const objects =
        pic(`<a:audioCd><a:st track="1"/><a:end track="2"/></a:audioCd>${extension('')}`) +
        pic(`<a:audioFile r:link="ext"/>${extension('r:link="extM"')}`);
    const page = deck({
        objects,
        chartRel:
            rel('ext', 'audio', 'https://example.org/audio', true) +
            rel('extM', 'media', 'https://example.org/clip', true, mediaNs) +
            rel('extra', 'video', '../a.xml'),
    }).slideAt(0);
    expect(page?.parts.shapeMedia()).toEqual([]);
});
it.each([
    ['<a:videoFile r:link="ok"/>', '/pages/one.xml'],
    ['<a:audioFile r:link="missing"/>', '/pages/one.xml'],
    [extension('r:embed="valid" r:link=""'), '/pages/one.xml'],
    [extension('r:embed="bad"'), '/pages/one.xml'],
    [extension('r:link="absent"'), '/missing.bin'],
])('按需报告媒体关系异常且失败可重试 %s', (invalid, path) => {
    const page = deck({
        objects: pic('<a:audioFile r:link="ok"/>') + pic(invalid),
        chartRel:
            rel('ok', 'audio', '../a.xml') +
            rel('valid', 'media', '../b.xml', false, mediaNs) +
            rel('bad', 'media', '../b.xml') +
            rel('absent', 'media', '../missing.bin', false, mediaNs),
    }).slideAt(0);
    if (!page) expect.fail('缺少幻灯片');
    const lookup = vi.spyOn(page.rawPart, 'relationship');
    expect(page.parts.charts()).toEqual([]);
    for (let i = 0; i < 2; i++) {
        lookup.mockClear();
        expect(() => page.parts.shapeMedia()).toThrow(
            expect.objectContaining({ code: 'INVALID_SLIDE', path }),
        );
        expect(lookup).toHaveBeenCalledWith('ok');
    }
});
