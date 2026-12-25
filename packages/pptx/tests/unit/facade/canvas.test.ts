import {
    DRAWINGML_CHART_EX_NS,
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
} from '@ooxml-inspector/drawingml';
import { XmlDocument } from '@ooxml-inspector/xml';
import { strToU8 } from 'fflate';
import { describe, expect, it, vi } from 'vitest';
import { PRESENTATION_STRICT_NS } from '../../../src/common/namespace.js';
import { FNotesSlide, FSlideLayout, FSlideMaster, FTable } from '../../../src/index.js';
import { canvas, slots, xml } from '../layout-master.js';
import { chartExRel, deck, frame, graphicFrame, group, nv, rel, rels } from './slide-deck.js';

const picture = `<p:pic>${nv('Pic')}<p:blipFill><a:blip r:embed="img" r:link="link"/></p:blipFill><p:spPr/></p:pic>`;
const content = `<p:grpSp>${group}<p:contentPart r:id="data"/></p:grpSp>`;
const table = graphicFrame(
    '<a:tbl><a:tblGrid><a:gridCol w="2"/></a:tblGrid><a:tr h="1"><a:tc/></a:tr></a:tbl>',
);
const charts = frame('chart') + frame('ex', 'cx');
const shape = (name: string) =>
    `<p:sp>${nv('Sp').replace('name=""', `name="${name}"`)}<p:spPr/></p:sp>`;
const branches = `<mc:AlternateContent xmlns:s="${PRESENTATION_STRICT_NS}">
    <mc:Choice Requires="s">${shape('Strict')}${charts}</mc:Choice>
    <mc:Fallback>${shape('Transitional')}${charts}</mc:Fallback>
</mc:AlternateContent>`;

// 主文稿与幻灯片为 Transitional，母版与版式使用相反的变体，单页关系独立于主文稿声明。
function containers({ strict = false, broken = false, explicit = false } = {}) {
    function host(root: string, variant: boolean, attrs = '', tail = '') {
        const namespaces = `xmlns:c="${variant ? DRAWINGML_CHART_STRICT_NS : DRAWINGML_CHART_NS}" xmlns:cx="${DRAWINGML_CHART_EX_NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`;
        const tree = canvas.replace(
            '</p:spTree>',
            `${branches}${table}${picture}${content}</p:spTree>`,
        );
        return strToU8(
            xml(
                root,
                (explicit ? tree.replace('<p:cSld>', '<p:cSld name="">') : tree) + tail,
                `${namespaces} ${explicit ? attrs : ''}`,
                variant,
            ),
        );
    }
    function targets(name: string) {
        if (broken) return rel('img', 'image', 'missing.xml') + rel('link', 'slide', 'a.xml');
        return (
            rel('img', 'image', name) +
            rel('link', 'image', name) +
            rel('data', 'customXml', name) +
            rel('chart', 'chart', 'A.XML') +
            chartExRel('ex', 'ex.xml')
        );
    }
    const pres = deck({
        objects: frame('a') + frame('alias', 'cx'),
        chartRel:
            chartExRel('alias', '../EX.XML') +
            rel('l', 'slideLayout', '../L.XML') +
            rel('n', 'notesSlide', '../n.xml'),
        extraParts: {
            '_rels/second.xml.rels': rels(rel('l', 'slideLayout', 'l.xml')),
            'l.xml': host(
                'sldLayout',
                strict,
                'type="blank" preserve="1" showMasterSp="0" userDrawn="1"',
            ),
            'm.xml': host('sldMaster', !strict, 'preserve="true"', `<p:clrMap ${slots}/>`),
            'n.xml': host('notes', strict, 'showMasterSp="false"'),
            '_rels/l.xml.rels': rels(rel('m', 'slideMaster', 'm.xml') + targets('l-image.xml')),
            '_rels/m.xml.rels': rels(targets('m-image.xml')),
            '_rels/n.xml.rels': rels(targets('n-image.xml')),
            'l-image.xml': strToU8('L'),
            'm-image.xml': strToU8('M'),
            'n-image.xml': strToU8('N'),
        },
    });
    const slide = pres.slideAt(0);
    const layout = slide?.layout();
    const master = layout?.master();
    const notes = slide?.notesSlide();
    if (!slide || !layout || !master || !notes) expect.fail('缺少画布');
    return { pres, slide, layout, master, notes };
}

describe('版式、母版与备注页画布', () => {
    it('单页可独立导航，按规范路径共享，列表不扫描未声明的关系', () => {
        const { pres, slide, layout, master, notes } = containers();
        expect(pres.slideMasters()).toEqual([]);
        expect(pres.slideLayouts()).toEqual([]);
        expect(master.layouts()).toEqual([]);
        expect(deck().slideAt(0)?.layout()).toBeUndefined();
        expect(pres.slideAt(1)?.layout()).toBe(layout);
        expect(pres.slideAt(1)?.layout()?.master()).toBe(master);
        expect(layout).toBeInstanceOf(FSlideLayout);
        expect(master).toBeInstanceOf(FSlideMaster);
        expect(notes).toBeInstanceOf(FNotesSlide);
        expect(layout).toMatchObject({
            name: undefined,
            type: 'cust',
            showMasterSp: true,
            preserve: false,
            userDrawn: false,
        });
        expect(master).toMatchObject({ name: undefined, preserve: false });
        expect(notes.showMasterSp).toBe(true);
        expect(layout.parts.slideLayout.type).toBeUndefined();
        expect(notes.parts.notesSlide.showMasterSp).toBeUndefined();
        for (const [host, model] of [
            [layout, slide.parts.slideLayout()],
            [master, slide.parts.slideMaster()],
            [notes, slide.parts.notesSlide()],
        ] as const) {
            expect(host).not.toHaveProperty('partModel');
            expect(host.rawPart).toBe(model?.rawPart);
            expect(host.xmlDocument()).toBe(model?.xmlDocument());
        }
    });

    it('保留空名称和显式属性', () => {
        const { layout, master, notes } = containers({ explicit: true });
        expect(layout).toMatchObject({
            name: '',
            type: 'blank',
            showMasterSp: false,
            preserve: true,
            userDrawn: true,
        });
        expect(master).toMatchObject({ name: '', preserve: true });
        expect(notes.showMasterSp).toBe(false);
    });

    it.each([true, false])(
        '按各自根选择 MCE，按宿主解析关系并共享图表，版式 Strict=%s',
        (strict) => {
            const spy = vi.spyOn(XmlDocument, 'parseBytes');
            try {
                const { slide, layout, master, notes } = containers({ strict });
                const [chart] = slide.parts.charts();
                const [ex] = slide.parts.chartExs();
                expect(chart?.path).toBe('/a.xml');
                expect(ex?.path).toBe('/ex.xml');
                for (const [host, variant, path] of [
                    [layout, strict, '/l-image.xml'],
                    [master, !strict, '/m-image.xml'],
                    [notes, strict, '/n-image.xml'],
                ] as const) {
                    const objects = host.objects();
                    expect(host.objects()).toBe(objects);
                    expect(host.shapes()).toBe(host.shapes());
                    expect(host.pictures()).toBe(host.pictures());
                    expect(host.shapes().map((s) => s.name)).toEqual([
                        variant ? 'Strict' : 'Transitional',
                    ]);
                    expect(host.pictures()).toHaveLength(1);
                    expect(host.pictures()[0]).toBe(objects[4]);
                    const image = host.pictures()[0]?.imagePart();
                    expect(image?.path).toBe(path);
                    expect(host.pictures()[0]?.imageLink()).toBe(path);
                    const group = objects[5];
                    const ref = group?.kind === 'group' && group.children()[0];
                    if (!ref || ref.kind !== 'contentPart') expect.fail('缺少组合内引用');
                    expect(ref.targetPart()).toBe(image);
                    const frames = objects.filter((o) => o.kind === 'graphicFrame');
                    expect(frames[0]?.chart()).toBe(chart);
                    expect(frames[1]?.chartEx()).toBe(ex);
                    expect(frames[2]?.table()).toBeInstanceOf(FTable);
                    expect(frames[2]?.table()?.cell(0, 0)?.gridSpan).toBe(1);
                }
                expect(layout.parts.charts()).toBe(layout.parts.charts());
                expect(layout.parts.chartExs()).toBe(layout.parts.chartExs());
                expect(layout.parts.charts()).toEqual([chart, chart]);
                expect(layout.parts.chartExs()).toEqual([ex, ex]);
                expect(spy).not.toHaveBeenCalled();
            } finally {
                spy.mockRestore();
            }
        },
    );

    it('损坏关系仅在访问时按宿主或图表报错，失败不缓存', () => {
        const { layout, master, notes } = containers({ broken: true });
        function retry(load: () => unknown, code: string, path: string) {
            const run = vi.fn(load);
            const name = code === 'INVALID_CHART' ? 'DrawingMlError' : 'PptxError';
            for (let i = 0; i < 2; i++)
                expect(run).toThrow(expect.objectContaining({ name, code, path }));
            expect(run.mock.results[1]?.value).not.toBe(run.mock.results[0]?.value);
        }
        for (const [host, code] of [
            [layout, 'INVALID_SLIDE_LAYOUT'],
            [master, 'INVALID_SLIDE_MASTER'],
            [notes, 'INVALID_NOTES_SLIDE'],
        ] as const) {
            const picture = host.pictures()[0];
            const group = host.objects().find((o) => o.kind === 'group');
            const ref = group?.children()[0];
            const frames = host.objects().filter((o) => o.kind === 'graphicFrame');
            if (!picture || ref?.kind !== 'contentPart') expect.fail('缺少图片或内容引用');
            retry(() => picture.imagePart(), code, '/missing.xml');
            retry(() => picture.imageLink(), code, host.path);
            retry(() => ref.targetPart(), code, host.path);
            retry(() => frames[0]?.chart(), 'INVALID_CHART', host.path);
            retry(() => frames[1]?.chartEx(), 'INVALID_CHART', host.path);
        }
        retry(layout.parts.charts, 'INVALID_CHART', layout.path);
        retry(layout.parts.chartExs, 'INVALID_CHART', layout.path);
    });
});
