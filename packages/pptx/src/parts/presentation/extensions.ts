import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { PRESENTATION_NS } from '../../common/namespace.js';
import type { PartParseContext } from '../../common/part-base.js';
import { trimXmlWs } from '../../common/xml-attr.js';
import { PptxError } from '../../errors.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import { type GuideListExtension, readGuideList } from '../shared/guides.js';
import { P14_NS } from '../shared/p14.js';
import { parseSlideId } from './slide-id.js';

/** 演示文稿的节。页标识按声明顺序保留，不解析为幻灯片关系。 @public */
export interface PresentationSection {
    readonly name: string;
    readonly id: string;
    readonly sldIdLst: readonly number[];
    readonly extLst: readonly UnknownExtension[] | undefined;
}

/** 演示文稿根级节列表扩展（MS-PPTX §2.2.5）。 @public */
export interface SectionListExtension {
    readonly type: 'sectionLst';
    readonly uri: string;
    readonly section: readonly PresentationSection[];
}

const GUID = /^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$/;

function readSections(r: XmlReader, uri: string, ctx: PartParseContext): SectionListExtension {
    const { path } = ctx;
    const ids = new Set<string>();
    const slides = new Set<number>();
    function fail(reason: string): never {
        throw new PptxError('INVALID_PRESENTATION', `${reason} in ${path}`, { path });
    }
    function readSlides() {
        const list: number[] = [];
        r.readChildren((tag) => {
            if (tag.namespace !== P14_NS) return;
            if (tag.name !== 'sldId') fail(`Unexpected <${tag.name}> in p14:sldIdLst`);
            const id =
                parseSlideId(tag.attr('id') ?? fail('Missing p14:sldId/@id')) ??
                fail('Invalid p14:sldId/@id');
            if (slides.has(id)) fail(`Duplicate slide ID ${id} in sectionLst`);
            slides.add(id);
            list.push(id);
            r.readChildren((child) => {
                if (child.namespace === P14_NS) fail(`Unexpected <${child.name}> in p14:sldId`);
            });
        });
        return list;
    }
    function readSection(tag: XmlStartTag): PresentationSection {
        const name = tag.attr('name') ?? fail('Missing section/@name');
        const raw = tag.attr('id') ?? fail('Missing section/@id');
        const id = trimXmlWs(raw);
        if (!GUID.test(id)) fail('Invalid section/@id');
        const key = id.toUpperCase();
        if (ids.has(key)) fail('Duplicate section/@id');
        ids.add(key);
        if (id !== key)
            ctx.warn(
                'INVALID_VALUE',
                `Non-standard section/@id ${JSON.stringify(raw)} in ${path}`,
                {
                    element: 'section',
                    attribute: 'id',
                    rawValue: raw,
                },
            );
        let sldIdLst: number[] | undefined;
        let extLst: readonly UnknownExtension[] | undefined;
        r.readChildren((child) => {
            if (child.namespace !== P14_NS) return;
            if (child.name === 'sldIdLst' && !sldIdLst) sldIdLst = readSlides();
            else if (child.name === 'extLst' && sldIdLst && !extLst) {
                if (child.attr('mod') !== undefined) fail('Unexpected mod on section/extLst');
                // MS-PPTX §5.1 的扩展项类型引用 Transitional 命名空间。
                extLst = readExtLst(r, PRESENTATION_NS, 'INVALID_PRESENTATION', path);
            } else fail(`Unexpected <${child.name}> in section`);
        });
        return { name, id, sldIdLst: sldIdLst ?? fail('Missing p14:sldIdLst'), extLst };
    }
    const section: PresentationSection[] = [];
    r.readChildren((tag) => {
        if (section.length || tag.namespace !== P14_NS || tag.name !== 'sectionLst')
            fail('Expected a single p14:sectionLst in ext');
        r.readChildren((child) => {
            if (child.namespace !== P14_NS) return;
            if (child.name !== 'section') fail(`Unexpected <${child.name}> in sectionLst`);
            section.push(readSection(child));
        });
        if (!section.length) fail('Empty p14:sectionLst');
    });
    if (!section.length) fail('Missing p14:sectionLst in ext');
    return { type: 'sectionLst', uri, section };
}

export function readPresentationExtensions(r: XmlReader, ns: string, ctx: PartParseContext) {
    const { path } = ctx;
    return readExtLst<GuideListExtension | SectionListExtension>(
        r,
        ns,
        'INVALID_PRESENTATION',
        path,
        (_reader, _tag, uri) => {
            switch (uri.toUpperCase()) {
                case '{EFAFB233-063F-42B5-8137-9DF3F51BA10A}':
                    return readGuideList(r, uri, 'sldGuideLst', 'INVALID_PRESENTATION', path);
                case '{2D200454-40CA-4A62-9FC3-DE9A4176ACB9}':
                    return readGuideList(r, uri, 'notesGuideLst', 'INVALID_PRESENTATION', path);
                case '{521415D9-36F7-43E2-AB2F-B90AF26B5E84}':
                    return readSections(r, uri, ctx);
                default:
                    return undefined;
            }
        },
    );
}
