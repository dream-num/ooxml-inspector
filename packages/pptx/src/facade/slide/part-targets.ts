import type { Part } from '@ooxml-inspector/opc';
import { isOfficeRelType } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import type {
    CommonSlideData,
    DiagramRelIds,
    NonVisualAppProps,
    ShapeTreeObject,
    SlideGraphic,
    SlideOleObject,
} from '../../parts/common-slide/index.js';
import type { SlidePart } from '../../parts/slide/index.js';

// 文件级关系按声明遍历，保留所有兼容分支，不依赖画布对象的分支选择。
function* shapes(
    objects: readonly ShapeTreeObject[],
): IterableIterator<Exclude<ShapeTreeObject, { type: 'alternateContent' | 'contentPart' }>> {
    for (const object of objects) {
        if (object.type === 'alternateContent') {
            for (const choice of object.choices) yield* shapes(choice.objects);
            if (object.fallback) yield* shapes(object.fallback.objects);
        } else if (object.type !== 'contentPart') {
            yield object;
            if (object.type === 'grpSp') yield* shapes(object.children);
        }
    }
}

function* oleObjects(entries: SlideGraphic['oleObjects']): IterableIterator<SlideOleObject> {
    for (const entry of entries) {
        if (entry.type === 'alternateContent') {
            for (const choice of entry.choices) yield* oleObjects(choice.oleObjects);
            if (entry.fallback) yield* oleObjects(entry.fallback.oleObjects);
        } else yield entry;
    }
}

export function* diagramIds(slide: SlidePart, key: keyof DiagramRelIds): IterableIterator<string> {
    for (const object of shapes(slide.cSld.spTree.children)) {
        if (object.type !== 'graphicFrame') continue;
        for (const ids of object.graphic.diagramRelIds) {
            const id = ids[key];
            if (id !== undefined) yield id;
        }
    }
}

export function* graphicIds(
    canvas: CommonSlideData,
    key: 'chartRId' | 'chartExRId',
): IterableIterator<string> {
    for (const object of shapes(canvas.spTree.children)) {
        if (object.type === 'graphicFrame' && object.graphic[key] !== undefined)
            yield object.graphic[key];
    }
}

type TargetKind = 'image' | 'OLE' | 'audio' | 'video' | 'quickTime' | 'media';

function matches(type: string, kind: TargetKind): boolean {
    switch (kind) {
        case 'OLE':
            return isOfficeRelType(type, 'oleObject') || isOfficeRelType(type, 'package');
        case 'quickTime':
            return isOfficeRelType(type, 'audio') || isOfficeRelType(type, 'video');
        case 'media':
            return type === 'http://schemas.microsoft.com/office/2007/relationships/media';
        default:
            return isOfficeRelType(type, kind);
    }
}

function collect(targets: Part[], source: Part, id: string, kind: TargetKind): void {
    const rel = source.relationship(id);
    if (!rel || !matches(rel.type, kind) || (kind === 'image' && rel.targetMode === 'External'))
        throw new PptxError(
            'INVALID_SLIDE',
            `Invalid ${kind} relationship ${JSON.stringify(id)} in ${source.path}`,
            { path: source.path },
        );
    // r:link 也可能指向包内文件，按关系的 TargetMode 判断。
    if (rel.targetMode === 'External') return;
    const target = source.resolveRel(id);
    if (!target)
        throw new PptxError(
            'INVALID_SLIDE',
            `Missing ${kind} target for ${JSON.stringify(id)} in ${source.path}`,
            { path: source.resolveRelTarget(id) ?? source.path },
        );
    targets.push(target);
}

export function readEmbeddedObjects(slide: SlidePart): readonly Part[] {
    const targets: Part[] = [];
    for (const object of shapes(slide.cSld.spTree.children)) {
        if (object.type !== 'graphicFrame') continue;
        for (const entry of oleObjects(object.graphic.oleObjects)) {
            if (entry.source.type === 'embed' && entry.rId !== undefined)
                collect(targets, slide.rawPart, entry.rId, 'OLE');
        }
    }
    return targets;
}

function collectMedia(targets: Part[], source: Part, props: NonVisualAppProps): void {
    const media = props.media;
    switch (media?.type) {
        case 'wavAudioFile':
            collect(targets, source, media.embed, 'audio');
            break;
        case 'audioFile':
            collect(targets, source, media.link, 'audio');
            break;
        case 'videoFile':
            collect(targets, source, media.link, 'video');
            break;
        case 'quickTimeFile':
            collect(targets, source, media.link, 'quickTime');
            break;
    }
    for (const ext of props.extLst) {
        if (ext.type !== 'media') continue;
        if (ext.embed !== undefined) collect(targets, source, ext.embed, 'media');
        if (ext.link !== undefined) collect(targets, source, ext.link, 'media');
    }
}

// OLE 预览图不在形状树的 children 中，仍有独立的图片和媒体声明。
function* shapesWithPreviews(slide: SlidePart) {
    for (const object of shapes([slide.cSld.spTree])) {
        yield object;
        if (object.type === 'graphicFrame') {
            for (const entry of oleObjects(object.graphic.oleObjects)) {
                if (entry.pic) yield entry.pic;
            }
        }
    }
}

export function readShapeMedia(slide: SlidePart): readonly Part[] {
    const targets: Part[] = [];
    for (const object of shapesWithPreviews(slide))
        collectMedia(targets, slide.rawPart, object.nvPr);
    return targets;
}

export function readEmbeddedPictures(slide: SlidePart, source: 'main' | 'svg'): readonly Part[] {
    const targets: Part[] = [];
    for (const object of shapesWithPreviews(slide)) {
        if (object.type !== 'pic') continue;
        const blip = object.blipFill.blip;
        if (!blip) continue;
        if (source === 'main') {
            if (blip.embed !== undefined) collect(targets, slide.rawPart, blip.embed, 'image');
            continue;
        }
        for (const entry of blip.extLst) {
            if (entry.type === 'svgBlip' && entry.embed !== undefined)
                collect(targets, slide.rawPart, entry.embed, 'image');
        }
    }
    return targets;
}
