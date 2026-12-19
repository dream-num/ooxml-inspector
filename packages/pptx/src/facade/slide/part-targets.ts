import type { Part } from '@ooxml-inspector/opc';
import { isOfficeRelType } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import type {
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

export function* graphicIds(
    slide: SlidePart,
    key: 'chartRId' | 'chartExRId',
): IterableIterator<string> {
    for (const object of shapes(slide.cSld.spTree.children)) {
        if (object.type === 'graphicFrame' && object.graphic[key] !== undefined)
            yield object.graphic[key];
    }
}

type TargetKind = 'OLE' | 'audio' | 'video' | 'quickTime' | 'media';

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
    if (!rel || !matches(rel.type, kind))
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

export function readShapeMedia(slide: SlidePart): readonly Part[] {
    const targets: Part[] = [];
    for (const object of shapes([slide.cSld.spTree])) {
        collectMedia(targets, slide.rawPart, object.nvPr);
        if (object.type === 'graphicFrame') {
            for (const entry of oleObjects(object.graphic.oleObjects)) {
                if (entry.pic) collectMedia(targets, slide.rawPart, entry.pic.nvPr);
            }
        }
    }
    return targets;
}
