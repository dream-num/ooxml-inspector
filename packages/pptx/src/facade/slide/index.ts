import type { ChartExPart, ChartPart, ThemePart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import { isOfficeRelType } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import type { ShapeTreeObject, SlideGraphic } from '../../parts/common-slide/index.js';
import type { ModernCommentsPart } from '../../parts/modern-comments/types.js';
import type { NotesMasterPart } from '../../parts/notes-master/index.js';
import type { NotesSlidePart } from '../../parts/notes-slide/index.js';
import type { SlideLayoutPart } from '../../parts/slide-layout/index.js';
import type { SlideMasterPart } from '../../parts/slide-master/index.js';
import type { SlidePart } from '../../parts/slide/index.js';

import { wrapObjects } from './objects.js';
import type { FPicture, FShape, FSlideObject } from './objects.js';

/** 幻灯片及关联 Part 的模型入口。 @public */
export interface SlideParts {
    readonly slide: SlidePart;
    /** 按声明顺序收集所有兼容分支的普通图表，保留重复引用。 */
    charts(): readonly ChartPart[];
    /** 按声明顺序收集所有兼容分支的扩展图表，保留重复引用。 */
    chartExs(): readonly ChartExPart[];
    /** 按声明顺序读取 p:embed 引用的内部 OLE 对象或嵌入包，保留重复引用，不读取目标字节。 */
    embeddedObjects(): readonly Part[];
    /** 按本页根扩展中的显式引用顺序读取现代批注 Part，保留重复引用。 */
    modernComments(): readonly ModernCommentsPart[];
    /** 读取本页关联的备注页，无对应关系时返回 undefined。 */
    notesSlide(): NotesSlidePart | undefined;
    /** 仅读取本页备注页关联的备注母版。 */
    notesMaster(): NotesMasterPart | undefined;
    slideLayout(): SlideLayoutPart | undefined;
    slideMaster(): SlideMasterPart | undefined;
    /** 经版式和母版读取主题，不合并 themeOverride。 */
    theme(): ThemePart | undefined;
}

function* graphicIds(
    objects: readonly ShapeTreeObject[],
    key: 'chartRId' | 'chartExRId' | 'oleObjects',
): IterableIterator<string> {
    for (const object of objects) {
        switch (object.type) {
            case 'graphicFrame':
                if (key === 'oleObjects') yield* embeddedIds(object.graphic.oleObjects);
                else if (object.graphic[key] !== undefined) yield object.graphic[key];
                break;
            case 'grpSp':
                yield* graphicIds(object.children, key);
                break;
            case 'alternateContent':
                for (const choice of object.choices) yield* graphicIds(choice.objects, key);
                if (object.fallback) yield* graphicIds(object.fallback.objects, key);
                break;
        }
    }
}

function* embeddedIds(entries: SlideGraphic['oleObjects']): IterableIterator<string> {
    for (const entry of entries) {
        if (entry.type === 'alternateContent') {
            for (const choice of entry.choices) yield* embeddedIds(choice.oleObjects);
            if (entry.fallback) yield* embeddedIds(entry.fallback.oleObjects);
        } else if (entry.source.type === 'embed' && entry.rId !== undefined) yield entry.rId;
    }
}

function readEmbeddedObjects(slide: SlidePart): readonly Part[] {
    const source = slide.rawPart;
    const targets: Part[] = [];
    for (const id of graphicIds(slide.cSld.spTree.children, 'oleObjects')) {
        const rel = source.relationship(id);
        if (
            !rel ||
            !(isOfficeRelType(rel.type, 'oleObject') || isOfficeRelType(rel.type, 'package'))
        )
            throw new PptxError(
                'INVALID_SLIDE',
                `Invalid OLE relationship ${JSON.stringify(id)} in ${source.path}`,
                { path: source.path },
            );
        // ECMA-376 §15.2.10–11 允许外部目标，包内列表不访问或收录它们。
        if (rel.targetMode === 'External') continue;
        const target = source.resolveRel(id);
        if (!target)
            throw new PptxError(
                'INVALID_SLIDE',
                `Missing OLE target for ${JSON.stringify(id)} in ${source.path}`,
                { path: source.resolveRelTarget(id) ?? source.path },
            );
        targets.push(target);
    }
    return targets;
}

/** 演示文稿中单个幻灯片条目的只读门面。 @public */
export class FSlide {
    /** 在 sldIdLst 中从 0 开始的位置。 */
    readonly index: number;
    readonly slideId: number;
    /** 展示页码，隐藏页仍占号。 */
    readonly slideNumber: number;
    readonly hidden: boolean;
    readonly path: string;
    readonly rawPart: Part;
    readonly parts: SlideParts;

    private cachedObjects: readonly FSlideObject[] | undefined;
    private cachedShapes: readonly FShape[] | undefined;
    private cachedPictures: readonly FPicture[] | undefined;

    /** @internal */
    constructor(
        index: number,
        slideId: number,
        slideNumber: number,
        slide: SlidePart,
        private readonly strict: boolean,
        private readonly loadChart: (rId: string) => ChartPart,
        private readonly loadChartEx: (rId: string) => ChartExPart,
        related: Omit<SlideParts, 'slide' | 'charts' | 'chartExs' | 'embeddedObjects'>,
    ) {
        this.index = index;
        this.slideId = slideId;
        this.slideNumber = slideNumber;
        this.hidden = slide.show === false;
        this.path = slide.path;
        this.rawPart = slide.rawPart;
        let chartExs: readonly ChartExPart[] | undefined;
        let charts: readonly ChartPart[] | undefined;
        let embeddedObjects: readonly Part[] | undefined;
        this.parts = {
            slide,
            ...related,
            embeddedObjects: () => {
                embeddedObjects ??= readEmbeddedObjects(slide);
                return embeddedObjects;
            },
            charts: () => {
                charts ??= Array.from(
                    graphicIds(slide.cSld.spTree.children, 'chartRId'),
                    loadChart,
                );
                return charts;
            },
            chartExs: () => {
                chartExs ??= Array.from(
                    graphicIds(slide.cSld.spTree.children, 'chartExRId'),
                    loadChartEx,
                );
                return chartExs;
            },
        };
    }

    /** 按声明顺序展开兼容分支，保留组合层级。 */
    objects(): readonly FSlideObject[] {
        this.cachedObjects ??= wrapObjects(this.parts.slide.cSld.spTree.children, {
            strict: this.strict,
            rawPart: this.rawPart,
            loadChart: this.loadChart,
            loadChartEx: this.loadChartEx,
        });
        return this.cachedObjects;
    }

    /** 仅返回顶层形状。 */
    shapes(): readonly FShape[] {
        this.cachedShapes ??= this.objects().filter((object) => object.kind === 'shape');
        return this.cachedShapes;
    }

    /** 仅返回顶层图片。 */
    pictures(): readonly FPicture[] {
        this.cachedPictures ??= this.objects().filter((object) => object.kind === 'picture');
        return this.cachedPictures;
    }

    xmlDocument(): XmlDocument {
        return this.parts.slide.xmlDocument();
    }
}
