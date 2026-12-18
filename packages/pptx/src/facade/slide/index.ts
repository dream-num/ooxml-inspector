import type { ChartPart, ThemePart } from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import type { ShapeTreeObject } from '../../parts/common-slide/index.js';
import type { NotesSlidePart } from '../../parts/notes-slide/index.js';
import type { SlideLayoutPart } from '../../parts/slide-layout/index.js';
import type { SlideMasterPart } from '../../parts/slide-master/index.js';
import type { SlidePart } from '../../parts/slide/index.js';

/** 幻灯片及关联 Part 的模型入口。 @public */
export interface SlideParts {
    readonly slide: SlidePart;
    /** 按声明顺序收集所有兼容分支的普通图表，保留重复引用。 */
    charts(): readonly ChartPart[];
    /** 读取本页关联的备注页，无对应关系时返回 undefined。 */
    notesSlide(): NotesSlidePart | undefined;
    slideLayout(): SlideLayoutPart | undefined;
    slideMaster(): SlideMasterPart | undefined;
    /** 经版式和母版读取主题，不合并 themeOverride。 */
    theme(): ThemePart | undefined;
}

function* chartIds(objects: readonly ShapeTreeObject[]): IterableIterator<string> {
    for (const object of objects) {
        switch (object.type) {
            case 'graphicFrame':
                if (object.graphic.chartRId !== undefined) yield object.graphic.chartRId;
                break;
            case 'grpSp':
                yield* chartIds(object.children);
                break;
            case 'alternateContent':
                for (const choice of object.choices) yield* chartIds(choice.objects);
                if (object.fallback) yield* chartIds(object.fallback.objects);
                break;
        }
    }
}

/** 演示文稿中单个幻灯片条目的只读门面。 @public */
export class FSlide {
    /** 在 sldIdLst 中从 0 开始的位置。 */
    readonly index: number;
    readonly slideId: number;
    readonly path: string;
    readonly rawPart: Part;
    readonly parts: SlideParts;

    /** @internal */
    constructor(
        index: number,
        slideId: number,
        slide: SlidePart,
        loadChart: (rId: string) => ChartPart,
        related: Omit<SlideParts, 'slide' | 'charts'>,
    ) {
        this.index = index;
        this.slideId = slideId;
        this.path = slide.path;
        this.rawPart = slide.rawPart;
        let charts: readonly ChartPart[] | undefined;
        this.parts = {
            slide,
            ...related,
            charts: () => {
                charts ??= Array.from(chartIds(slide.cSld.spTree.children), loadChart);
                return charts;
            },
        };
    }

    xmlDocument(): XmlDocument {
        return this.parts.slide.xmlDocument();
    }
}
