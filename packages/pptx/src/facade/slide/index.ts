import type {
    ChartExPart,
    ChartPart,
    DiagramColorsPart,
    DiagramDataPart,
    DiagramDrawingPart,
    DiagramLayoutPart,
    DiagramQuickStylePart,
    ThemeOverridePart,
    ThemePart,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import type { LegacyCommentsPart } from '../../parts/legacy-comments/index.js';
import type { ModernCommentsPart } from '../../parts/modern-comments/types.js';
import type { NotesMasterPart } from '../../parts/notes-master/index.js';
import type { NotesSlidePart } from '../../parts/notes-slide/index.js';
import type { SlideLayoutPart } from '../../parts/slide-layout/index.js';
import type { SlideMasterPart } from '../../parts/slide-master/index.js';
import type { SlidePart } from '../../parts/slide/index.js';
import {
    graphicIds,
    readEmbeddedObjects,
    readEmbeddedPictures,
    readShapeMedia,
} from './part-targets.js';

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
    /** 按声明顺序读取各分支 p:pic 主图片的 r:embed 目标，包含 OLE 预览图，保留重复引用。 */
    embeddedPictures(): readonly Part[];
    /** 按声明顺序读取各分支 p:pic 中 SVG 扩展的嵌入目标，含 OLE 预览图。 */
    embeddedSvgPictures(): readonly Part[];
    /** 收集所有分支中 p:nvPr 声明的包内音视频目标，保留重复引用，不读取载荷或选择播放来源。 */
    shapeMedia(): readonly Part[];
    /** 按本页根扩展中的显式引用顺序读取现代批注 Part，保留重复引用。 */
    modernComments(): readonly ModernCommentsPart[];
    /** 当前页通过 comments 关系关联的传统批注，不查找作者。 */
    legacyComments(): LegacyCommentsPart | undefined;
    /** 按全部形状树分支中的 r:dm 声明顺序读取图示数据，保留重复引用。 */
    diagramData(): readonly DiagramDataPart[];
    /** 经图示数据扩展按声明顺序读取本页关联的绘图缓存。 */
    diagramDrawings(): readonly DiagramDrawingPart[];
    /** 按 r:lo 声明顺序读取布局定义，跳过未声明该属性的图示。 */
    diagramLayouts(): readonly DiagramLayoutPart[];
    /** 按 r:cs 声明顺序读取图示配色，跳过未声明该属性的图示。 */
    diagramColors(): readonly DiagramColorsPart[];
    /** 按 r:qs 声明顺序读取图示快速样式，跳过未声明该属性的图示。 */
    diagramQuickStyles(): readonly DiagramQuickStylePart[];
    /** 读取本页关联的备注页，无对应关系时返回 undefined。 */
    notesSlide(): NotesSlidePart | undefined;
    /** 仅读取本页备注页关联的备注母版。 */
    notesMaster(): NotesMasterPart | undefined;
    /** 仅读取本页经备注页和备注母版关联的主题。 */
    notesMasterTheme(): ThemePart | undefined;
    slideLayout(): SlideLayoutPart | undefined;
    slideMaster(): SlideMasterPart | undefined;
    /** 经版式和母版读取主题，不合并 themeOverride。 */
    theme(): ThemePart | undefined;
    /** 仅沿当前幻灯片的主题覆盖关系读取。 */
    themeOverride(): ThemeOverridePart | undefined;
    /** 仅读取当前版式声明的主题覆盖。 */
    slideLayoutThemeOverride(): ThemeOverridePart | undefined;
    /** 仅读取当前备注页声明的主题覆盖。 */
    notesSlideThemeOverride(): ThemeOverridePart | undefined;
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
        related: Omit<
            SlideParts,
            | 'slide'
            | 'charts'
            | 'chartExs'
            | 'embeddedObjects'
            | 'embeddedPictures'
            | 'embeddedSvgPictures'
            | 'shapeMedia'
        >,
    ) {
        this.index = index;
        this.slideId = slideId;
        this.slideNumber = slideNumber;
        this.hidden = slide.show === false;
        this.path = slide.path;
        this.rawPart = slide.rawPart;
        let chartExs: readonly ChartExPart[] | undefined;
        let charts: readonly ChartPart[] | undefined;
        let shapeMedia: readonly Part[] | undefined;
        let embeddedSvgPictures: readonly Part[] | undefined;
        let embeddedPictures: readonly Part[] | undefined;
        let embeddedObjects: readonly Part[] | undefined;
        this.parts = {
            slide,
            ...related,
            shapeMedia: () => {
                shapeMedia ??= readShapeMedia(slide);
                return shapeMedia;
            },
            embeddedPictures: () => {
                embeddedPictures ??= readEmbeddedPictures(slide, 'main');
                return embeddedPictures;
            },
            embeddedSvgPictures: () => {
                embeddedSvgPictures ??= readEmbeddedPictures(slide, 'svg');
                return embeddedSvgPictures;
            },
            embeddedObjects: () => {
                embeddedObjects ??= readEmbeddedObjects(slide);
                return embeddedObjects;
            },
            charts: () => {
                charts ??= Array.from(graphicIds(slide, 'chartRId'), loadChart);
                return charts;
            },
            chartExs: () => {
                chartExs ??= Array.from(graphicIds(slide, 'chartExRId'), loadChartEx);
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
