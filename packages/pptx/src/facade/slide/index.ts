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
import type { PresentationAuthor } from '../../parts/authors/index.js';
import type { LegacyCommentAuthor, LegacyCommentsPart } from '../../parts/legacy-comments/index.js';
import type { ModernCommentsPart } from '../../parts/modern-comments/types.js';
import type { NotesMasterPart } from '../../parts/notes-master/index.js';
import type { NotesSlidePart } from '../../parts/notes-slide/index.js';
import type { SlideLayoutPart } from '../../parts/slide-layout/index.js';
import type { SlideMasterPart } from '../../parts/slide-master/index.js';
import type { SlidePart } from '../../parts/slide/index.js';
import { readEmbeddedObjects, readEmbeddedPictures, readShapeMedia } from './part-targets.js';

import { Canvas, type FNotesSlide, type FSlideLayout, chartParts } from './canvas.js';
import {
    type FLegacyComment,
    type FModernComment,
    buildLegacyComments,
    buildModernComments,
} from './comments.js';
import type { ObjectContext } from './objects.js';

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
export class FSlide extends Canvas {
    /** 在 sldIdLst 中从 0 开始的位置。 */
    readonly index: number;
    readonly slideId: number;
    /** 展示页码，隐藏页仍占号。 */
    readonly slideNumber: number;
    readonly hidden: boolean;
    readonly parts: SlideParts;
    private cachedLegacyComments: readonly FLegacyComment[] | undefined;
    private cachedModernComments: readonly FModernComment[] | undefined;

    /** @internal */
    constructor(
        index: number,
        slideId: number,
        slideNumber: number,
        slide: SlidePart,
        context: ObjectContext,
        private readonly loadLayout: () => FSlideLayout | undefined,
        private readonly loadNotes: () => FNotesSlide | undefined,
        private readonly findLegacyAuthor: (id: number) => LegacyCommentAuthor | undefined,
        private readonly findAuthor: (id: string) => PresentationAuthor | undefined,
        related: Pick<
            SlideParts,
            | 'themeOverride'
            | 'modernComments'
            | 'legacyComments'
            | 'diagramData'
            | 'diagramDrawings'
            | 'diagramLayouts'
            | 'diagramColors'
            | 'diagramQuickStyles'
        >,
    ) {
        super(slide, context);
        this.index = index;
        this.slideId = slideId;
        this.slideNumber = slideNumber;
        this.hidden = slide.show === false;
        let shapeMedia: readonly Part[] | undefined;
        let embeddedSvgPictures: readonly Part[] | undefined;
        let embeddedPictures: readonly Part[] | undefined;
        let embeddedObjects: readonly Part[] | undefined;
        this.parts = {
            slide,
            ...related,
            ...chartParts(slide.cSld, context),
            slideLayout: () => loadLayout()?.parts.slideLayout,
            slideMaster: () => loadLayout()?.parts.slideMaster(),
            theme: () => loadLayout()?.master()?.parts.theme(),
            slideLayoutThemeOverride: () => loadLayout()?.parts.themeOverride(),
            notesSlide: () => loadNotes()?.parts.notesSlide,
            notesMaster: () => loadNotes()?.parts.notesMaster(),
            notesMasterTheme: () => loadNotes()?.parts.notesMasterTheme(),
            notesSlideThemeOverride: () => loadNotes()?.parts.themeOverride(),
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
        };
    }

    /** 按文档顺序读取并缓存传统批注。无批注返回空数组，作者缺失时抛出 INVALID_COMMENTS。 */
    legacyComments(): readonly FLegacyComment[] {
        this.cachedLegacyComments ??= buildLegacyComments(
            this.parts.legacyComments(),
            this.findLegacyAuthor,
        );
        return this.cachedLegacyComments;
    }

    /** 按 Part 引用和文档顺序汇总并缓存现代批注及回复。无批注返回空数组，允许作者缺失。 */
    modernComments(): readonly FModernComment[] {
        this.cachedModernComments ??= buildModernComments(
            this.parts.modernComments(),
            this.findAuthor,
        );
        return this.cachedModernComments;
    }

    /** 仅沿本页的 slideLayout 关系读取，无关系时返回 undefined。 */
    layout(): FSlideLayout | undefined {
        return this.loadLayout();
    }

    /** 仅沿本页的 notesSlide 关系读取，无关系时返回 undefined。 */
    notesSlide(): FNotesSlide | undefined {
        return this.loadNotes();
    }
}
