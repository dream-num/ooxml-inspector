import type {
    DrawingCoordinate,
    DrawingPoint2D,
    DrawingScale2D,
    DrawingSize2D,
} from '@ooxml-inspector/drawingml';
import type { XmlPartModel } from '../../common/part-base.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

export const views = [
    'sldView',
    'sldMasterView',
    'notesView',
    'handoutView',
    'notesMasterView',
    'outlineView',
    'sldSorterView',
    'sldThumbnailView',
] as const;
export const states = ['minimized', 'restored', 'maximized'] as const;

interface WithExtensions {
    readonly extLst: readonly UnknownExtension[];
}

/** 普通视图窗格比例，sz 为千分之一百分点。 @public */
export interface NormalViewPortion {
    readonly sz: number;
    readonly autoAdjust: boolean | undefined;
}

/** 普通视图的分隔条和窗格。 @public */
export interface NormalViewProperties extends WithExtensions {
    readonly showOutlineIcons: boolean | undefined;
    readonly snapVertSplitter: boolean | undefined;
    readonly vertBarState: (typeof states)[number] | undefined;
    readonly horzBarState: (typeof states)[number] | undefined;
    readonly preferSingleView: boolean | undefined;
    readonly restoredLeft: NormalViewPortion;
    readonly restoredTop: NormalViewPortion;
}

/** 公共视图缩放与原点。 @public */
export interface CommonViewProperties {
    readonly varScale: boolean | undefined;
    readonly scale: DrawingScale2D;
    readonly origin: DrawingPoint2D;
}

/** 视图参考线，保留原始位置声明。 @public */
export interface ViewGuide {
    readonly orient: 'horz' | 'vert' | undefined;
    readonly pos: DrawingCoordinate | undefined;
}

/** 幻灯片和备注视图共用的对齐与参考线设置。 @public */
export interface CommonSlideViewProperties {
    readonly snapToGrid: boolean | undefined;
    readonly snapToObjects: boolean | undefined;
    readonly showGuides: boolean | undefined;
    readonly cViewPr: CommonViewProperties;
    readonly guideLst: readonly ViewGuide[] | undefined;
}

/** 幻灯片或备注视图。 @public */
export interface SlideViewProperties extends WithExtensions {
    readonly cSldViewPr: CommonSlideViewProperties;
}

/** 备注文本视图。 @public */
export interface NotesTextViewProperties extends WithExtensions {
    readonly cViewPr: CommonViewProperties;
}

/** 大纲视图中的单页声明。 @public */
export interface OutlineViewSlideEntry {
    readonly rId: string;
    readonly collapse: boolean | undefined;
}

/** 大纲视图，不解析幻灯片目标。 @public */
export interface OutlineViewProperties extends WithExtensions {
    readonly cViewPr: CommonViewProperties;
    readonly sldLst: readonly OutlineViewSlideEntry[] | undefined;
}

/** 幻灯片浏览视图。 @public */
export interface SlideSorterViewProperties extends WithExtensions {
    readonly cViewPr: CommonViewProperties;
    readonly showFormatting: boolean | undefined;
}

/** 演示文稿视图属性（p:viewPr），不推算窗口的实际显示状态。 @public */
export interface ViewPropertiesPart extends XmlPartModel, WithExtensions {
    readonly lastView: (typeof views)[number] | undefined;
    readonly showComments: boolean | undefined;
    readonly normalViewPr: NormalViewProperties | undefined;
    readonly slideViewPr: SlideViewProperties | undefined;
    readonly outlineViewPr: OutlineViewProperties | undefined;
    readonly notesTextViewPr: NotesTextViewProperties | undefined;
    readonly sorterViewPr: SlideSorterViewProperties | undefined;
    readonly notesViewPr: SlideViewProperties | undefined;
    readonly gridSpacing: DrawingSize2D | undefined;
}
