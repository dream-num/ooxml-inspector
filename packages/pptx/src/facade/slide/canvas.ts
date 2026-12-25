import type {
    ChartExPart,
    ChartPart,
    ThemeOverridePart,
    ThemePart,
} from '@ooxml-inspector/drawingml';
import type { Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import type { XmlPartModel } from '../../common/part-base.js';
import type { CommonSlideData } from '../../parts/common-slide/index.js';
import type { NotesMasterPart } from '../../parts/notes-master/index.js';
import type { NotesSlidePart } from '../../parts/notes-slide/index.js';
import type { SlideLayoutPart, SlideLayoutType } from '../../parts/slide-layout/index.js';
import type { SlideMasterPart } from '../../parts/slide-master/index.js';
import {
    type FPicture,
    type FShape,
    type FSlideObject,
    type ObjectContext,
    wrapObjects,
} from './objects.js';
import { graphicIds } from './part-targets.js';

/** 各画布只展开自身的形状树，不合并上层占位符。 */
export abstract class Canvas {
    readonly path: string;
    readonly rawPart: Part;
    private cachedObjects: readonly FSlideObject[] | undefined;
    private cachedShapes: readonly FShape[] | undefined;
    private cachedPictures: readonly FPicture[] | undefined;

    protected constructor(
        private readonly model: XmlPartModel & { readonly cSld: CommonSlideData },
        private readonly context: ObjectContext,
    ) {
        this.path = model.path;
        this.rawPart = model.rawPart;
    }

    /** 按声明顺序展开兼容分支，保留组合层级。 */
    objects(): readonly FSlideObject[] {
        this.cachedObjects ??= wrapObjects(this.model.cSld.spTree.children, this.context);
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

    /** 按需读取宿主 Part 的完整 XML 树。 */
    xmlDocument(): XmlDocument {
        return this.model.xmlDocument();
    }
}

/** 文件级入口保留全部兼容分支，只有全部目标加载成功才缓存列表。 */
export function chartParts(canvas: CommonSlideData, context: ObjectContext) {
    let charts: readonly ChartPart[] | undefined;
    let chartExs: readonly ChartExPart[] | undefined;
    return {
        charts: () => {
            charts ??= Array.from(graphicIds(canvas, 'chartRId'), context.loadChart);
            return charts;
        },
        chartExs: () => {
            chartExs ??= Array.from(graphicIds(canvas, 'chartExRId'), context.loadChartEx);
            return chartExs;
        },
    };
}

/** 版式及其直接关联的 Part 模型入口。 @public */
export interface SlideLayoutParts {
    readonly slideLayout: SlideLayoutPart;
    slideMaster(): SlideMasterPart | undefined;
    themeOverride(): ThemeOverridePart | undefined;
    /** 收集所有兼容分支中的普通图表，保留重复引用。 */
    charts(): readonly ChartPart[];
    /** 收集所有兼容分支中的扩展图表，保留重复引用。 */
    chartExs(): readonly ChartExPart[];
}

/** 幻灯片版式画布，按 ECMA-376 §19.3.1.39 补全省略的类型与布尔属性。 @public */
export class FSlideLayout extends Canvas {
    /** cSld 的原始名称，省略与空字符串有别。 */
    readonly name: string | undefined;
    readonly type: SlideLayoutType;
    readonly showMasterSp: boolean;
    readonly preserve: boolean;
    readonly userDrawn: boolean;
    readonly parts: SlideLayoutParts;

    /** @internal */
    constructor(
        slideLayout: SlideLayoutPart,
        context: ObjectContext,
        private readonly loadMaster: () => FSlideMaster | undefined,
        themeOverride: SlideLayoutParts['themeOverride'],
    ) {
        super(slideLayout, context);
        this.name = slideLayout.cSld.name;
        this.type = slideLayout.type ?? 'cust';
        this.showMasterSp = slideLayout.showMasterSp ?? true;
        this.preserve = slideLayout.preserve === true;
        this.userDrawn = slideLayout.userDrawn === true;
        this.parts = {
            slideLayout,
            slideMaster: () => loadMaster()?.parts.slideMaster,
            themeOverride,
            ...chartParts(slideLayout.cSld, context),
        };
    }

    /** 仅沿版式自身的 slideMaster 关系读取，无关系时返回 undefined。 */
    master(): FSlideMaster | undefined {
        return this.loadMaster();
    }
}

/** 幻灯片母版及其关联的 Part 模型入口。 @public */
export interface SlideMasterParts {
    readonly slideMaster: SlideMasterPart;
    /** 按 sldLayoutIds 顺序读取，保留重复引用。 */
    slideLayouts(): readonly SlideLayoutPart[];
    theme(): ThemePart | undefined;
}

/** 幻灯片母版画布。 @public */
export class FSlideMaster extends Canvas {
    readonly name: string | undefined;
    readonly preserve: boolean;
    readonly parts: SlideMasterParts;
    private cachedLayouts: readonly FSlideLayout[] | undefined;

    /** @internal */
    constructor(
        slideMaster: SlideMasterPart,
        context: ObjectContext,
        private readonly loadLayout: (rId: string) => FSlideLayout,
        theme: SlideMasterParts['theme'],
    ) {
        super(slideMaster, context);
        this.name = slideMaster.cSld.name;
        this.preserve = slideMaster.preserve === true;
        let layouts: readonly SlideLayoutPart[] | undefined;
        this.parts = {
            slideMaster,
            slideLayouts: () => {
                layouts ??= this.layouts().map((layout) => layout.parts.slideLayout);
                return layouts;
            },
            theme,
        };
    }

    /** 按本母版的版式声明顺序读取，保留重复引用。 */
    layouts(): readonly FSlideLayout[] {
        this.cachedLayouts ??= this.parts.slideMaster.sldLayoutIds.map(({ rId }) =>
            this.loadLayout(rId),
        );
        return this.cachedLayouts;
    }
}

/** 备注页、备注母版及主题的 Part 模型入口。 @public */
export interface NotesSlideParts {
    readonly notesSlide: NotesSlidePart;
    notesMaster(): NotesMasterPart | undefined;
    /** 仅沿当前备注页关联的备注母版查找主题。 */
    notesMasterTheme(): ThemePart | undefined;
    themeOverride(): ThemeOverridePart | undefined;
}

/** 备注页画布，正文与页码等占位符分别由形状提供。 @public */
export class FNotesSlide extends Canvas {
    readonly showMasterSp: boolean;
    /** @internal */
    constructor(
        readonly parts: NotesSlideParts,
        context: ObjectContext,
    ) {
        super(parts.notesSlide, context);
        this.showMasterSp = parts.notesSlide.showMasterSp ?? true;
    }
}
