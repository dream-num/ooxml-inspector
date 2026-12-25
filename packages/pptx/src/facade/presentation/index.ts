import {
    DrawingMlError,
    PartStore,
    parseChartColorStylePart,
    parseChartDrawingPart,
    parseChartExPart,
    parseChartPart,
    parseChartStylePart,
    parseDiagramColorsPart,
    parseDiagramDataPart,
    parseDiagramDrawingPart,
    parseDiagramLayoutPart,
    parseDiagramQuickStylePart,
    parseTableStylesPart,
    parseThemeOverridePart,
    parseThemePart,
} from '@ooxml-inspector/drawingml';
import type {
    ChartColorStylePart,
    ChartDrawingPart,
    ChartExPart,
    ChartPart,
    ChartStylePart,
    DiagnosticPart,
    DiagramDrawingPart,
    PartDiagnostic,
    TableStylesPart,
    ThemeOverridePart,
    ThemePart,
} from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import type { CoreProperties, OpenPackageOptions, Package, Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import {
    type LegacyCommentAuthor,
    type LegacyCommentAuthorsPart,
    parseLegacyCommentAuthorsPart,
    parseLegacyCommentsPart,
} from '../../parts/legacy-comments/index.js';
import { type TagsPart, parseTagsPart } from '../../parts/tags/index.js';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS, isOfficeRelType } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import {
    type AuthorsPart,
    type PresentationAuthor,
    parseAuthorsPart,
} from '../../parts/authors/index.js';
import {
    type CustomPropertiesPart,
    type ExtendedPropertiesPart,
    parseCustomPropertiesPart,
    parseExtendedPropertiesPart,
} from '../../parts/doc-props/index.js';
import { parseHandoutMasterPart } from '../../parts/handout-master/index.js';
import type { HandoutMasterPart } from '../../parts/handout-master/index.js';
import { parseModernCommentsPart } from '../../parts/modern-comments/index.js';
import type { ModernCommentsPart } from '../../parts/modern-comments/types.js';
import { parseNotesMasterPart } from '../../parts/notes-master/index.js';
import type { NotesMasterPart } from '../../parts/notes-master/index.js';
import { parseNotesSlidePartWithVariant } from '../../parts/notes-slide/index.js';
import {
    type PresentationPropertiesPart,
    parsePresentationPropertiesPart,
} from '../../parts/presentation-properties/index.js';
import type { SectionListExtension } from '../../parts/presentation/extensions.js';
import { parsePresentationPart } from '../../parts/presentation/index.js';
import type { NotesSize, PresentationPart, SlideSize } from '../../parts/presentation/index.js';
import { parseSlideLayoutPartWithVariant } from '../../parts/slide-layout/index.js';
import type { SlideLayoutPart } from '../../parts/slide-layout/index.js';
import { parseSlideMasterPartWithVariant } from '../../parts/slide-master/index.js';
import type { SlideMasterPart } from '../../parts/slide-master/index.js';
import { parseSlidePartWithVariant } from '../../parts/slide/index.js';
import {
    type ViewPropertiesPart,
    parseViewPropertiesPart,
} from '../../parts/view-properties/index.js';
import { FNotesSlide, FSlideLayout, FSlideMaster } from '../slide/canvas.js';
import { FSlide } from '../slide/index.js';
import type { ObjectContext } from '../slide/objects.js';
import { diagramIds } from '../slide/part-targets.js';
import { FSection } from './section.js';

/**
 * {@link openPresentation} 与 {@link FPresentation.open} 的打开选项。
 * @public
 */
export type OpenPresentationOptions = OpenPackageOptions;

/**
 * 演示文稿中按文档顺序列出的幻灯片条目元信息（0-based `index`）。
 * @public
 */
export interface PresentationSlideEntry {
    readonly index: number;
    readonly id: number;
    readonly rId: string;
}

/**
 * 演示文稿级 1:1 OOXML Part Model 下钻入口（`pres.parts`）。
 * @public
 */
export interface PresentationParts {
    readonly presentation: PresentationPart;
    /** 按字体和字形的声明顺序定位包内字体部件，保留重复引用，不读取字节。 */
    embeddedFonts(): readonly Part[];
    /** 沿当前包声明部件的 tags 关系按需读取用户定义标签。 */
    tags(source: Part, rId: string): TagsPart;
    /** 沿声明部件的 image 内部关系定位嵌入图片，不解码内容。 */
    embeddedImage(source: Part, rId: string): Part;
    /** 只沿本演示文稿普通图表的 userShapes 声明读取绘图，未声明时返回 undefined。 */
    chartDrawing(chart: ChartPart): ChartDrawingPart | undefined;
    /** 只读取本演示文稿图表的 externalData 包内目标。未声明或链接到外部时返回 undefined。 */
    chartExternalData(chart: ChartPart | ChartExPart): Part | undefined;
    /** 读取本演示文稿中普通图表或扩展图表的独立样式，缺少关系时返回 undefined。 */
    chartStyle(chart: ChartPart | ChartExPart): ChartStylePart | undefined;
    /** 读取本演示文稿中普通图表或扩展图表的独立配色，缺少关系时返回 undefined。 */
    chartColorStyle(chart: ChartPart | ChartExPart): ChartColorStylePart | undefined;
    /** 按需读取图表本身的主题覆盖，不合并宿主主题。 */
    chartThemeOverride(chart: ChartPart | ChartExPart): ThemeOverridePart | undefined;
    /** 按主 Part 的母版引用顺序读取。 */
    slideMasters(): readonly SlideMasterPart[];
    /** 按母版及其版式引用顺序读取，保留重复引用。 */
    slideLayouts(): readonly SlideLayoutPart[];
    /** 按主 Part 的讲义母版引用读取。 */
    handoutMaster(): HandoutMasterPart | undefined;
    /** 按主 Part 的备注母版引用读取。 */
    notesMaster(): NotesMasterPart | undefined;
    /** 按主 Part 的备注母版引用读取该母版关联的主题。 */
    notesMasterTheme(): ThemePart | undefined;
    /** 按主 Part 的讲义母版引用读取该母版关联的主题。 */
    handoutMasterTheme(): ThemePart | undefined;
    /** 仅读取主 Part 直接关联的主题。 */
    theme(): ThemePart | undefined;
    /** 读取主 Part 直接关联的表格样式列表，不计算继承。 */
    tableStyles(): TableStylesPart | undefined;
    /** 读取主 Part 的 presProps 关系目标，未声明该关系时返回 undefined。 */
    presentationProperties(): PresentationPropertiesPart | undefined;
    /** 读取演示文稿的视图属性，缺少 viewProps 关系时返回 undefined。 */
    viewProperties(): ViewPropertiesPart | undefined;
    /** 仅读取主 Part 关联的现代批注作者，缺少关系时返回 undefined。 */
    authors(): AuthorsPart | undefined;
    /** 主部件通过 commentAuthors 关系关联的传统批注作者。 */
    legacyCommentAuthors(): LegacyCommentAuthorsPart | undefined;
    coreProperties(): CoreProperties | undefined;
    /** 按包根关系读取扩展文档属性，缺少关系时返回 undefined。 */
    extendedProperties(): ExtendedPropertiesPart | undefined;
    /** 按包根关系读取自定义文档属性，缺少关系时返回 undefined。 */
    customProperties(): CustomPropertiesPart | undefined;
}

function indexAuthors<T, K>(authors: readonly T[], keyOf: (author: T) => K): ReadonlyMap<K, T> {
    const index = new Map<K, T>();
    for (const author of authors) {
        const key = keyOf(author);
        if (!index.has(key)) index.set(key, author);
    }
    return index;
}

function resolvePresentationPart(pkg: Package): Part {
    const rel = pkg.relationships().find((item) => isOfficeRelType(item.type, 'officeDocument'));
    if (rel === undefined) {
        throw new PptxError(
            'MISSING_PRESENTATION',
            'Missing officeDocument relationship in package root relationships',
        );
    }
    if (rel.targetMode === 'External') {
        throw new PptxError(
            'MISSING_PRESENTATION',
            `officeDocument relationship ${rel.id} cannot be External`,
        );
    }
    const targetPath = pkg.resolveRelTarget(rel.id);
    const part = pkg.resolveRel(rel.id);
    if (part === undefined) {
        throw new PptxError(
            'MISSING_PRESENTATION',
            `Presentation part ${targetPath ?? rel.target} referenced by ${rel.id} does not exist`,
            targetPath !== undefined ? { path: targetPath } : undefined,
        );
    }
    return part;
}

type ChartRelatedKind = 'chartStyle' | 'chartColorStyle' | 'themeOverride';
type SingleRelKind =
    | ChartRelatedKind
    | 'extendedProperties'
    | 'customProperties'
    | 'authors'
    | 'commentAuthors'
    | 'comments'
    | 'notesMaster'
    | 'notesSlide'
    | 'slideLayout'
    | 'slideMaster'
    | 'theme'
    | 'viewProps'
    | 'presProps'
    | 'tableStyles';
type RelKind =
    | 'image'
    | 'tags'
    | 'font'
    | 'chartUserShapes'
    | 'externalData'
    | 'diagramData'
    | 'diagramDrawing'
    | 'diagramLayout'
    | 'diagramColors'
    | 'diagramQuickStyle'
    | 'handoutMaster'
    | 'slide'
    | 'chart'
    | 'chartEx'
    | 'modernComments'
    | SingleRelKind;

function relationshipError(kind: RelKind, message: string, path: string) {
    switch (kind) {
        case 'extendedProperties':
            return new PptxError('INVALID_EXTENDED_PROPERTIES', message, { path });
        case 'customProperties':
            return new PptxError('INVALID_CUSTOM_PROPERTIES', message, { path });
        case 'modernComments':
            return new PptxError('INVALID_MODERN_COMMENTS', message, { path });
        case 'commentAuthors':
            return new PptxError('INVALID_COMMENT_AUTHORS', message, { path });
        case 'comments':
            return new PptxError('INVALID_COMMENTS', message, { path });
        case 'authors':
            return new PptxError('INVALID_AUTHORS', message, { path });
        case 'slide':
            return new PptxError('MISSING_SLIDE_PART', message, { path });
        case 'image':
            return new PptxError('INVALID_IMAGE', message, { path });
        case 'tags':
            return new PptxError('INVALID_TAGS', message, { path });
        case 'font':
            return new PptxError('INVALID_PRESENTATION', message, { path });
        case 'chartUserShapes':
        case 'externalData':
        case 'chartStyle':
        case 'chartColorStyle':
        case 'chart':
        case 'chartEx':
            return new DrawingMlError('INVALID_CHART', message, { path });
        case 'handoutMaster':
            return new PptxError('INVALID_HANDOUT_MASTER', message, { path });
        case 'notesMaster':
            return new PptxError('INVALID_NOTES_MASTER', message, { path });
        case 'notesSlide':
            return new PptxError('INVALID_NOTES_SLIDE', message, { path });
        case 'slideLayout':
            return new PptxError('INVALID_SLIDE_LAYOUT', message, { path });
        case 'slideMaster':
            return new PptxError('INVALID_SLIDE_MASTER', message, { path });
        case 'viewProps':
            return new PptxError('INVALID_VIEW_PROPERTIES', message, { path });
        case 'presProps':
            return new PptxError('INVALID_PRESENTATION_PROPERTIES', message, { path });
        case 'diagramColors':
        case 'diagramQuickStyle':
        case 'diagramLayout':
        case 'diagramDrawing':
        case 'diagramData':
        case 'tableStyles':
            return new DrawingMlError('INVALID_DRAWING', message, { path });
        case 'theme':
        case 'themeOverride':
            return new DrawingMlError('INVALID_THEME', message, { path });
    }
}

function matchesRelationship(type: string, kind: RelKind) {
    if (kind === 'extendedProperties')
        return (
            type === `${OFFICE_REL_NS}/extended-properties` ||
            type === `${OFFICE_REL_STRICT_NS}/extendedProperties`
        );
    if (kind === 'customProperties')
        return (
            type === `${OFFICE_REL_NS}/custom-properties` ||
            type === `${OFFICE_REL_STRICT_NS}/customProperties`
        );
    if (kind === 'externalData')
        return isOfficeRelType(type, 'package') || isOfficeRelType(type, 'oleObject');
    if (kind === 'diagramDrawing')
        return type === 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing';
    if (kind === 'chartStyle' || kind === 'chartColorStyle')
        return (
            type === `http://schemas.microsoft.com/office/2011/relationships/${kind}` ||
            type === `http://schemas.microsoft.com/office/2012/relationships/${kind}`
        );
    if (kind === 'chartEx')
        return type === 'http://schemas.microsoft.com/office/2014/relationships/chartEx';
    if (kind === 'modernComments')
        return type === 'http://schemas.microsoft.com/office/2018/10/relationships/comments';
    if (kind === 'authors')
        return type === 'http://schemas.microsoft.com/office/2018/10/relationships/authors';
    return isOfficeRelType(type, kind);
}

function relationshipSourcePath(source: Part | Package): string {
    return 'path' in source ? source.path : '/_rels/.rels';
}

function resolvePart(source: Part | Package, rId: string, kind: RelKind): Part {
    const rel = source.relationship(rId);
    const valid =
        rel !== undefined && rel.targetMode !== 'External' && matchesRelationship(rel.type, kind);
    const part = valid ? source.resolveRel(rId) : undefined;
    if (part !== undefined) return part;
    const sourcePath = relationshipSourcePath(source);
    const path = valid ? (source.resolveRelTarget(rId) ?? sourcePath) : sourcePath;
    const message = `Cannot resolve internal ${kind} relationship ${JSON.stringify(rId)} from ${sourcePath}`;
    throw relationshipError(kind, message, path);
}

function lazyMaster<T extends DiagnosticPart>(
    source: Part,
    entry: { readonly rId: string } | undefined,
    kind: 'notesMaster' | 'handoutMaster',
    store: PartStore,
    parse: (part: Part) => T,
): () => T | undefined {
    if (!entry) return () => undefined;
    let cached: T | undefined;
    return () => {
        cached ??= store.load(resolvePart(source, entry.rId, kind), parse);
        return cached;
    };
}

function requireOwnedChart(store: PartStore, chart: ChartPart | ChartExPart) {
    if (
        !store.hasCached<ChartPart | ChartExPart>(parseChartPart, chart.path, chart) &&
        !store.hasCached<ChartPart | ChartExPart>(parseChartExPart, chart.path, chart)
    ) {
        throw new DrawingMlError('INVALID_CHART', 'Expected a chart from this presentation', {
            path: chart.path,
        });
    }
}

function chartDataTarget(store: PartStore, chart: ChartPart | ChartExPart): Part | undefined {
    requireOwnedChart(store, chart);
    const data = 'chartData' in chart ? chart.chartData.externalData : chart.externalData;
    if (!data) return undefined;
    const rel = chart.rawPart.relationship(data.rId);
    if (rel?.targetMode === 'External' && matchesRelationship(rel.type, 'externalData'))
        return undefined;
    return resolvePart(chart.rawPart, data.rId, 'externalData');
}

function chartRelatedPartLoader<T extends DiagnosticPart>(
    store: PartStore,
    kind: ChartRelatedKind,
    parse: (part: Part) => T,
) {
    const loaders = new Map<ChartPart | ChartExPart, () => T | undefined>();
    return (chart: ChartPart | ChartExPart) => {
        requireOwnedChart(store, chart);
        let load = loaders.get(chart);
        if (!load) {
            load = lazySingleRelPart(() => chart.rawPart, kind, store, parse);
            loaders.set(chart, load);
        }
        return load();
    };
}

/** 前置关系和目标解析都成功后才缓存，包含无对应关系的情况。 */
function lazySingleRelPart<T extends DiagnosticPart>(
    source: () => Part | Package | undefined,
    kind: SingleRelKind,
    store: PartStore,
    parse: (part: Part) => T,
): () => T | undefined {
    return lazySingleRel(source, kind, (part) => store.load(part, parse));
}

function lazySingleRel<T>(
    source: () => Part | Package | undefined,
    kind: SingleRelKind,
    load: (part: Part) => T,
): () => T | undefined {
    let loaded = false;
    let cached: T | undefined;
    return () => {
        if (loaded) return cached;
        const owner = source();
        if (owner) {
            const rels = owner.relationships().filter((rel) => matchesRelationship(rel.type, kind));
            if (rels.length > 1) {
                const path = relationshipSourcePath(owner);
                throw relationshipError(kind, `Multiple ${kind} relationships in ${path}`, path);
            }
            const [rel] = rels;
            if (rel) {
                cached = load(resolvePart(owner, rel.id, kind));
            }
        }
        loaded = true;
        return cached;
    };
}

/** 每类画布在同一演示文稿内按规范路径复用门面，并登记对应模型的诊断。 */
function canvasLoader<T extends DiagnosticPart, F>(
    store: PartStore,
    parse: (part: Part) => { model: T; strict: boolean },
    errorCode: ObjectContext['errorCode'],
    slideByPath: ObjectContext['slideByPath'],
    wrap: (model: T, context: ObjectContext) => F,
): (part: Part) => F {
    const load = (part: Part) => {
        const { model, strict } = parse(part);
        return {
            model,
            facade: wrap(model, objectContext(store, part, strict, errorCode, slideByPath)),
        };
    };
    return (part) => store.loadWith(part, load, (value) => value.model).facade;
}

function objectContext(
    store: PartStore,
    rawPart: Part,
    strict: boolean,
    errorCode: ObjectContext['errorCode'],
    slideByPath: ObjectContext['slideByPath'],
): ObjectContext {
    return {
        rawPart,
        strict,
        errorCode,
        slideByPath,
        loadChart: (id) => store.load(resolvePart(rawPart, id, 'chart'), parseChartPart),
        loadChartEx: (id) => store.load(resolvePart(rawPart, id, 'chartEx'), parseChartExPart),
    };
}

/**
 * PresentationML 演示文稿只读高层门面（Facade）。
 * @public
 */
export class FPresentation {
    readonly slideSize: SlideSize | undefined;
    readonly notesSize: NotesSize;
    readonly firstSlideNum: number;
    readonly slideCount: number;
    readonly slideEntries: readonly PresentationSlideEntry[];
    readonly parts: PresentationParts;
    readonly rawPackage: Package;
    readonly rawPart: Part;

    private readonly entriesById = new Map<number, PresentationSlideEntry>();
    private entriesByPart: Map<Part, PresentationSlideEntry> | undefined;
    private readonly slideCache: FSlide[] = [];
    private readonly store = new PartStore();
    private cachedSlides: readonly FSlide[] | undefined;
    private authorsByUpperId: ReadonlyMap<string, PresentationAuthor> | undefined;
    private legacyAuthorsById: ReadonlyMap<number, LegacyCommentAuthor> | undefined;
    private cachedSections: readonly FSection[] | undefined;
    private readonly _presentationPart: PresentationPart;
    private cachedMasters: readonly FSlideMaster[] | undefined;
    private cachedLayouts: readonly FSlideLayout[] | undefined;

    // 首次跳转时仅索引主文稿列出的内部幻灯片关系。用 OPC 实例匹配路径大小写差异。
    private readonly slideByPath = (path: string): FSlide | undefined => {
        const target = this.rawPackage.part(path);
        if (!target) return undefined;
        if (!this.entriesByPart) {
            const entries = new Map<Part, PresentationSlideEntry>();
            for (const entry of this.slideEntries) {
                const rel = this.rawPart.relationship(entry.rId);
                if (!rel || !isOfficeRelType(rel.type, 'slide')) continue;
                const part = this.rawPart.resolveRel(entry.rId);
                if (part && !entries.has(part)) entries.set(part, entry);
            }
            this.entriesByPart = entries;
        }
        const entry = this.entriesByPart.get(target);
        return entry && this.loadSlide(entry);
    };

    // 版式与母版互相引用，构造时只绑定加载函数，不沿关系递归读取。
    private readonly loadMaster = canvasLoader(
        this.store,
        parseSlideMasterPartWithVariant,
        'INVALID_SLIDE_MASTER',
        this.slideByPath,
        (model, context): FSlideMaster =>
            new FSlideMaster(
                model,
                context,
                (id) => this.loadLayout(resolvePart(model.rawPart, id, 'slideLayout')),
                lazySingleRelPart(() => model.rawPart, 'theme', this.store, parseThemePart),
            ),
    );

    private readonly loadLayout = canvasLoader(
        this.store,
        parseSlideLayoutPartWithVariant,
        'INVALID_SLIDE_LAYOUT',
        this.slideByPath,
        (model, context): FSlideLayout =>
            new FSlideLayout(
                model,
                context,
                lazySingleRel(() => model.rawPart, 'slideMaster', this.loadMaster),
                lazySingleRelPart(
                    () => model.rawPart,
                    'themeOverride',
                    this.store,
                    parseThemeOverridePart,
                ),
            ),
    );

    private readonly loadNotes = canvasLoader(
        this.store,
        parseNotesSlidePartWithVariant,
        'INVALID_NOTES_SLIDE',
        this.slideByPath,
        (notesSlide, context) => {
            const notesMaster = lazySingleRelPart(
                () => notesSlide.rawPart,
                'notesMaster',
                this.store,
                parseNotesMasterPart,
            );
            return new FNotesSlide(
                {
                    notesSlide,
                    notesMaster,
                    notesMasterTheme: lazySingleRelPart(
                        () => notesMaster()?.rawPart,
                        'theme',
                        this.store,
                        parseThemePart,
                    ),
                    themeOverride: lazySingleRelPart(
                        () => notesSlide.rawPart,
                        'themeOverride',
                        this.store,
                        parseThemeOverridePart,
                    ),
                },
                context,
            );
        },
    );

    private constructor(pkg: Package, presentationPart: PresentationPart) {
        this.rawPackage = pkg;
        this.rawPart = presentationPart.rawPart;
        this._presentationPart = this.store.register(presentationPart);
        this.slideSize = presentationPart.sldSz;
        this.notesSize = presentationPart.notesSz;
        this.firstSlideNum = presentationPart.firstSlideNum ?? 1;
        this.slideEntries = presentationPart.sldIds.map((entry, index) => ({
            index,
            id: entry.id,
            rId: entry.rId,
        }));
        for (const entry of this.slideEntries) this.entriesById.set(entry.id, entry);
        this.slideCount = this.slideEntries.length;
        let masters: readonly SlideMasterPart[] | undefined;
        let layouts: readonly SlideLayoutPart[] | undefined;
        let fonts: readonly Part[] | undefined;
        function resolveOwnedPart(source: Part, rId: string, kind: 'tags' | 'image') {
            if (pkg.part(source.path) !== source)
                throw relationshipError(
                    kind,
                    'Expected a source from this presentation',
                    source.path,
                );
            return resolvePart(source, rId, kind);
        }
        this.parts = {
            tags: (source, rId) =>
                this.store.load(resolveOwnedPart(source, rId, 'tags'), parseTagsPart),
            embeddedImage: (source, rId) => resolveOwnedPart(source, rId, 'image'),
            embeddedFonts: () => {
                if (fonts) return fonts;
                const targets: Part[] = [];
                for (const font of presentationPart.embeddedFontLst ?? []) {
                    for (const face of [font.regular, font.bold, font.italic, font.boldItalic]) {
                        if (face) targets.push(resolvePart(this.rawPart, face.rId, 'font'));
                    }
                }
                fonts = targets;
                return targets;
            },
            chartDrawing: (chart) => {
                if (!this.store.hasCached(parseChartPart, chart.path, chart))
                    throw new DrawingMlError(
                        'INVALID_CHART',
                        'Expected an ordinary chart from this presentation',
                        { path: chart.path },
                    );
                if (chart.userShapesRId === undefined) return undefined;
                return this.store.load(
                    resolvePart(chart.rawPart, chart.userShapesRId, 'chartUserShapes'),
                    parseChartDrawingPart,
                );
            },
            chartExternalData: (chart) => chartDataTarget(this.store, chart),
            chartThemeOverride: chartRelatedPartLoader(
                this.store,
                'themeOverride',
                parseThemeOverridePart,
            ),
            chartStyle: chartRelatedPartLoader(this.store, 'chartStyle', parseChartStylePart),
            chartColorStyle: chartRelatedPartLoader(
                this.store,
                'chartColorStyle',
                parseChartColorStylePart,
            ),
            slideMasters: () => {
                masters ??= this.slideMasters().map((master) => master.parts.slideMaster);
                return masters;
            },
            slideLayouts: () => {
                layouts ??= this.slideLayouts().map((layout) => layout.parts.slideLayout);
                return layouts;
            },
            handoutMaster: lazyMaster(
                this.rawPart,
                presentationPart.handoutMasterId,
                'handoutMaster',
                this.store,
                parseHandoutMasterPart,
            ),
            notesMaster: lazyMaster(
                this.rawPart,
                presentationPart.notesMasterId,
                'notesMaster',
                this.store,
                parseNotesMasterPart,
            ),
            notesMasterTheme: lazySingleRelPart(
                () => this.parts.notesMaster()?.rawPart,
                'theme',
                this.store,
                parseThemePart,
            ),
            handoutMasterTheme: lazySingleRelPart(
                () => this.parts.handoutMaster()?.rawPart,
                'theme',
                this.store,
                parseThemePart,
            ),
            legacyCommentAuthors: lazySingleRelPart(
                () => this.rawPart,
                'commentAuthors',
                this.store,
                parseLegacyCommentAuthorsPart,
            ),
            authors: lazySingleRelPart(() => this.rawPart, 'authors', this.store, parseAuthorsPart),
            viewProperties: lazySingleRelPart(
                () => this.rawPart,
                'viewProps',
                this.store,
                parseViewPropertiesPart,
            ),
            presentationProperties: lazySingleRelPart(
                () => this.rawPart,
                'presProps',
                this.store,
                parsePresentationPropertiesPart,
            ),
            tableStyles: lazySingleRelPart(
                () => this.rawPart,
                'tableStyles',
                this.store,
                parseTableStylesPart,
            ),
            theme: lazySingleRelPart(() => this.rawPart, 'theme', this.store, parseThemePart),
            presentation: presentationPart,
            coreProperties: () => pkg.coreProperties(),
            extendedProperties: lazySingleRelPart(
                () => pkg,
                'extendedProperties',
                this.store,
                parseExtendedPropertiesPart,
            ),
            customProperties: lazySingleRelPart(
                () => pkg,
                'customProperties',
                this.store,
                parseCustomPropertiesPart,
            ),
        };
    }

    /**
     * 从 `.pptx` / `.pptm` / `.potx` 原始字节流打开只读演示文稿门面。
     */
    static open(bytes: Uint8Array, options?: OpenPresentationOptions): FPresentation {
        const pkg = openPackage(bytes, options);
        const presPart = resolvePresentationPart(pkg);
        const parsed = parsePresentationPart(presPart);
        return new FPresentation(pkg, parsed);
    }

    /** 按主 Part 的 sldMasterIds 顺序读取母版，保留重复引用。 */
    slideMasters(): readonly FSlideMaster[] {
        this.cachedMasters ??= this._presentationPart.sldMasterIds.map(({ rId }) =>
            this.loadMaster(resolvePart(this.rawPart, rId, 'slideMaster')),
        );
        return this.cachedMasters;
    }

    /** 按母版及各自的版式声明顺序读取，保留重复引用。 */
    slideLayouts(): readonly FSlideLayout[] {
        this.cachedLayouts ??= this.slideMasters().flatMap((master) => master.layouts());
        return this.cachedLayouts;
    }

    /**
     * 按声明顺序返回并缓存节，未声明时返回空数组，不读取幻灯片 Part。
     * 根级存在多个 sectionLst 扩展时抛出 INVALID_PRESENTATION。
     */
    sections(): readonly FSection[] {
        if (this.cachedSections) return this.cachedSections;
        let list: SectionListExtension | undefined;
        for (const entry of this.parts.presentation.extLst) {
            if (entry.type !== 'sectionLst') continue;
            if (list) {
                const { path } = this.rawPart;
                throw new PptxError(
                    'INVALID_PRESENTATION',
                    `Multiple sectionLst extensions in ${path}`,
                    { path },
                );
            }
            list = entry;
        }
        this.cachedSections = (list?.section ?? []).map(
            (section) => new FSection(section, (id) => this.slideById(id)),
        );
        return this.cachedSections;
    }

    /** 按 GUID 查找首位匹配的现代批注作者，裁剪首尾空白并忽略大小写。无表或未命中返回 undefined。 */
    author(id: string): PresentationAuthor | undefined {
        this.authorsByUpperId ??= indexAuthors(this.parts.authors()?.authors ?? [], (a) =>
            a.id.toUpperCase(),
        );
        return this.authorsByUpperId.get(id.trim().toUpperCase());
    }

    /** 按编号查找首位匹配的传统批注作者。非整数、无表或未命中返回 undefined。 */
    legacyCommentAuthor(id: number): LegacyCommentAuthor | undefined {
        if (!Number.isInteger(id)) return undefined;
        this.legacyAuthorsById ??= indexAuthors(
            this.parts.legacyCommentAuthors()?.authors ?? [],
            (a) => a.id,
        );
        return this.legacyAuthorsById.get(id);
    }

    /** 按 sldIdLst 文档顺序读取全部幻灯片。 */
    slides(): readonly FSlide[] {
        this.cachedSlides ??= this.slideEntries.map((entry) => this.loadSlide(entry));
        return this.cachedSlides;
    }

    /** 按从 0 开始的文档位置读取单页。 */
    slideAt(index: number): FSlide | undefined {
        if (!Number.isInteger(index) || index < 0 || index >= this.slideCount) return undefined;
        const entry = this.slideEntries[index];
        return entry && this.loadSlide(entry);
    }

    /** 按 sldId/@id 读取单页。 */
    slideById(id: number): FSlide | undefined {
        const entry = this.entriesById.get(id);
        return entry && this.loadSlide(entry);
    }

    private loadSlide({ index, id, rId }: PresentationSlideEntry): FSlide {
        const cached = this.slideCache[index];
        if (cached !== undefined) return cached;
        const part = resolvePart(this.rawPart, rId, 'slide');
        const { slide, strict } = this.store.loadWith(
            part,
            parseSlidePartWithVariant,
            (loaded) => loaded.slide,
        );
        const diagramParts = <T extends DiagnosticPart>(
            key: 'dm' | 'cs' | 'qs' | 'lo',
            kind: 'diagramLayout' | 'diagramData' | 'diagramColors' | 'diagramQuickStyle',
            parse: (part: Part) => T,
        ) => {
            let entries: readonly T[] | undefined;
            return () => {
                entries ??= Array.from(diagramIds(slide, key), (id) =>
                    this.store.load(resolvePart(part, id, kind), parse),
                );
                return entries;
            };
        };
        const diagramData = diagramParts('dm', 'diagramData', parseDiagramDataPart);
        let drawings: readonly DiagramDrawingPart[] | undefined;
        const diagramDrawings = () => {
            if (drawings) return drawings;
            const result: DiagramDrawingPart[] = [];
            for (const data of diagramData()) {
                for (const ext of data.extLst ?? []) {
                    if (ext.type === 'dataModelExt')
                        result.push(
                            this.store.load(
                                resolvePart(part, ext.relId, 'diagramDrawing'),
                                parseDiagramDrawingPart,
                            ),
                        );
                }
            }
            drawings = result;
            return drawings;
        };
        let comments: readonly ModernCommentsPart[] | undefined;
        const modernComments = () => {
            comments ??= slide.extLst
                .filter((entry) => entry.type === 'commentRel')
                .map((entry) =>
                    this.store.load(
                        resolvePart(part, entry.rId, 'modernComments'),
                        parseModernCommentsPart,
                    ),
                );
            return comments;
        };
        const handle = new FSlide(
            index,
            id,
            this.firstSlideNum + index,
            slide,
            objectContext(this.store, part, strict, 'INVALID_SLIDE', this.slideByPath),
            lazySingleRel(() => part, 'slideLayout', this.loadLayout),
            lazySingleRel(() => part, 'notesSlide', this.loadNotes),
            (id) => this.legacyCommentAuthor(id),
            (id) => this.author(id),
            {
                themeOverride: lazySingleRelPart(
                    () => part,
                    'themeOverride',
                    this.store,
                    parseThemeOverridePart,
                ),
                modernComments,
                legacyComments: lazySingleRelPart(
                    () => part,
                    'comments',
                    this.store,
                    parseLegacyCommentsPart,
                ),
                diagramLayouts: diagramParts('lo', 'diagramLayout', parseDiagramLayoutPart),
                diagramData,
                diagramDrawings,
                diagramColors: diagramParts('cs', 'diagramColors', parseDiagramColorsPart),
                diagramQuickStyles: diagramParts(
                    'qs',
                    'diagramQuickStyle',
                    parseDiagramQuickStylePart,
                ),
            },
        );
        this.slideCache[index] = handle;
        return handle;
    }

    /**
     * 先按归档顺序汇总 OPC 关系诊断，再按首次加载顺序汇总已缓存的 XML Part 诊断（按 `part.path` 去重）。
     * 不触发未访问 Part 的按需解析。
     */
    diagnostics(): readonly PartDiagnostic[] {
        const opc = this.rawPackage.diagnostics();
        const parts = this.store.diagnostics();
        return opc.length === 0 ? parts : opc.concat(parts);
    }

    /**
     * 按需懒解析并缓存 `ppt/presentation.xml` 完整的只读 `XmlDocument`。
     */
    xmlDocument(): XmlDocument {
        return this._presentationPart.xmlDocument();
    }
}

/**
 * 从 `.pptx` / `.pptm` / `.potx` 原始字节流打开只读演示文稿门面（等价于 {@link FPresentation.open}）。
 * @public
 */
export function openPresentation(
    bytes: Uint8Array,
    options?: OpenPresentationOptions,
): FPresentation {
    return FPresentation.open(bytes, options);
}
