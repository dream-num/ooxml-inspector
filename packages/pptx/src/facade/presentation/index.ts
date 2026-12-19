import {
    DrawingMlError,
    collectPartDiagnostics,
    parseChartExPart,
    parseChartPart,
    parseThemePart,
} from '@ooxml-inspector/drawingml';
import type { ChartExPart, ChartPart, PartDiagnostic, ThemePart } from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import type { CoreProperties, OpenPackageOptions, Package, Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import { isOfficeRelType } from '../../common/namespace.js';
import { PptxError } from '../../errors.js';
import { parseHandoutMasterPart } from '../../parts/handout-master/index.js';
import type { HandoutMasterPart } from '../../parts/handout-master/index.js';
import { parseNotesMasterPart } from '../../parts/notes-master/index.js';
import type { NotesMasterPart } from '../../parts/notes-master/index.js';
import { parseNotesSlidePart } from '../../parts/notes-slide/index.js';
import type { NotesSlidePart } from '../../parts/notes-slide/index.js';
import { parsePresentationPart } from '../../parts/presentation/index.js';
import type { NotesSize, PresentationPart, SlideSize } from '../../parts/presentation/index.js';
import { parseSlideLayoutPart } from '../../parts/slide-layout/index.js';
import type { SlideLayoutPart } from '../../parts/slide-layout/index.js';
import { parseSlideMasterPart } from '../../parts/slide-master/index.js';
import type { SlideMasterPart } from '../../parts/slide-master/index.js';
import { parseSlidePartWithVariant } from '../../parts/slide/index.js';
import { FSlide } from '../slide/index.js';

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
    /** 按主 Part 的母版引用顺序读取。 */
    slideMasters(): readonly SlideMasterPart[];
    /** 按母版及其版式引用顺序读取，保留重复引用。 */
    slideLayouts(): readonly SlideLayoutPart[];
    /** 按主 Part 的讲义母版引用读取。 */
    handoutMaster(): HandoutMasterPart | undefined;
    /** 按主 Part 的备注母版引用读取。 */
    notesMaster(): NotesMasterPart | undefined;
    /** 仅读取主 Part 直接关联的主题。 */
    theme(): ThemePart | undefined;
    coreProperties(): CoreProperties | undefined;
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

type SingleRelKind = 'notesMaster' | 'notesSlide' | 'slideLayout' | 'slideMaster' | 'theme';
type RelKind = 'handoutMaster' | 'slide' | 'chart' | 'chartEx' | SingleRelKind;

function relationshipError(kind: RelKind, message: string, path: string) {
    switch (kind) {
        case 'slide':
            return new PptxError('MISSING_SLIDE_PART', message, { path });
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
        case 'theme':
            return new DrawingMlError('INVALID_THEME', message, { path });
    }
}

function resolvePart(source: Part, rId: string, kind: RelKind): Part {
    const rel = source.relationship(rId);
    const valid =
        rel !== undefined &&
        rel.targetMode !== 'External' &&
        (kind === 'chartEx'
            ? rel.type === 'http://schemas.microsoft.com/office/2014/relationships/chartEx'
            : isOfficeRelType(rel.type, kind));
    const part = valid ? source.resolveRel(rId) : undefined;
    if (part !== undefined) return part;
    const path = valid ? (source.resolveRelTarget(rId) ?? source.path) : source.path;
    const message = `Cannot resolve internal ${kind} relationship ${JSON.stringify(rId)} from ${source.path}`;
    throw relationshipError(kind, message, path);
}

type DiagnosticSource = { readonly diagnostics: readonly PartDiagnostic[] };

function lazyMaster<T extends DiagnosticSource & { readonly path: string }>(
    source: Part,
    entry: { readonly rId: string } | undefined,
    kind: 'notesMaster' | 'handoutMaster',
    cache: Map<string, T>,
    parse: (part: Part) => T,
    loadedParts: Map<string, DiagnosticSource>,
): () => T | undefined {
    if (!entry) return () => undefined;
    let cached: T | undefined;
    return () => {
        cached ??= parseCached(resolvePart(source, entry.rId, kind), cache, parse, (model) =>
            loadedParts.set(model.path, model),
        );
        return cached;
    };
}

/** 前置关系和目标解析都成功后才缓存，包含无对应关系的情况。 */
function lazySingleRelPart<T extends DiagnosticSource & { readonly path: string }>(
    source: () => Part | undefined,
    kind: SingleRelKind,
    cache: Map<string, T>,
    parse: (part: Part) => T,
    loadedParts: Map<string, DiagnosticSource>,
): () => T | undefined {
    let loaded = false;
    let cached: T | undefined;
    return () => {
        if (loaded) return cached;
        const owner = source();
        if (owner) {
            const rels = owner.relationships().filter((rel) => isOfficeRelType(rel.type, kind));
            if (rels.length > 1)
                throw relationshipError(
                    kind,
                    `Multiple ${kind} relationships in ${owner.path}`,
                    owner.path,
                );
            const [rel] = rels;
            if (rel) {
                cached = parseCached(resolvePart(owner, rel.id, kind), cache, parse, (model) =>
                    loadedParts.set(model.path, model),
                );
            }
        }
        loaded = true;
        return cached;
    };
}

function parseCached<T>(
    part: Part,
    cache: Map<string, T>,
    parse: (part: Part) => T,
    onLoaded?: (model: T) => void,
): T {
    const cached = cache.get(part.path);
    if (cached !== undefined) return cached;
    const model = parse(part);
    cache.set(part.path, model);
    onLoaded?.(model);
    return model;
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
    private readonly slideCache: FSlide[] = [];
    private readonly slideParts = new Map<string, ReturnType<typeof parseSlidePartWithVariant>>();
    private readonly handoutMasterParts = new Map<string, HandoutMasterPart>();
    private readonly notesMasterParts = new Map<string, NotesMasterPart>();
    private readonly notesSlideParts = new Map<string, NotesSlidePart>();
    private readonly chartExParts = new Map<string, ChartExPart>();
    private readonly chartParts = new Map<string, ChartPart>();
    private readonly slideMasterParts = new Map<string, SlideMasterPart>();
    private readonly slideLayoutParts = new Map<string, SlideLayoutPart>();
    private readonly themeParts = new Map<string, ThemePart>();
    private readonly loadedParts = new Map<string, DiagnosticSource>();
    private cachedSlides: readonly FSlide[] | undefined;
    private readonly _presentationPart: PresentationPart;

    private constructor(pkg: Package, presentationPart: PresentationPart) {
        this.rawPackage = pkg;
        this.rawPart = presentationPart.rawPart;
        this._presentationPart = presentationPart;
        this.loadedParts.set(presentationPart.path, presentationPart);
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
        const track = <T extends DiagnosticSource & { readonly path: string }>(model: T) => {
            this.loadedParts.set(model.path, model);
        };
        this.parts = {
            slideMasters: () => {
                masters ??= presentationPart.sldMasterIds.map(({ rId }) =>
                    parseCached(
                        resolvePart(this.rawPart, rId, 'slideMaster'),
                        this.slideMasterParts,
                        parseSlideMasterPart,
                        track,
                    ),
                );
                return masters;
            },
            slideLayouts: () => {
                layouts ??= this.parts
                    .slideMasters()
                    .flatMap((master) =>
                        master.sldLayoutIds.map(({ rId }) =>
                            parseCached(
                                resolvePart(master.rawPart, rId, 'slideLayout'),
                                this.slideLayoutParts,
                                parseSlideLayoutPart,
                                track,
                            ),
                        ),
                    );
                return layouts;
            },
            handoutMaster: lazyMaster(
                this.rawPart,
                presentationPart.handoutMasterId,
                'handoutMaster',
                this.handoutMasterParts,
                parseHandoutMasterPart,
                this.loadedParts,
            ),
            notesMaster: lazyMaster(
                this.rawPart,
                presentationPart.notesMasterId,
                'notesMaster',
                this.notesMasterParts,
                parseNotesMasterPart,
                this.loadedParts,
            ),
            theme: lazySingleRelPart(
                () => this.rawPart,
                'theme',
                this.themeParts,
                parseThemePart,
                this.loadedParts,
            ),
            presentation: presentationPart,
            coreProperties: () => pkg.coreProperties(),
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
        const { slide, strict } = parseCached(
            part,
            this.slideParts,
            parseSlidePartWithVariant,
            (loaded) => this.loadedParts.set(loaded.slide.path, loaded.slide),
        );
        const notesSlide = lazySingleRelPart(
            () => part,
            'notesSlide',
            this.notesSlideParts,
            parseNotesSlidePart,
            this.loadedParts,
        );
        const notesMaster = lazySingleRelPart(
            () => notesSlide()?.rawPart,
            'notesMaster',
            this.notesMasterParts,
            parseNotesMasterPart,
            this.loadedParts,
        );
        const slideLayout = lazySingleRelPart(
            () => part,
            'slideLayout',
            this.slideLayoutParts,
            parseSlideLayoutPart,
            this.loadedParts,
        );
        const slideMaster = lazySingleRelPart(
            () => slideLayout()?.rawPart,
            'slideMaster',
            this.slideMasterParts,
            parseSlideMasterPart,
            this.loadedParts,
        );
        const theme = lazySingleRelPart(
            () => slideMaster()?.rawPart,
            'theme',
            this.themeParts,
            parseThemePart,
            this.loadedParts,
        );
        const track = <T extends DiagnosticSource & { readonly path: string }>(model: T) => {
            this.loadedParts.set(model.path, model);
        };
        const handle = new FSlide(
            index,
            id,
            this.firstSlideNum + index,
            slide,
            strict,
            (chartId) =>
                parseCached(
                    resolvePart(part, chartId, 'chart'),
                    this.chartParts,
                    parseChartPart,
                    track,
                ),
            (chartId) =>
                parseCached(
                    resolvePart(part, chartId, 'chartEx'),
                    this.chartExParts,
                    parseChartExPart,
                    track,
                ),
            { notesSlide, notesMaster, slideLayout, slideMaster, theme },
        );
        this.slideCache[index] = handle;
        return handle;
    }

    /**
     * 聚合截至当前已加载并缓存的全部 XML Part 的非致命诊断（按首次加载顺序，按 `part.path` 去重）。
     * 不触发未访问 Part 的按需解析。
     */
    diagnostics(): readonly PartDiagnostic[] {
        return collectPartDiagnostics(this.loadedParts.values());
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
