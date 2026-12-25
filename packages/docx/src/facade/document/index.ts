import {
    type ChartColorStylePart,
    type ChartExPart,
    type ChartPart,
    type ChartStylePart,
    DrawingMlError,
    type PartDiagnostic,
    PartStore,
    type ThemePart,
    parseChartColorStylePart,
    parseChartExPart,
    parseChartPart,
    parseChartStylePart,
    parseThemePart,
} from '@ooxml-inspector/drawingml';
import {
    type CoreProperties,
    type OpenPackageOptions,
    type Package,
    type Part,
    openPackage,
} from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import {
    ENDNOTES_REL,
    ENDNOTES_STRICT_REL,
    FOOTNOTES_REL,
    FOOTNOTES_STRICT_REL,
    METADATA_NS,
    METADATA_STRICT_NS,
    OFFICE_DOCUMENT_REL_TYPE,
    OFFICE_DOCUMENT_STRICT_REL_TYPE,
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    type XmlPartModel,
} from '../../common/namespace.js';
import { DocxError } from '../../errors.js';
import {
    parseCommentsExtendedPart,
    parseCommentsExtensiblePart,
    parseCommentsIdsPart,
    parseCommentsPart,
    parsePeoplePart,
} from '../../parts/comments/index.js';
import type {
    CommentsExtendedPart,
    CommentsExtensiblePart,
    CommentsIdsPart,
    CommentsPart,
    PeoplePart,
} from '../../parts/comments/model.js';
import { parseDocumentPart } from '../../parts/document/index.js';
import type { DocumentPart } from '../../parts/document/model.js';
import { parseFooterPart, parseHeaderPart } from '../../parts/header-footer/index.js';
import type { FooterPart, HeaderPart } from '../../parts/header-footer/model.js';
import {
    type CustomXmlItemPart,
    parseCustomXmlItem,
    parseCustomXmlPropertiesPart,
} from '../../parts/metadata/custom-xml.js';
import { type FontTablePart, parseFontTablePart } from '../../parts/metadata/font-table.js';
import {
    type AppPropertiesPart,
    type CustomPropertiesPart,
    parseAppPropertiesPart,
    parseCustomPropertiesPart,
} from '../../parts/metadata/properties.js';
import { parseEndnotesPart, parseFootnotesPart } from '../../parts/notes/index.js';
import type { EndnotesPart, FootnotesPart } from '../../parts/notes/model.js';
import { parseNumberingPart } from '../../parts/numbering/index.js';
import type { NumberingPart } from '../../parts/numbering/model.js';
import { parseSettingsPart } from '../../parts/settings/index.js';
import type { SettingsPart } from '../../parts/settings/model.js';
import type { BodyBlock } from '../../parts/shared/block.js';
import type { WordDrawingItem, WordGraphic } from '../../parts/shared/drawing.js';
import type { ParagraphContent } from '../../parts/shared/paragraph.js';
import type { RunContent } from '../../parts/shared/run.js';
import type { SectionProperties } from '../../parts/shared/section-props.js';
import { parseStylesPart } from '../../parts/styles/index.js';
import type { StylesPart } from '../../parts/styles/model.js';
import { type FBodyBlock, type FParagraph, type FTable, wrapBlocks } from './blocks.js';

/**
 * {@link openDocument} 与 {@link FDocument.open} 的 OPC 打开选项。
 * @public
 */
export type OpenDocumentOptions = OpenPackageOptions;

/**
 * 文档级 Part Model 下钻入口。
 * @public
 */
export interface DocumentParts {
    readonly document: DocumentPart;
    /** 主文档字体表，未声明时返回 undefined。 */
    fontTable(): FontTablePart | undefined;
    /** 按主文档关系顺序读取数据项和可选属性，未声明时返回空数组。 */
    customXml(): readonly CustomXmlItemPart[];
    /** 包根扩展属性，未声明时返回 undefined。 */
    appProperties(): AppPropertiesPart | undefined;
    /** 包根自定义文档属性，未声明时返回 undefined。 */
    customProperties(): CustomPropertiesPart | undefined;
    /** 按主文档关系加载样式定义，未声明时返回 undefined。 */
    styles(): StylesPart | undefined;
    /** 按主文档关系加载编号定义与实例，未声明时返回 undefined。 */
    numbering(): NumberingPart | undefined;
    /** 按主文档关系加载文档设置，未声明时返回 undefined。 */
    settings(): SettingsPart | undefined;
    /** 按主文档关系加载脚注，未声明时返回 undefined。 */
    footnotes(): FootnotesPart | undefined;
    /** 按主文档关系加载尾注，未声明时返回 undefined。 */
    endnotes(): EndnotesPart | undefined;
    /** 主文档的批注，保留重复编号，未声明关系时返回 undefined。 */
    comments(): CommentsPart | undefined;
    /** 批注末段标识、回复关系和完成状态，不组装线程。 */
    commentsExtended(): CommentsExtendedPart | undefined;
    /** 批注末段标识与持久标识的对应声明。 */
    commentsIds(): CommentsIdsPart | undefined;
    /** 按持久标识声明的日期与占位开关。 */
    commentsExtensible(): CommentsExtensiblePart | undefined;
    /** 人员与身份声明，不按作者名关联。 */
    people(): PeoplePart | undefined;
    /** 按主文档关系标识加载页眉，不推导页别或节间继承。 */
    header(rId: string): HeaderPart;
    /** 按主文档关系标识加载页脚，不推导页别或节间继承。 */
    footer(rId: string): FooterPart;
    /** 按主文档关系加载主题，未声明时返回 undefined，关系或主题非法时抛出 DrawingMlError。 */
    theme(): ThemePart | undefined;
    /** 沿本包指定来源的 image 内部关系定位图片，不读图片字节。 */
    embeddedImage(source: Part, rId: string): Part;
    /** 正文图片的嵌入目标，含所有兼容分支，跳过内容控件，按声明顺序保留重复引用。 */
    embeddedPictures(): readonly Part[];
    /** 按正文声明顺序读取全部兼容分支中的普通图表，跳过内容控件，保留重复引用。 */
    charts(): readonly ChartPart[];
    /** 按正文声明顺序读取全部兼容分支中的扩展图表，跳过内容控件，保留重复引用。 */
    chartExs(): readonly ChartExPart[];
    /** 沿本包已加载图表的独立样式关系读取，未声明时返回 undefined。 */
    chartStyle(chart: ChartPart | ChartExPart): ChartStylePart | undefined;
    /** 沿本包已加载图表的配色关系读取，未声明时返回 undefined。 */
    chartColorStyle(chart: ChartPart | ChartExPart): ChartColorStylePart | undefined;
    /** 按包根关系读取核心属性，未声明时返回 undefined。 */
    coreProperties(): CoreProperties | undefined;
}

function resolveDocumentPart(pkg: Package): Part {
    const rel = pkg
        .relationships()
        .find(
            ({ type }) =>
                type === OFFICE_DOCUMENT_REL_TYPE || type === OFFICE_DOCUMENT_STRICT_REL_TYPE,
        );
    if (rel === undefined) {
        throw new DocxError(
            'MISSING_DOCUMENT',
            'Missing officeDocument relationship in package root',
        );
    }
    const path = pkg.resolveRelTarget(rel.id);
    if (path === undefined) {
        throw new DocxError('MISSING_DOCUMENT', `External officeDocument relationship ${rel.id}`);
    }
    const part = pkg.part(path);
    if (part === undefined) {
        throw new DocxError(
            'MISSING_DOCUMENT',
            `Missing document part ${path} referenced by ${rel.id}`,
            { path },
        );
    }
    return part;
}

type SingleRelError =
    | 'INVALID_FONT_TABLE'
    | 'INVALID_CUSTOM_XML'
    | 'INVALID_APP_PROPERTIES'
    | 'INVALID_CUSTOM_PROPERTIES'
    | 'INVALID_STYLES'
    | 'INVALID_NUMBERING'
    | 'INVALID_SETTINGS'
    | 'INVALID_FOOTNOTES'
    | 'INVALID_ENDNOTES'
    | 'INVALID_COMMENTS'
    | 'INVALID_COMMENTS_EXTENDED'
    | 'INVALID_COMMENTS_IDS'
    | 'INVALID_COMMENTS_EXTENSIBLE'
    | 'INVALID_PEOPLE'
    | 'INVALID_THEME'
    | 'INVALID_CHART';
type RelatedError = SingleRelError | 'INVALID_HEADER' | 'INVALID_FOOTER' | 'INVALID_IMAGE';

function matchesType(expected: string | readonly string[], actual: string) {
    return typeof expected === 'string' ? expected === actual : expected.includes(actual);
}

function relationshipError(code: RelatedError, message: string, path: string) {
    return code === 'INVALID_THEME' || code === 'INVALID_CHART'
        ? new DrawingMlError(code, message, { path })
        : new DocxError(code, message, { path });
}

/** 仅沿已建模的正文内容下钻，兼容分支依次访问全部 Choice 和 Fallback。 */
function* graphics(
    items: readonly (BodyBlock | ParagraphContent | RunContent | WordDrawingItem)[],
): Generator<WordGraphic> {
    for (const item of items) {
        switch (item.type) {
            case 'table':
                for (const row of item.table.rows)
                    for (const cell of row.cells) yield* graphics(cell.blocks);
                break;
            case 'paragraph':
                yield* graphics(item.paragraph.content);
                break;
            case 'simpleField':
            case 'hyperlink':
                yield* graphics(item.content);
                break;
            case 'run':
                yield* graphics(item.run.content);
                break;
            case 'drawing':
                yield* graphics(item.drawing.items);
                break;
            case 'alternateContent': {
                const branches = 'alternateContent' in item ? item.alternateContent : item;
                for (const branch of branches.choices)
                    yield* graphics('items' in branch ? branch.items : branch.content);
                const fallback = branches.fallback;
                if (fallback)
                    yield* graphics('items' in fallback ? fallback.items : fallback.content);
                break;
            }
            case 'inline':
            case 'anchor':
                yield item.graphic;
                break;
        }
    }
}

function graphicTargets<T>(
    document: DocumentPart,
    select: (graphic: WordGraphic) => string | undefined,
    load: (id: string) => T,
) {
    let cached: readonly T[] | undefined;
    return () => {
        if (cached) return cached;
        const result: T[] = [];
        for (const graphic of graphics(document.body?.blocks ?? [])) {
            const id = select(graphic);
            if (id !== undefined) result.push(load(id));
        }
        cached = result;
        return cached;
    };
}

type HeaderFooterType = SectionProperties['headerReferences'][number]['type'];

/** 单节显式声明的属性和页眉页脚引用，不应用页别开关或跨节继承。 @public */
export class FSection {
    /** @internal */
    constructor(
        readonly partModel: SectionProperties,
        private readonly parts: DocumentParts,
    ) {}

    /** 加载本节首条匹配的页眉，无对应声明时返回 undefined。 */
    header(type: HeaderFooterType = 'default'): HeaderPart | undefined {
        const ref = this.partModel.headerReferences.find((entry) => entry.type === type);
        return ref && this.parts.header(ref.rId);
    }

    /** 加载本节首条匹配的页脚，无对应声明时返回 undefined。 */
    footer(type: HeaderFooterType = 'default'): FooterPart | undefined {
        const ref = this.partModel.footerReferences.find((entry) => entry.type === type);
        return ref && this.parts.footer(ref.rId);
    }
}

/**
 * Word 文档只读门面。打开时定位并解析主文档。
 * @public
 */
export class FDocument {
    readonly parts: DocumentParts;
    readonly rawPackage: Package;
    readonly rawPart: Part;
    private readonly store = new PartStore();
    private readonly strict: boolean;
    private cachedBlocks?: readonly FBodyBlock[];
    private cachedParagraphs?: readonly FParagraph[];
    private cachedTables?: readonly FTable[];
    private cachedSections?: readonly FSection[];

    private constructor(pkg: Package) {
        this.rawPackage = pkg;
        this.rawPart = resolveDocumentPart(pkg);
        const { document, relNs } = this.store.loadWith(
            this.rawPart,
            parseDocumentPart,
            (result) => result.document,
        );
        this.strict = relNs === OFFICE_REL_STRICT_NS;
        const embeddedImage = (source: Part, rId: string) => {
            if (pkg.part(source.path) !== source)
                throw relationshipError(
                    'INVALID_IMAGE',
                    'Expected a source from this document',
                    source.path,
                );
            return this.resolvePart(
                rId,
                [`${OFFICE_REL_NS}/image`, `${OFFICE_REL_STRICT_NS}/image`],
                'INVALID_IMAGE',
                source,
            );
        };
        const metadata = this.strict ? METADATA_STRICT_NS : METADATA_NS;
        this.parts = {
            fontTable: this.singlePart(
                metadata.fontTableRel,
                'INVALID_FONT_TABLE',
                parseFontTablePart,
            ),
            customXml: this.customXmlItems(metadata),
            appProperties: this.singlePart(
                metadata.extendedPropertiesRel,
                'INVALID_APP_PROPERTIES',
                parseAppPropertiesPart,
                pkg,
            ),
            customProperties: this.singlePart(
                metadata.customPropertiesRel,
                'INVALID_CUSTOM_PROPERTIES',
                parseCustomPropertiesPart,
                pkg,
            ),
            embeddedImage,
            embeddedPictures: graphicTargets(
                document,
                (g) => g.picture?.blipFill.blip?.embed,
                (id) => embeddedImage(this.rawPart, id),
            ),
            charts: graphicTargets(
                document,
                (g) => g.chartRId,
                (id) =>
                    this.store.load(
                        this.resolvePart(id, `${relNs}/chart`, 'INVALID_CHART'),
                        parseChartPart,
                    ),
            ),
            chartExs: graphicTargets(
                document,
                (g) => g.chartExRId,
                (id) =>
                    this.store.load(
                        this.resolvePart(
                            id,
                            'http://schemas.microsoft.com/office/2014/relationships/chartEx',
                            'INVALID_CHART',
                        ),
                        parseChartExPart,
                    ),
            ),
            chartStyle: this.chartRelated('chartStyle', parseChartStylePart),
            chartColorStyle: this.chartRelated('chartColorStyle', parseChartColorStylePart),
            document,
            styles: this.singlePart(`${relNs}/styles`, 'INVALID_STYLES', parseStylesPart),
            numbering: this.singlePart(
                `${relNs}/numbering`,
                'INVALID_NUMBERING',
                parseNumberingPart,
            ),
            settings: this.singlePart(`${relNs}/settings`, 'INVALID_SETTINGS', parseSettingsPart),
            footnotes: this.singlePart(
                this.strict ? FOOTNOTES_STRICT_REL : FOOTNOTES_REL,
                'INVALID_FOOTNOTES',
                parseFootnotesPart,
            ),
            endnotes: this.singlePart(
                this.strict ? ENDNOTES_STRICT_REL : ENDNOTES_REL,
                'INVALID_ENDNOTES',
                parseEndnotesPart,
            ),
            comments: this.singlePart(`${relNs}/comments`, 'INVALID_COMMENTS', parseCommentsPart),
            commentsExtended: this.singlePart(
                'http://schemas.microsoft.com/office/2011/relationships/commentsExtended',
                'INVALID_COMMENTS_EXTENDED',
                parseCommentsExtendedPart,
            ),
            commentsIds: this.singlePart(
                'http://schemas.microsoft.com/office/2016/09/relationships/commentsIds',
                'INVALID_COMMENTS_IDS',
                parseCommentsIdsPart,
            ),
            commentsExtensible: this.singlePart(
                'http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible',
                'INVALID_COMMENTS_EXTENSIBLE',
                parseCommentsExtensiblePart,
            ),
            people: this.singlePart(
                'http://schemas.microsoft.com/office/2011/relationships/people',
                'INVALID_PEOPLE',
                parsePeoplePart,
            ),
            header: (rId) =>
                this.store.load(
                    this.resolvePart(rId, `${relNs}/header`, 'INVALID_HEADER'),
                    parseHeaderPart,
                ),
            footer: (rId) =>
                this.store.load(
                    this.resolvePart(rId, `${relNs}/footer`, 'INVALID_FOOTER'),
                    parseFooterPart,
                ),
            theme: this.singlePart(`${relNs}/theme`, 'INVALID_THEME', parseThemePart),
            coreProperties: () => pkg.coreProperties(),
        };
    }

    private customXmlItems(metadata: typeof METADATA_NS) {
        let cached: readonly CustomXmlItemPart[] | undefined;
        // 通用 XML 数据项不产生诊断，单独缓存以免覆盖同路径业务 Part 的诊断。
        const byPath = new Map<string, CustomXmlItemPart>();
        const loadItem = (part: Part): CustomXmlItemPart => {
            const hit = byPath.get(part.path);
            if (hit) return hit;
            const item = parseCustomXmlItem(part);
            const properties = this.singlePart(
                metadata.customXmlPropsRel,
                'INVALID_CUSTOM_XML',
                parseCustomXmlPropertiesPart,
                part,
            )();
            const result = { ...item, properties };
            byPath.set(part.path, result);
            return result;
        };
        return () => {
            cached ??= this.rawPart
                .relationships()
                .filter((rel) => rel.type === metadata.customXmlRel)
                .map((rel) => loadItem(this.resolvePart(rel.id, rel.type, 'INVALID_CUSTOM_XML')));
            return cached;
        };
    }

    private resolvePart(
        rId: string,
        type: string | readonly string[],
        code: RelatedError,
        source: Part | Package = this.rawPart,
    ): Part {
        const rel = source.relationship(rId);
        const path = rel && matchesType(type, rel.type) ? source.resolveRelTarget(rId) : undefined;
        if (path === undefined)
            throw relationshipError(
                code,
                `Expected internal relationship ${rId} of type ${type}`,
                'path' in source ? source.path : '/_rels/.rels',
            );
        const part = this.rawPackage.part(path);
        if (part === undefined)
            throw relationshipError(code, `Missing part ${path} referenced by ${rId}`, path);
        return part;
    }

    private chartRelated<T extends XmlPartModel>(
        kind: 'chartStyle' | 'chartColorStyle',
        parse: (part: Part) => T,
    ) {
        const types = [2011, 2012].map(
            (year) => `http://schemas.microsoft.com/office/${year}/relationships/${kind}`,
        );
        const loaders = new Map<ChartPart | ChartExPart, () => T | undefined>();
        return (chart: ChartPart | ChartExPart) => {
            if (
                !this.store.hasCached<ChartPart | ChartExPart>(parseChartPart, chart.path, chart) &&
                !this.store.hasCached<ChartPart | ChartExPart>(parseChartExPart, chart.path, chart)
            )
                throw relationshipError(
                    'INVALID_CHART',
                    'Expected a chart from this document',
                    chart.path,
                );
            let load = loaders.get(chart);
            if (!load) {
                load = this.singlePart(types, 'INVALID_CHART', parse, chart.rawPart);
                loaders.set(chart, load);
            }
            return load();
        };
    }

    /** 仅在关系检查和解析成功后缓存结果，包括没有该关系的情况。 */
    private singlePart<T extends XmlPartModel>(
        type: string | readonly string[],
        code: SingleRelError,
        parse: (part: Part) => T,
        source: Part | Package = this.rawPart,
    ): () => T | undefined {
        let loaded = false;
        let cached: T | undefined;
        return () => {
            if (loaded) return cached;
            const matches = source.relationships().filter((rel) => matchesType(type, rel.type));
            if (matches.length > 1)
                throw relationshipError(
                    code,
                    `Duplicate relationships of type ${type}`,
                    'path' in source ? source.path : '/_rels/.rels',
                );
            const [rel] = matches;
            if (rel) cached = this.store.load(this.resolvePart(rel.id, type, code, source), parse);
            loaded = true;
            return cached;
        };
    }

    static open(bytes: Uint8Array, options?: OpenDocumentOptions): FDocument {
        return new FDocument(openPackage(bytes, options));
    }

    /** 按文档顺序返回正文直属段落与表格，无正文时返回空数组。 */
    blocks(): readonly FBodyBlock[] {
        this.cachedBlocks ??= wrapBlocks(this.parts.document.body?.blocks ?? [], this.strict);
        return this.cachedBlocks;
    }

    /** 正文直属段落，与 blocks() 共享实例。 */
    paragraphs(): readonly FParagraph[] {
        this.cachedParagraphs ??= this.blocks().filter((block) => block.kind === 'paragraph');
        return this.cachedParagraphs;
    }

    /** 正文直属表格，与 blocks() 共享实例。 */
    tables(): readonly FTable[] {
        this.cachedTables ??= this.blocks().filter((block) => block.kind === 'table');
        return this.cachedTables;
    }

    /** 先收集正文直属段落内的节属性，再追加正文末节。只返回显式声明。 */
    sections(): readonly FSection[] {
        if (this.cachedSections) return this.cachedSections;
        const body = this.parts.document.body;
        const sections: FSection[] = [];
        for (const block of body?.blocks ?? []) {
            if (block.type !== 'paragraph') continue;
            const section = block.paragraph.pPr?.sectPr;
            if (section) sections.push(new FSection(section, this.parts));
        }
        if (body?.sectPr) sections.push(new FSection(body.sectPr, this.parts));
        this.cachedSections = sections;
        return sections;
    }

    /** 以换行符连接正文直属段落文本，跳过表格，不求值域或计算编号。 */
    text(): string {
        return this.paragraphs()
            .map((p) => p.text())
            .join('\n');
    }

    /** 只聚合已加载 Part 的诊断。 */
    diagnostics(): readonly PartDiagnostic[] {
        return this.store.diagnostics();
    }

    /** 与主文档 Part 共享按需解析的 XML Tree。 */
    xmlDocument(): XmlDocument {
        return this.parts.document.xmlDocument();
    }
}

/**
 * 从 OPC 包字节打开 Word 文档。
 * @public
 */
export function openDocument(bytes: Uint8Array, options?: OpenDocumentOptions): FDocument {
    return FDocument.open(bytes, options);
}
