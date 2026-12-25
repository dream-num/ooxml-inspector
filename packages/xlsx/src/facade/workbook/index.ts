import { DrawingMlError, PartStore, parseThemePart } from '@ooxml-inspector/drawingml';
import type {
    ChartColorStylePart,
    ChartDrawingPart,
    ChartExPart,
    ChartPart,
    ChartStylePart,
    PartDiagnostic,
    ThemeOverridePart,
    ThemePart,
} from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import type { CoreProperties, OpenPackageOptions, Package, Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';
import { parseSlicerCachePart } from '../../parts/slicer-cache/index.js';
import type { SlicerCacheDefinitionPart } from '../../parts/slicer-cache/model.js';
import { parseTimelineCachePart } from '../../parts/timelines/index.js';
import type { TimelineCacheDefinitionPart } from '../../parts/timelines/model.js';
import { lazySlicerCaches } from '../shared/slicer-parts.js';
import { lazyTimelineParts } from '../shared/timeline-parts.js';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS, isOfficeRelType } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { parseCalcChainPart } from '../../parts/calc-chain/index.js';
import type { CalcChainPart } from '../../parts/calc-chain/index.js';
import { parseChartsheetPart } from '../../parts/chartsheet/index.js';
import type { ChartsheetPart } from '../../parts/chartsheet/index.js';
import { parseConnectionsPart } from '../../parts/connections/index.js';
import type { ConnectionsPart } from '../../parts/connections/model.js';
import {
    parseCustomPropertiesPart,
    parseExtendedPropertiesPart,
} from '../../parts/doc-props/index.js';
import type { CustomPropertiesPart, ExtendedPropertiesPart } from '../../parts/doc-props/index.js';
import type { ExternalLinkPart } from '../../parts/external-links/index.js';
import {
    type FeaturePropertyBagsPart,
    parseFeaturePropertyBagsPart,
} from '../../parts/feature-property-bags/index.js';
import type { MetadataPart } from '../../parts/metadata/index.js';
import { PERSON_REL_TYPE, parsePersonsPart } from '../../parts/persons/index.js';
import type { Person, PersonsPart } from '../../parts/persons/index.js';
import type { PivotCacheDefinitionPart } from '../../parts/pivot-cache-definition/index.js';
import type { PivotCacheRecordsPart } from '../../parts/pivot-cache-records/index.js';
import type { PivotTablePart } from '../../parts/pivot-table/index.js';
import type {
    RichValueDataPart,
    RichValueRelsPart,
    RichValueStructurePart,
    RichValueTypesPart,
} from '../../parts/rich-values/model.js';
import { parseSharedStringsPart } from '../../parts/shared-strings/index.js';
import type { SharedStringsPart } from '../../parts/shared-strings/index.js';
import { parseStylesPart } from '../../parts/styles/index.js';
import type { StylesPart } from '../../parts/styles/index.js';
import type { TablePart } from '../../parts/table/index.js';
import {
    type VolatileDependenciesPart,
    parseVolatileDependenciesPart,
} from '../../parts/volatile-dependencies/index.js';
import { parseWorkbookPart } from '../../parts/workbook/index.js';
import type { DefinedName, SheetState, WorkbookPart } from '../../parts/workbook/index.js';
import { parseWorksheetPart } from '../../parts/worksheet/index.js';
import type { WorksheetPart } from '../../parts/worksheet/index.js';
import { parseXmlMapsPart } from '../../parts/xml-maps/index.js';
import type { XmlMapsPart } from '../../parts/xml-maps/model.js';
import { FChartsheet } from '../chartsheet.js';
import { createLazySingleRelPart } from '../shared/lazy-rel-part.js';
import { normalizeName } from '../shared/name-match.js';
import { resolveRichTextValue } from '../shared/text.js';
import type { FNamedStyle, FStyle } from '../style.js';
import { createStyleLookup } from '../style.js';
import { FWorksheet } from '../worksheet/index.js';
import { createRichValueLookup } from '../worksheet/rich-value.js';
import { WorkbookRelLoader } from './rel-loader.js';
import { metadataAndRichValueParts } from './rich-values.js';

const EXTENDED_PROPS_REL_TYPES = new Set([
    `${OFFICE_REL_NS}/extended-properties`,
    `${OFFICE_REL_STRICT_NS}/extendedProperties`,
]);
const CUSTOM_PROPS_REL_TYPES = new Set([
    `${OFFICE_REL_NS}/custom-properties`,
    `${OFFICE_REL_STRICT_NS}/customProperties`,
]);

/**
 * 打开工作簿的可选配置。
 * @public
 */
export type OpenWorkbookOptions = OpenPackageOptions;

/**
 * 工作簿内已建模的页签判别联合（普通工作表 `FWorksheet` 或图表工作表 `FChartsheet`）。
 * @public
 */
export type FSheet = FWorksheet | FChartsheet;

/**
 * 工作簿 `<sheets>` 页签种类。未建模的页签和显式空 `r:id` 的页签归为 `other`。
 * @public
 */
export type WorkbookTabKind = 'worksheet' | 'chartsheet' | 'other';

/**
 * 零解析的工作簿页签元数据（按 `workbook.xml` `<sheets>` 原始顺序排列）。
 * @public
 */
export interface WorkbookTab {
    /** 在 `workbook.xml` `<sheets>` 中的 0-based 原始位置（与 `activeTab`、`localSheetId` 同坐标系）。 */
    readonly tabIndex: number;
    readonly kind: WorkbookTabKind;
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState;
}

/**
 * `FWorkbook.definedName()` / `FWorkbook.definedNames()` 的作用域查找选项。
 * @public
 */
export interface WorkbookDefinedNameOptions {
    /** 目标工作表作用域（可传页签名或 `FSheet` 实例；大小写不敏感）。 */
    readonly sheet?: string | FSheet;
    /** 为 `true` 时仅匹配指定工作表的局部定义名称，不回退全局定义名称。 */
    readonly localOnly?: boolean;
}

/**
 * 工作簿级表格查找命中结果。
 * @public
 */
export interface WorkbookTableMatch {
    readonly worksheet: FWorksheet;
    readonly table: TablePart;
}

/**
 * 工作簿及包级 1:1 OOXML Part Model 统一按需访问入口（挂载在 `wb.parts`）。
 * @public
 */
export interface WorkbookParts {
    /** `xl/workbook.xml` 忠实只读模型。 */
    readonly workbook: WorkbookPart;
    /** 按工作簿中的引用顺序读取切片器缓存，保留重复引用。 */
    slicerCaches(): readonly SlicerCacheDefinitionPart[];
    /** 按工作簿扩展中的引用顺序按需加载时间线缓存，保留重复位置。 */
    timelineCaches(): readonly TimelineCacheDefinitionPart[];
    /** 按需流式解析并缓存 `xl/sharedStrings.xml`（不含 `sharedStrings` 关系时返回 `undefined`）。 */
    sharedStrings(): SharedStringsPart | undefined;
    /** 按需流式解析并缓存 `xl/styles.xml`（不含 `styles` 关系时返回 `undefined`）。 */
    styles(): StylesPart | undefined;
    /** 按需流式解析并缓存 `xl/theme/theme*.xml`（不含 `theme` 关系时返回 `undefined`）。 */
    theme(): ThemePart | undefined;
    /** 沿本工作簿普通图表的 userShapes 显式引用读取绘图。没有引用时返回 undefined。 */
    chartDrawing(chart: ChartPart): ChartDrawingPart | undefined;
    /** 按本工作簿中普通图表或 ChartEx 的关系读取样式。无样式关系时返回 undefined。 */
    chartStyle(chart: ChartPart | ChartExPart): ChartStylePart | undefined;
    /** 按本工作簿中普通图表或 ChartEx 的关系读取配色。无配色关系时返回 undefined。 */
    chartColorStyle(chart: ChartPart | ChartExPart): ChartColorStylePart | undefined;
    /** 按本工作簿中普通图表或 ChartEx 的关系读取主题覆盖，不合并工作簿主题。无关系时返回 undefined。 */
    chartThemeOverride(chart: ChartPart | ChartExPart): ThemeOverridePart | undefined;
    /** 按需流式解析并缓存 `xl/metadata.xml`（不含 `sheetMetadata` 关系时返回 `undefined`）。 */
    metadata(): MetadataPart | undefined;
    /** 富值数据和回退值，按需加载，不解析结构索引。 */
    richValueData(): RichValueDataPart | undefined;
    /** 富值结构与有序键声明。 */
    richValueStructure(): RichValueStructurePart | undefined;
    /** 全局与各类型的富值键标志。 */
    richValueTypes(): RichValueTypesPart | undefined;
    /** 富值属性的关系 ID 列表，不读取图片。 */
    richValueRels(): RichValueRelsPart | undefined;
    /** 按需流式解析并缓存 `xl/calcChain.xml`（不含 `calcChain` 关系时返回 `undefined`）。 */
    calcChain(): CalcChainPart | undefined;
    /** 按需读取并缓存工作簿易失依赖。无关系时返回 `undefined`，不访问外部数据源。 */
    volatileDependencies(): VolatileDependenciesPart | undefined;
    /** 按需读取并缓存工作簿连接。无关系时返回 `undefined`，不访问数据源。 */
    connections(): ConnectionsPart | undefined;
    /** 按 xmlMaps 隐式关系读取工作簿 XML 映射。无关系返回 undefined，关系或目标损坏时在访问处报错。 */
    xmlMaps(): XmlMapsPart | undefined;
    /** 按工作簿关系独立读取功能属性包。无关系返回 undefined，关系或目标损坏在访问时报错。 */
    featurePropertyBags(): FeaturePropertyBagsPart | undefined;
    /** 按需流式解析并缓存 `docProps/core.xml`（不含 `core-properties` 关系时返回 `undefined`）。 */
    coreProperties(): CoreProperties | undefined;
    /** 按需流式解析并缓存 `docProps/app.xml`（不含 `extended-properties` 关系时返回 `undefined`）。 */
    extendedProperties(): ExtendedPropertiesPart | undefined;
    /** 按需流式解析并缓存 `docProps/custom.xml`（不含 `custom-properties` 关系时返回 `undefined`）。 */
    customProperties(): CustomPropertiesPart | undefined;
    /** 按 `<externalReferences>` 顺序按需流式解析并缓存全部 `xl/externalLinks/externalLink*.xml`。 */
    externalLinks(): readonly ExternalLinkPart[];
    /** 仅按工作簿 x15:pivotTableReferences 声明顺序加载透视表，保留重复引用。未声明时返回空数组。 */
    pivotTables(): readonly PivotTablePart[];
    /** 在标准、x14 和 x15 的 pivotCaches 中按 cacheId 仅读取命中的定义，不读取记录。未声明时返回 undefined。 */
    pivotCacheDefinition(cacheId: number): PivotCacheDefinitionPart | undefined;
    /** 先读标准声明，再按 extLst 顺序读取 x14 和 x15 的缓存定义。保留重复引用，全部成功后缓存数组，不读取记录。 */
    pivotCacheDefinitions(): readonly PivotCacheDefinitionPart[];
    /** 按标准、x14 或 x15 的 cacheId 沿定义读取并缓存记录。未声明该缓存或定义未引用记录时返回 undefined。 */
    pivotCacheRecords(cacheId: number): PivotCacheRecordsPart | undefined;
    /** 按需流式解析并缓存 `xl/persons/person.xml`（不含 `person` 关系时返回 `undefined`）。 */
    persons(): PersonsPart | undefined;
}

interface TabEntry {
    readonly tab: WorkbookTab;
    readonly rId: string;
    readonly part: Part | undefined;
    readonly relTarget: string | undefined;
}

/**
 * 只读 SpreadsheetML 工作簿高层门面，内部编排忠实 Part Model。
 * @public
 */
export class FWorkbook {
    private readonly tabEntries: readonly TabEntry[];
    private readonly worksheetTabIndices: readonly number[];
    private readonly chartsheetTabIndices: readonly number[];
    private readonly allTabIndexByLowerName: ReadonlyMap<string, number>;
    private readonly sheetTabIndexByLowerName: ReadonlyMap<string, number>;
    private readonly worksheetPosByLowerName: ReadonlyMap<string, number>;
    private readonly chartsheetPosByLowerName: ReadonlyMap<string, number>;

    private readonly tabCache: Array<FSheet | undefined>;
    private cachedSheets: readonly FSheet[] | undefined;
    private cachedWorksheets: readonly FWorksheet[] | undefined;
    private cachedChartsheets: readonly FChartsheet[] | undefined;

    private cachedSharedStringsPlain: readonly string[] | undefined;
    private cachedPersonsByUpperId: ReadonlyMap<string, Person> | undefined;
    private cachedTables: readonly WorkbookTableMatch[] | undefined;
    private cachedTableByLowerName: ReadonlyMap<string, WorkbookTableMatch> | undefined;
    private readonly store = new PartStore();
    private readonly richValueLookup: ReturnType<typeof createRichValueLookup>;
    private readonly styleLookup = createStyleLookup(
        () => this.parts.styles(),
        () => this.parts.theme(),
    );
    private readonly relLoader = new WorkbookRelLoader(this.store);

    /** 是否采用 1904 日期基准（`<workbookPr date1904="1"/>`，省略时默认为 `false`）。 */
    readonly date1904: boolean;
    /** 按 `<sheets>` 原始顺序排列的全部页签零解析元数据。 */
    readonly tabs: readonly WorkbookTab[];
    /** 普通工作表过滤投影的名称列表（与 `worksheets()` / `worksheetAt()` 一一对应）。 */
    readonly worksheetNames: readonly string[];
    /** 图表工作表过滤投影的名称列表（与 `chartsheets()` / `chartsheetAt()` 一一对应）。 */
    readonly chartsheetNames: readonly string[];
    /** 工作簿及包级 1:1 OOXML Part Model 统一按需访问入口。 */
    readonly parts: WorkbookParts;
    /** 底层只读 OPC `Package`。 */
    readonly rawPackage: Package;
    /** `workbook.xml` 对应的底层 OPC `Part`。 */
    readonly rawPart: Part;

    private constructor(rawPackage: Package, part: WorkbookPart, tabEntries: readonly TabEntry[]) {
        this.rawPackage = rawPackage;
        this.rawPart = part.rawPart;
        this.store.register(part);
        this.date1904 = part.workbookPr?.date1904 ?? false;
        this.tabEntries = tabEntries;
        this.tabCache = new Array<FSheet | undefined>(tabEntries.length);

        const tabs: WorkbookTab[] = [];
        const worksheetTabIndices: number[] = [];
        const chartsheetTabIndices: number[] = [];
        const worksheetNames: string[] = [];
        const chartsheetNames: string[] = [];
        const allTabIndexByLowerName = new Map<string, number>();
        const sheetTabIndexByLowerName = new Map<string, number>();
        const worksheetPosByLowerName = new Map<string, number>();
        const chartsheetPosByLowerName = new Map<string, number>();

        for (const entry of tabEntries) {
            const { tab } = entry;
            tabs.push(tab);
            const lower = normalizeName(tab.name);
            if (!allTabIndexByLowerName.has(lower)) {
                allTabIndexByLowerName.set(lower, tab.tabIndex);
            }
            if (tab.kind === 'worksheet') {
                const wsPos = worksheetTabIndices.length;
                worksheetTabIndices.push(tab.tabIndex);
                worksheetNames.push(tab.name);
                if (!sheetTabIndexByLowerName.has(lower)) {
                    sheetTabIndexByLowerName.set(lower, tab.tabIndex);
                }
                if (!worksheetPosByLowerName.has(lower)) {
                    worksheetPosByLowerName.set(lower, wsPos);
                }
            } else if (tab.kind === 'chartsheet') {
                const csPos = chartsheetTabIndices.length;
                chartsheetTabIndices.push(tab.tabIndex);
                chartsheetNames.push(tab.name);
                if (!sheetTabIndexByLowerName.has(lower)) {
                    sheetTabIndexByLowerName.set(lower, tab.tabIndex);
                }
                if (!chartsheetPosByLowerName.has(lower)) {
                    chartsheetPosByLowerName.set(lower, csPos);
                }
            }
        }

        this.tabs = tabs;
        this.worksheetTabIndices = worksheetTabIndices;
        this.chartsheetTabIndices = chartsheetTabIndices;
        this.worksheetNames = worksheetNames;
        this.chartsheetNames = chartsheetNames;
        this.allTabIndexByLowerName = allTabIndexByLowerName;
        this.sheetTabIndexByLowerName = sheetTabIndexByLowerName;
        this.worksheetPosByLowerName = worksheetPosByLowerName;
        this.chartsheetPosByLowerName = chartsheetPosByLowerName;

        const pivotCacheRefs = part.pivotCaches.concat(
            part.extLst.flatMap((ext) =>
                ext.type === 'x14PivotCaches' || ext.type === 'x15PivotCaches'
                    ? ext.pivotCaches
                    : [],
            ),
        );
        this.parts = {
            workbook: part,
            timelineCaches: lazyTimelineParts(
                this.rawPart,
                'timelineCache',
                () =>
                    part.extLst.flatMap((ext) =>
                        ext.type === 'timelineCacheRefs' ? ext.timelineCacheRefs : [],
                    ),
                this.store,
                parseTimelineCachePart,
            ),
            slicerCaches: lazySlicerCaches(
                this.rawPart,
                () =>
                    part.extLst.flatMap((ext) =>
                        ext.type === 'slicerCaches' ? ext.slicerCaches : [],
                    ),
                this.store,
                parseSlicerCachePart,
            ),
            sharedStrings: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'sharedStrings',
                match: (rel) => isOfficeRelType(rel.type, 'sharedStrings'),
                store: this.store,
                parse: parseSharedStringsPart,
                errorCode: 'INVALID_SHARED_STRINGS',
            }),
            styles: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'styles',
                match: (rel) => isOfficeRelType(rel.type, 'styles'),
                store: this.store,
                parse: parseStylesPart,
                errorCode: 'INVALID_STYLES',
            }),
            chartDrawing: (chart) => this.relLoader.loadChartDrawing(chart),
            chartStyle: (chart) => this.relLoader.loadChartStyle(chart),
            chartColorStyle: (chart) => this.relLoader.loadChartColorStyle(chart),
            chartThemeOverride: (chart) => this.relLoader.loadChartThemeOverride(chart),
            theme: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'theme',
                match: (rel) => isOfficeRelType(rel.type, 'theme'),
                store: this.store,
                parse: parseThemePart,
                createError: (message, path) =>
                    new DrawingMlError(
                        'INVALID_THEME',
                        message,
                        path !== undefined ? { path } : undefined,
                    ),
            }),
            ...metadataAndRichValueParts(this.rawPart, this.store),
            calcChain: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'calcChain',
                match: (rel) => isOfficeRelType(rel.type, 'calcChain'),
                store: this.store,
                parse: parseCalcChainPart,
                errorCode: 'INVALID_CALC_CHAIN',
            }),
            volatileDependencies: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'volatileDependencies',
                match: (rel) => isOfficeRelType(rel.type, 'volatileDependencies'),
                store: this.store,
                parse: parseVolatileDependenciesPart,
                errorCode: 'INVALID_VOLATILE_DEPENDENCIES',
            }),
            xmlMaps: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'xmlMaps',
                match: (rel) => isOfficeRelType(rel.type, 'xmlMaps'),
                store: this.store,
                parse: parseXmlMapsPart,
                errorCode: 'INVALID_XML_MAPS',
            }),
            featurePropertyBags: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'FeaturePropertyBag',
                match: (rel) =>
                    rel.type ===
                    'http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag',
                store: this.store,
                parse: parseFeaturePropertyBagsPart,
                errorCode: 'INVALID_FEATURE_PROPERTY_BAGS',
            }),
            connections: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'connections',
                match: (rel) => isOfficeRelType(rel.type, 'connections'),
                store: this.store,
                parse: parseConnectionsPart,
                errorCode: 'INVALID_CONNECTIONS',
            }),
            coreProperties: () => this.rawPackage.coreProperties(),
            extendedProperties: createLazySingleRelPart({
                source: this.rawPackage,
                ownerLabel: 'Package',
                relLabel: 'extended-properties',
                match: (rel) => EXTENDED_PROPS_REL_TYPES.has(rel.type),
                store: this.store,
                parse: parseExtendedPropertiesPart,
                errorCode: 'INVALID_EXTENDED_PROPERTIES',
            }),
            customProperties: createLazySingleRelPart({
                source: this.rawPackage,
                ownerLabel: 'Package',
                relLabel: 'custom-properties',
                match: (rel) => CUSTOM_PROPS_REL_TYPES.has(rel.type),
                store: this.store,
                parse: parseCustomPropertiesPart,
                errorCode: 'INVALID_CUSTOM_PROPERTIES',
            }),
            externalLinks: () =>
                this.relLoader.loadExternalLinkParts(
                    this.rawPart,
                    this.parts.workbook.externalReferences,
                ),
            pivotTables: () => this.relLoader.loadWorkbookPivotTables(part),
            pivotCacheDefinition: (cacheId) => {
                const ref = pivotCacheRefs.find((entry) => entry.cacheId === cacheId);
                return ref && this.relLoader.loadPivotCacheDefinition(this.rawPart, ref.rId);
            },
            pivotCacheDefinitions: () =>
                this.relLoader.loadPivotCacheDefinitions(this.rawPart, pivotCacheRefs),
            pivotCacheRecords: (cacheId) => {
                const definition = this.parts.pivotCacheDefinition(cacheId);
                return definition && this.relLoader.loadPivotCacheRecords(definition);
            },
            persons: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'person',
                match: (rel) => rel.type === PERSON_REL_TYPE,
                store: this.store,
                parse: parsePersonsPart,
                errorCode: 'INVALID_PERSONS',
            }),
        };
        this.richValueLookup = createRichValueLookup(this.parts);
    }

    /** 同步读取并打开 `.xlsx` / `.xlsm` / `.xltx` 字节流。 */
    static open(bytes: Uint8Array, options?: OpenWorkbookOptions): FWorkbook {
        const pkg = openPackage(bytes, options);

        const officeDocRel = pkg
            .relationships()
            .find((rel) => isOfficeRelType(rel.type, 'officeDocument'));
        const wbPart = officeDocRel !== undefined ? pkg.resolveRel(officeDocRel.id) : undefined;
        if (wbPart === undefined) {
            throw new XlsxError(
                'MISSING_WORKBOOK',
                'OPC package does not contain an officeDocument workbook part',
            );
        }

        const workbookPart = parseWorkbookPart(wbPart);
        const tabEntries: TabEntry[] = [];

        for (let tabIndex = 0; tabIndex < workbookPart.sheets.length; tabIndex++) {
            const ref = workbookPart.sheets[tabIndex];
            if (ref === undefined) {
                continue;
            }
            const rel = ref.rId === '' ? undefined : wbPart.relationship(ref.rId);
            if (rel === undefined && ref.rId !== '') {
                throw new XlsxError(
                    'MISSING_SHEET_PART',
                    `Relationship ${JSON.stringify(ref.rId)} for sheet ${JSON.stringify(ref.name)} not found`,
                    { path: wbPart.path },
                );
            }

            let kind: WorkbookTabKind = 'other';
            let resolvedPart: Part | undefined;
            if (rel && isOfficeRelType(rel.type, 'worksheet')) {
                kind = 'worksheet';
                resolvedPart = wbPart.resolveRel(ref.rId);
                if (resolvedPart === undefined) {
                    const targetPath = wbPart.resolveRelTarget(ref.rId);
                    throw new XlsxError(
                        'MISSING_SHEET_PART',
                        `Target part for sheet ${JSON.stringify(ref.name)} (${targetPath ?? rel.target}) is missing`,
                        { path: targetPath ?? wbPart.path },
                    );
                }
            } else if (rel && isOfficeRelType(rel.type, 'chartsheet')) {
                kind = 'chartsheet';
                resolvedPart = wbPart.resolveRel(ref.rId);
            }

            tabEntries.push({
                tab: {
                    tabIndex,
                    kind,
                    name: ref.name,
                    sheetId: ref.sheetId,
                    state: ref.state ?? 'visible',
                },
                rId: ref.rId,
                part: resolvedPart,
                relTarget: rel?.target,
            });
        }

        return new FWorkbook(pkg, workbookPart, tabEntries);
    }

    /** 首次调用时按需解析并缓存 `workbook.xml` 底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument {
        return this.parts.workbook.xmlDocument();
    }

    // ------------------------------------------------------------------
    // 全页签视图（对应 <sheets> 原始顺序，下标 = activeTab = localSheetId）
    // ------------------------------------------------------------------

    /** 判断是否存在指定名称的已建模页签（`FWorksheet` 或 `FChartsheet`，大小写不敏感，零 XML 解析）。 */
    hasSheet(name: string): boolean {
        return this.sheetTabIndexByLowerName.has(normalizeName(name));
    }

    /** 按名称查找页签（`FWorksheet | FChartsheet`，大小写不敏感）。 */
    sheet(name: string): FSheet | undefined {
        const tabIndex = this.sheetTabIndexByLowerName.get(normalizeName(name));
        return tabIndex !== undefined ? this.loadTab(tabIndex) : undefined;
    }

    /** 按 `<sheets>` 中的 0-based `tabIndex` 查找页签（越界或非已建模类型返回 `undefined`）。 */
    sheetAt(tabIndex: number): FSheet | undefined {
        if (!Number.isSafeInteger(tabIndex) || tabIndex < 0 || tabIndex >= this.tabEntries.length) {
            return undefined;
        }
        return this.loadTab(tabIndex);
    }

    /** 按 `<sheets>` 原始顺序返回全部已建模页签（`FWorksheet | FChartsheet`）。 */
    sheets(): readonly FSheet[] {
        if (this.cachedSheets === undefined) {
            const list: FSheet[] = [];
            for (let i = 0; i < this.tabEntries.length; i++) {
                const loaded = this.loadTab(i);
                if (loaded !== undefined) {
                    list.push(loaded);
                }
            }
            this.cachedSheets = list;
        }
        return this.cachedSheets;
    }

    /** 按 `<bookViews><workbookView activeTab>`（省略时默认为 `0`）定位当前激活页签。 */
    activeSheet(): FSheet | undefined {
        const activeTab = this.parts.workbook.bookViews[0]?.activeTab ?? 0;
        return this.sheetAt(activeTab);
    }

    // ------------------------------------------------------------------
    // 过滤投影：普通工作表（FWorksheet）
    // ------------------------------------------------------------------

    /** 判断是否存在指定名称的普通工作表（大小写不敏感，零 XML 解析）。 */
    hasWorksheet(name: string): boolean {
        return this.worksheetPosByLowerName.has(normalizeName(name));
    }

    /** 按名称查找普通工作表（大小写不敏感）。 */
    worksheet(name: string): FWorksheet | undefined {
        const pos = this.worksheetPosByLowerName.get(normalizeName(name));
        return pos !== undefined ? this.worksheetAt(pos) : undefined;
    }

    /** 按普通工作表过滤投影中的 0-based 位置查找工作表（与 `worksheetNames[index]` 对齐）。 */
    worksheetAt(index: number): FWorksheet | undefined {
        if (!Number.isSafeInteger(index) || index < 0 || index >= this.worksheetTabIndices.length) {
            return undefined;
        }
        const tabIndex = this.worksheetTabIndices[index];
        if (tabIndex === undefined) {
            return undefined;
        }
        const loaded = this.loadTab(tabIndex);
        return loaded?.kind === 'worksheet' ? loaded : undefined;
    }

    /** 按 `<sheets>` 文档顺序返回全部普通工作表。 */
    worksheets(): readonly FWorksheet[] {
        if (this.cachedWorksheets === undefined) {
            const list: FWorksheet[] = [];
            for (const tabIndex of this.worksheetTabIndices) {
                const loaded = this.loadTab(tabIndex);
                if (loaded?.kind === 'worksheet') {
                    list.push(loaded);
                }
            }
            this.cachedWorksheets = list;
        }
        return this.cachedWorksheets;
    }

    // ------------------------------------------------------------------
    // 过滤投影：图表工作表（FChartsheet）
    // ------------------------------------------------------------------

    /** 判断是否存在指定名称的图表工作表（大小写不敏感，零 XML 解析）。 */
    hasChartsheet(name: string): boolean {
        return this.chartsheetPosByLowerName.has(normalizeName(name));
    }

    /** 按名称查找图表工作表（大小写不敏感）。 */
    chartsheet(name: string): FChartsheet | undefined {
        const pos = this.chartsheetPosByLowerName.get(normalizeName(name));
        return pos !== undefined ? this.chartsheetAt(pos) : undefined;
    }

    /** 按图表工作表过滤投影中的 0-based 位置查找图表工作表（与 `chartsheetNames[index]` 对齐）。 */
    chartsheetAt(index: number): FChartsheet | undefined {
        if (
            !Number.isSafeInteger(index) ||
            index < 0 ||
            index >= this.chartsheetTabIndices.length
        ) {
            return undefined;
        }
        const tabIndex = this.chartsheetTabIndices[index];
        if (tabIndex === undefined) {
            return undefined;
        }
        const loaded = this.loadTab(tabIndex);
        return loaded?.kind === 'chartsheet' ? loaded : undefined;
    }

    /** 按 `<sheets>` 文档顺序返回全部图表工作表。 */
    chartsheets(): readonly FChartsheet[] {
        if (this.cachedChartsheets === undefined) {
            const list: FChartsheet[] = [];
            for (const tabIndex of this.chartsheetTabIndices) {
                const loaded = this.loadTab(tabIndex);
                if (loaded?.kind === 'chartsheet') {
                    list.push(loaded);
                }
            }
            this.cachedChartsheets = list;
        }
        return this.cachedChartsheets;
    }

    // ------------------------------------------------------------------
    // 工作簿级跨表查找与常用语义辅助
    // ------------------------------------------------------------------

    /** 查询默认单元格格式 cellXfs[0]，缺少该记录时返回 undefined。 */
    defaultStyle(): FStyle | undefined {
        return this.styleLookup.selected(undefined, this.parts.workbook.path);
    }

    /** 按文件顺序枚举全部命名样式声明，包括隐藏和未命名项。 */
    namedStyles(): readonly FNamedStyle[] {
        return this.styleLookup.namedStyles();
    }

    /** 按文件中的名称查找，忽略大小写。 */
    namedStyle(name: string): FNamedStyle | undefined {
        return this.styleLookup.namedStyle(name);
    }

    /** 按内建 ID 0 查找 Normal，名称可随文件语言变化。 */
    normalStyle(): FNamedStyle | undefined {
        return this.styleLookup.normalStyle();
    }

    /**
     * 按名称查找定义名称（大小写不敏感）。
     * - 未指定 `options.sheet`：查找工作簿全局定义名称（`localSheetId === undefined`）；
     * - 指定 `options.sheet`：优先查找该表局部定义名称（`localSheetId === tabIndex`），未命中且 `localOnly` 非 `true` 时回退全局。
     */
    definedName(name: string, options?: WorkbookDefinedNameOptions): DefinedName | undefined {
        const targetLower = normalizeName(name);
        const all = this.parts.workbook.definedNames;

        if (options?.sheet === undefined) {
            if (options?.localOnly === true) {
                return undefined;
            }
            return all.find(
                (dn) => dn.localSheetId === undefined && normalizeName(dn.name) === targetLower,
            );
        }

        const tabIndex = this.resolveScopeTabIndex(options.sheet);
        if (tabIndex === undefined) {
            return undefined;
        }

        const local = all.find(
            (dn) => dn.localSheetId === tabIndex && normalizeName(dn.name) === targetLower,
        );
        if (local !== undefined || options.localOnly === true) {
            return local;
        }
        return all.find(
            (dn) => dn.localSheetId === undefined && normalizeName(dn.name) === targetLower,
        );
    }

    /**
     * 列出当前作用域内可见的全部定义名称（不传 `options.sheet` 返回全局定义名称；
     * 传 `options.sheet` 返回该表局部名称与未被同名局部名称遮蔽的全局名称；`localOnly: true` 仅返回局部名称）。
     */
    definedNames(options?: WorkbookDefinedNameOptions): readonly DefinedName[] {
        const all = this.parts.workbook.definedNames;

        if (options?.sheet === undefined) {
            if (options?.localOnly === true) {
                return [];
            }
            return all.filter((dn) => dn.localSheetId === undefined);
        }

        const tabIndex = this.resolveScopeTabIndex(options.sheet);
        if (tabIndex === undefined) {
            return [];
        }

        const locals = all.filter((dn) => dn.localSheetId === tabIndex);
        if (options.localOnly === true) {
            return locals;
        }
        const localNames = new Set(locals.map((dn) => normalizeName(dn.name)));
        const globals = all.filter(
            (dn) => dn.localSheetId === undefined && !localNames.has(normalizeName(dn.name)),
        );
        return [...locals, ...globals];
    }

    /** 跨全部普通工作表按 `name` 或 `displayName` 查找表格（大小写不敏感）。 */
    table(name: string): WorkbookTableMatch | undefined {
        this.ensureTablesLoaded();
        return this.cachedTableByLowerName?.get(normalizeName(name));
    }

    /** 按工作表与 `<tableParts>` 文档顺序返回工作簿内全部表格及其所属工作表。 */
    tables(): readonly WorkbookTableMatch[] {
        this.ensureTablesLoaded();
        return this.cachedTables ?? [];
    }

    /** 按人员 GUID（大小写不敏感）查找 `xl/persons/person.xml` 中的人员条目。 */
    person(id: string): Person | undefined {
        if (this.cachedPersonsByUpperId === undefined) {
            const part = this.parts.persons();
            const map = new Map<string, Person>();
            if (part !== undefined) {
                for (const p of part.persons) {
                    const key = p.id.toUpperCase();
                    if (!map.has(key)) {
                        map.set(key, p);
                    }
                }
            }
            this.cachedPersonsByUpperId = map;
        }
        return this.cachedPersonsByUpperId.get(id.trim().toUpperCase());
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

    /** 按每个 `<t>` 的 `xml:space` 处理首尾 XML 空白，返回纯文本共享字符串数组（排除 `<rPh>` 东亚注音；不含 `sharedStrings.xml` 时为空数组）。 */
    sharedStrings(): readonly string[] {
        if (this.cachedSharedStringsPlain !== undefined) {
            return this.cachedSharedStringsPlain;
        }
        const sst = this.parts.sharedStrings();
        const plain = sst !== undefined ? sst.si.map(resolveRichTextValue) : [];
        this.cachedSharedStringsPlain = plain;
        return plain;
    }

    // ------------------------------------------------------------------
    // 内部按需加载与缓存实现
    // ------------------------------------------------------------------

    private resolveScopeTabIndex(sheet: string | FSheet): number | undefined {
        if (typeof sheet === 'string') {
            return this.allTabIndexByLowerName.get(normalizeName(sheet));
        }
        if (this.rawPackage.part(sheet.rawPart.path) !== sheet.rawPart) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Sheet ${JSON.stringify(sheet.name)} (${sheet.path}) does not belong to this workbook`,
                { path: sheet.path },
            );
        }
        return sheet.tabIndex;
    }

    private ensureTablesLoaded(): void {
        if (this.cachedTables !== undefined) {
            return;
        }
        const all: WorkbookTableMatch[] = [];
        const byLowerName = new Map<string, WorkbookTableMatch>();
        for (const ws of this.worksheets()) {
            for (const table of ws.parts.tables()) {
                const match: WorkbookTableMatch = { worksheet: ws, table };
                all.push(match);
                const displayKey = normalizeName(table.displayName);
                if (!byLowerName.has(displayKey)) {
                    byLowerName.set(displayKey, match);
                }
                if (table.name !== undefined) {
                    const nameKey = normalizeName(table.name);
                    if (!byLowerName.has(nameKey)) {
                        byLowerName.set(nameKey, match);
                    }
                }
            }
        }
        this.cachedTables = all;
        this.cachedTableByLowerName = byLowerName;
    }

    private loadTab(tabIndex: number): FSheet | undefined {
        const cached = this.tabCache[tabIndex];
        if (cached !== undefined) {
            return cached;
        }
        const entry = this.tabEntries[tabIndex];
        if (entry === undefined || entry.tab.kind === 'other') {
            return undefined;
        }
        if (entry.tab.kind === 'worksheet') {
            if (entry.part === undefined) {
                return undefined;
            }
            const parsed = this.store.load(entry.part, parseWorksheetPart);
            const ws = new FWorksheet(
                entry.tab.tabIndex,
                entry.tab.name,
                entry.tab.sheetId,
                entry.tab.state,
                parsed,
                this.styleLookup,
                this.date1904,
                () => this.sharedStrings(),
                () => this.parts.sharedStrings(),
                (id) => this.person(id),
                this.relLoader,
                (drawing) => this.relLoader.resolveChartExParts(drawing),
                () => this.parts.metadata(),
                this.richValueLookup,
            );
            this.tabCache[tabIndex] = ws;
            return ws;
        }
        if (entry.part === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(entry.rId);
            throw new XlsxError(
                'INVALID_CHARTSHEET',
                `Target part for chartsheet ${JSON.stringify(entry.tab.name)} (${targetPath ?? entry.relTarget}) is missing`,
                { path: targetPath ?? this.rawPart.path },
            );
        }
        const parsed = this.store.load(entry.part, parseChartsheetPart);
        const cs = new FChartsheet(
            entry.tab.tabIndex,
            entry.tab.name,
            entry.tab.sheetId,
            entry.tab.state,
            parsed,
            this.relLoader,
        );
        this.tabCache[tabIndex] = cs;
        return cs;
    }
}

/**
 * 同步打开 `.xlsx` / `.xlsm` / `.xltx` 字节流的便捷入口（等价于 `FWorkbook.open(bytes, options)`）。
 * @public
 */
export function openWorkbook(bytes: Uint8Array, options?: OpenWorkbookOptions): FWorkbook {
    return FWorkbook.open(bytes, options);
}
