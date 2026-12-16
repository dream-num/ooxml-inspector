import { DrawingMlError, parseChartPart, parseThemePart } from '@ooxml-inspector/drawingml';
import type { ChartPart, ThemePart } from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import type { CoreProperties, OpenPackageOptions, Package, Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS, isOfficeRelType } from '../common/namespace.js';
import { XlsxError } from '../errors.js';
import { parseCalcChainPart } from '../parts/calc-chain/index.js';
import type { CalcChainPart } from '../parts/calc-chain/index.js';
import { parseChartsheetPart } from '../parts/chartsheet/index.js';
import type { ChartsheetPart } from '../parts/chartsheet/index.js';
import {
    parseCustomPropertiesPart,
    parseExtendedPropertiesPart,
} from '../parts/doc-props/index.js';
import type { CustomPropertiesPart, ExtendedPropertiesPart } from '../parts/doc-props/index.js';
import { parseDrawingPart } from '../parts/drawing/index.js';
import type { DrawingObject, DrawingPart } from '../parts/drawing/index.js';
import { parseExternalLinkPart } from '../parts/external-links/index.js';
import type { ExternalLinkPart } from '../parts/external-links/index.js';
import { parseMetadataPart } from '../parts/metadata/index.js';
import type { MetadataPart } from '../parts/metadata/index.js';
import { PERSON_REL_TYPE, parsePersonsPart } from '../parts/persons/index.js';
import type { Person, PersonsPart } from '../parts/persons/index.js';
import { parseSharedStringsPart } from '../parts/shared-strings/index.js';
import type { SharedStringsPart } from '../parts/shared-strings/index.js';
import { richTextToPlainText } from '../parts/shared/rich-text.js';
import { parseStylesPart } from '../parts/styles/index.js';
import type { StylesPart } from '../parts/styles/index.js';
import type { TablePart } from '../parts/table/index.js';
import { parseWorkbookPart } from '../parts/workbook/index.js';
import type { DefinedName, SheetState, WorkbookPart } from '../parts/workbook/index.js';
import { parseWorksheetPart } from '../parts/worksheet/index.js';
import type { WorksheetPart } from '../parts/worksheet/index.js';
import { FChartsheet } from './chartsheet.js';
import { createLazySingleRelPart } from './lazy-rel-part.js';
import { FWorksheet } from './worksheet.js';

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
 * 工作簿 `<sheets>` 页签种类分类。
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
    /** 按需流式解析并缓存 `xl/sharedStrings.xml`（不含 `sharedStrings` 关系时返回 `undefined`）。 */
    sharedStrings(): SharedStringsPart | undefined;
    /** 按需流式解析并缓存 `xl/styles.xml`（不含 `styles` 关系时返回 `undefined`）。 */
    styles(): StylesPart | undefined;
    /** 按需流式解析并缓存 `xl/theme/theme*.xml`（不含 `theme` 关系时返回 `undefined`）。 */
    theme(): ThemePart | undefined;
    /** 按需流式解析并缓存 `xl/metadata.xml`（不含 `sheetMetadata` 关系时返回 `undefined`）。 */
    metadata(): MetadataPart | undefined;
    /** 按需流式解析并缓存 `xl/calcChain.xml`（不含 `calcChain` 关系时返回 `undefined`）。 */
    calcChain(): CalcChainPart | undefined;
    /** 按需流式解析并缓存 `docProps/core.xml`（不含 `core-properties` 关系时返回 `undefined`）。 */
    coreProperties(): CoreProperties | undefined;
    /** 按需流式解析并缓存 `docProps/app.xml`（不含 `extended-properties` 关系时返回 `undefined`）。 */
    extendedProperties(): ExtendedPropertiesPart | undefined;
    /** 按需流式解析并缓存 `docProps/custom.xml`（不含 `custom-properties` 关系时返回 `undefined`）。 */
    customProperties(): CustomPropertiesPart | undefined;
    /** 按 `<externalReferences>` 顺序按需流式解析并缓存全部 `xl/externalLinks/externalLink*.xml`。 */
    externalLinks(): readonly ExternalLinkPart[];
    /** 按需流式解析并缓存 `xl/persons/person.xml`（不含 `person` 关系时返回 `undefined`）。 */
    persons(): PersonsPart | undefined;
}

interface TabEntry {
    readonly tab: WorkbookTab;
    readonly rId: string;
    readonly part: Part | undefined;
    readonly relTarget: string;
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
    private cachedExternalLinks: readonly ExternalLinkPart[] | undefined;
    private cachedPersonsByUpperId: ReadonlyMap<string, Person> | undefined;
    private cachedTables: readonly WorkbookTableMatch[] | undefined;
    private cachedTableByLowerName: ReadonlyMap<string, WorkbookTableMatch> | undefined;
    private readonly worksheetPartCacheByPath = new Map<string, WorksheetPart>();
    private readonly chartsheetPartCacheByPath = new Map<string, ChartsheetPart>();
    private readonly drawingCacheByPath = new Map<string, DrawingPart>();
    private readonly chartCacheByPath = new Map<string, ChartPart>();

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

        this.parts = {
            workbook: part,
            sharedStrings: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'sharedStrings',
                match: (rel) => isOfficeRelType(rel.type, 'sharedStrings'),
                parse: parseSharedStringsPart,
                errorCode: 'INVALID_SHARED_STRINGS',
            }),
            styles: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'styles',
                match: (rel) => isOfficeRelType(rel.type, 'styles'),
                parse: parseStylesPart,
                errorCode: 'INVALID_STYLES',
            }),
            theme: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'theme',
                match: (rel) => isOfficeRelType(rel.type, 'theme'),
                parse: parseThemePart,
                createError: (message, path) =>
                    new DrawingMlError(
                        'INVALID_THEME',
                        message,
                        path !== undefined ? { path } : undefined,
                    ),
            }),
            metadata: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'sheetMetadata',
                match: (rel) => isOfficeRelType(rel.type, 'sheetMetadata'),
                parse: parseMetadataPart,
                errorCode: 'INVALID_METADATA',
            }),
            calcChain: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'calcChain',
                match: (rel) => isOfficeRelType(rel.type, 'calcChain'),
                parse: parseCalcChainPart,
                errorCode: 'INVALID_CALC_CHAIN',
            }),
            coreProperties: () => this.rawPackage.coreProperties(),
            extendedProperties: createLazySingleRelPart({
                source: this.rawPackage,
                ownerLabel: 'Package',
                relLabel: 'extended-properties',
                match: (rel) => EXTENDED_PROPS_REL_TYPES.has(rel.type),
                parse: parseExtendedPropertiesPart,
                errorCode: 'INVALID_EXTENDED_PROPERTIES',
            }),
            customProperties: createLazySingleRelPart({
                source: this.rawPackage,
                ownerLabel: 'Package',
                relLabel: 'custom-properties',
                match: (rel) => CUSTOM_PROPS_REL_TYPES.has(rel.type),
                parse: parseCustomPropertiesPart,
                errorCode: 'INVALID_CUSTOM_PROPERTIES',
            }),
            externalLinks: () => this.loadExternalLinkParts(),
            persons: createLazySingleRelPart({
                source: this.rawPart,
                ownerLabel: 'Workbook',
                relLabel: 'person',
                match: (rel) => rel.type === PERSON_REL_TYPE,
                parse: parsePersonsPart,
                errorCode: 'INVALID_PERSONS',
            }),
        };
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
            const rel = wbPart.relationship(ref.rId);
            if (rel === undefined) {
                throw new XlsxError(
                    'MISSING_SHEET_PART',
                    `Relationship ${JSON.stringify(ref.rId)} for sheet ${JSON.stringify(ref.name)} not found`,
                    { path: wbPart.path },
                );
            }

            let kind: WorkbookTabKind = 'other';
            let resolvedPart: Part | undefined;
            if (isOfficeRelType(rel.type, 'worksheet')) {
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
            } else if (isOfficeRelType(rel.type, 'chartsheet')) {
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
                relTarget: rel.target,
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

    /** 便捷返回纯文本共享字符串数组（排除 `<rPh>` 东亚注音；不含 `sharedStrings.xml` 时为空数组）。 */
    sharedStrings(): readonly string[] {
        if (this.cachedSharedStringsPlain !== undefined) {
            return this.cachedSharedStringsPlain;
        }
        const sst = this.parts.sharedStrings();
        const plain = sst !== undefined ? sst.si.map(richTextToPlainText) : [];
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
            let parsed = this.worksheetPartCacheByPath.get(entry.part.path);
            if (parsed === undefined) {
                parsed = parseWorksheetPart(entry.part);
                this.worksheetPartCacheByPath.set(entry.part.path, parsed);
            }
            const ws = new FWorksheet(
                entry.tab.tabIndex,
                entry.tab.name,
                entry.tab.sheetId,
                entry.tab.state,
                parsed,
                () => this.sharedStrings(),
                () => this.parts.sharedStrings(),
                (id) => this.person(id),
                (ownerRawPart, rId) => this.resolveDrawingForPart(ownerRawPart, rId),
                (drawing) => this.resolveChartsForDrawing(drawing),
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
        let parsed = this.chartsheetPartCacheByPath.get(entry.part.path);
        if (parsed === undefined) {
            parsed = parseChartsheetPart(entry.part);
            this.chartsheetPartCacheByPath.set(entry.part.path, parsed);
        }
        const cs = new FChartsheet(
            entry.tab.tabIndex,
            entry.tab.name,
            entry.tab.sheetId,
            entry.tab.state,
            parsed,
            (ownerRawPart, rId) => this.resolveDrawingForPart(ownerRawPart, rId),
            (drawing) => this.resolveChartsForDrawing(drawing),
        );
        this.tabCache[tabIndex] = cs;
        return cs;
    }

    private resolveDrawingForPart(ownerRawPart: Part, rId: string): DrawingPart {
        const rel = ownerRawPart.relationship(rId);
        if (rel === undefined || !isOfficeRelType(rel.type, 'drawing')) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Drawing relationship ${JSON.stringify(rId)} not found or has unexpected type in ${ownerRawPart.path}`,
                { path: ownerRawPart.path },
            );
        }
        const target = ownerRawPart.resolveRel(rId);
        if (target === undefined) {
            const targetPath = ownerRawPart.resolveRelTarget(rId);
            throw new XlsxError(
                'INVALID_DRAWING',
                `Target part for drawing relationship ${JSON.stringify(rId)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? ownerRawPart.path },
            );
        }
        let parsed = this.drawingCacheByPath.get(target.path);
        if (parsed === undefined) {
            parsed = parseDrawingPart(target);
            this.drawingCacheByPath.set(target.path, parsed);
        }
        return parsed;
    }

    private resolveChartsForDrawing(drawing: DrawingPart): readonly ChartPart[] {
        const chartRIds: string[] = [];
        for (const anchor of drawing.anchors) {
            if (anchor.object !== undefined) {
                collectChartRIds(anchor.object, chartRIds);
            }
        }
        const charts: ChartPart[] = [];
        for (const rId of chartRIds) {
            const rel = drawing.rawPart.relationship(rId);
            if (rel === undefined || !isOfficeRelType(rel.type, 'chart')) {
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Chart relationship ${JSON.stringify(rId)} not found or has unexpected type in ${drawing.path}`,
                    { path: drawing.path },
                );
            }
            const target = drawing.rawPart.resolveRel(rId);
            if (target === undefined) {
                const targetPath = drawing.rawPart.resolveRelTarget(rId);
                throw new DrawingMlError(
                    'INVALID_CHART',
                    `Target part for chart relationship ${JSON.stringify(rId)} (${targetPath ?? rel.target}) is missing`,
                    { path: targetPath ?? drawing.path },
                );
            }
            let parsed = this.chartCacheByPath.get(target.path);
            if (parsed === undefined) {
                parsed = parseChartPart(target);
                this.chartCacheByPath.set(target.path, parsed);
            }
            charts.push(parsed);
        }
        return charts;
    }

    private loadExternalLinkParts(): readonly ExternalLinkPart[] {
        if (this.cachedExternalLinks !== undefined) {
            return this.cachedExternalLinks;
        }
        const parts: ExternalLinkPart[] = [];
        const byPath = new Map<string, ExternalLinkPart>();
        for (const ref of this.parts.workbook.externalReferences) {
            const rel = this.rawPart.relationship(ref.rId);
            if (rel === undefined) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Relationship ${JSON.stringify(ref.rId)} for externalReference not found`,
                    { path: this.rawPart.path },
                );
            }
            if (!isOfficeRelType(rel.type, 'externalLink')) {
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Relationship ${JSON.stringify(ref.rId)} has unexpected type ${JSON.stringify(rel.type)} (expected externalLink)`,
                    { path: this.rawPart.path },
                );
            }
            const extPart = this.rawPart.resolveRel(ref.rId);
            if (extPart === undefined) {
                const targetPath = this.rawPart.resolveRelTarget(ref.rId);
                throw new XlsxError(
                    'INVALID_EXTERNAL_LINK',
                    `Target part for externalLink relationship ${JSON.stringify(ref.rId)} (${targetPath ?? rel.target}) is missing`,
                    { path: targetPath ?? this.rawPart.path },
                );
            }
            let parsed = byPath.get(extPart.path);
            if (parsed === undefined) {
                parsed = parseExternalLinkPart(extPart);
                byPath.set(extPart.path, parsed);
            }
            parts.push(parsed);
        }
        this.cachedExternalLinks = parts;
        return parts;
    }
}

function normalizeName(name: string): string {
    return name.toLowerCase().toUpperCase();
}

function collectChartRIds(obj: DrawingObject, out: string[]): void {
    if (obj.type === 'graphicFrame' && obj.graphic.chartRId !== undefined) {
        out.push(obj.graphic.chartRId);
    } else if (obj.type === 'grpSp') {
        for (const child of obj.children) {
            collectChartRIds(child, out);
        }
    }
}

/**
 * 同步打开 `.xlsx` / `.xlsm` / `.xltx` 字节流的便捷入口（等价于 `FWorkbook.open(bytes, options)`）。
 * @public
 */
export function openWorkbook(bytes: Uint8Array, options?: OpenWorkbookOptions): FWorkbook {
    return FWorkbook.open(bytes, options);
}
