import { DrawingMlError, parseChartPart, parseThemePart } from '@ooxml-inspector/drawingml';
import type { ChartPart, ThemePart } from '@ooxml-inspector/drawingml';
import { openPackage } from '@ooxml-inspector/opc';
import type { CoreProperties, OpenPackageOptions, Package, Part } from '@ooxml-inspector/opc';
import type { XmlDocument } from '@ooxml-inspector/xml';

import { OFFICE_REL_NS, OFFICE_REL_STRICT_NS, isOfficeRelType } from '../common/namespace.js';

const EXTENDED_PROPS_REL_TYPES = new Set([
    `${OFFICE_REL_NS}/extended-properties`,
    `${OFFICE_REL_STRICT_NS}/extendedProperties`,
]);
const CUSTOM_PROPS_REL_TYPES = new Set([
    `${OFFICE_REL_NS}/custom-properties`,
    `${OFFICE_REL_STRICT_NS}/customProperties`,
]);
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
import type { PersonsPart } from '../parts/persons/index.js';
import { parseSharedStringsPart } from '../parts/shared-strings/index.js';
import type { SharedStringsPart } from '../parts/shared-strings/index.js';
import { richTextToPlainText } from '../parts/shared/rich-text.js';
import { parseStylesPart } from '../parts/styles/index.js';
import type { StylesPart } from '../parts/styles/index.js';
import { parseWorkbookPart } from '../parts/workbook/index.js';
import type { SheetState, WorkbookPart } from '../parts/workbook/index.js';
import { Sheet } from './sheet.js';

interface SheetMeta {
    readonly name: string;
    readonly sheetId: number;
    readonly state: SheetState;
    readonly part: Part;
}

/**
 * 打开工作簿的可选配置。
 * @public
 */
export type OpenWorkbookOptions = OpenPackageOptions;

/**
 * 只读 SpreadsheetML 工作簿高层门面，内部编排忠实 Part Model。
 * @public
 */
export class Workbook {
    private readonly sheetMetas: readonly SheetMeta[];
    private readonly sheetIndexByName: ReadonlyMap<string, number>;
    private readonly sheetCache: Array<Sheet | undefined>;
    private cachedSheets: readonly Sheet[] | undefined;
    private sharedStringsLoaded = false;
    private cachedSharedStrings: SharedStringsPart | undefined;
    private cachedSharedStringsPlain: readonly string[] | undefined;
    private stylesLoaded = false;
    private cachedStyles: StylesPart | undefined;
    private metadataLoaded = false;
    private cachedMetadata: MetadataPart | undefined;
    private calcChainLoaded = false;
    private cachedCalcChain: CalcChainPart | undefined;
    private extendedPropertiesLoaded = false;
    private cachedExtendedProperties: ExtendedPropertiesPart | undefined;
    private customPropertiesLoaded = false;
    private cachedCustomProperties: CustomPropertiesPart | undefined;
    private cachedExternalLinks: readonly ExternalLinkPart[] | undefined;
    private cachedChartsheets: readonly ChartsheetPart[] | undefined;
    private personsLoaded = false;
    private cachedPersons: PersonsPart | undefined;
    private themeLoaded = false;
    private cachedTheme: ThemePart | undefined;
    private readonly drawingCacheByPath = new Map<string, DrawingPart>();
    private readonly chartCacheByPath = new Map<string, ChartPart>();

    /** 是否采用 1904 日期基准（`<workbookPr date1904="1"/>`，省略时默认为 `false`）。 */
    readonly date1904: boolean;
    /** 底层只读 OPC `Package`。 */
    readonly rawPackage: Package;
    /** `workbook.xml` 对应的底层 OPC `Part`。 */
    readonly rawPart: Part;
    /** 对应的忠实工作簿 Part Model。 */
    readonly part: WorkbookPart;

    private constructor(rawPackage: Package, part: WorkbookPart, sheetMetas: readonly SheetMeta[]) {
        this.rawPackage = rawPackage;
        this.rawPart = part.rawPart;
        this.part = part;
        this.date1904 = part.workbookPr?.date1904 ?? false;
        this.sheetMetas = sheetMetas;
        this.sheetCache = new Array<Sheet | undefined>(sheetMetas.length);

        const indexByName = new Map<string, number>();
        for (let i = 0; i < sheetMetas.length; i++) {
            const meta = sheetMetas[i];
            if (meta !== undefined) {
                indexByName.set(meta.name, i);
            }
        }
        this.sheetIndexByName = indexByName;
    }

    /** 同步读取并打开 `.xlsx` / `.xlsm` / `.xltx` 字节流。 */
    static open(bytes: Uint8Array, options?: OpenWorkbookOptions): Workbook {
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
        const sheetMetas: SheetMeta[] = [];

        for (const ref of workbookPart.sheets) {
            const rel = wbPart.relationship(ref.rId);
            if (rel === undefined) {
                throw new XlsxError(
                    'MISSING_SHEET_PART',
                    `Relationship ${JSON.stringify(ref.rId)} for sheet ${JSON.stringify(ref.name)} not found`,
                    { path: wbPart.path },
                );
            }

            // 仅将普通工作表（worksheet）纳入工作表清单，跳过 chartsheet / dialogsheet 等非普通表
            if (!isOfficeRelType(rel.type, 'worksheet')) {
                continue;
            }

            const sheetPart = wbPart.resolveRel(ref.rId);
            if (sheetPart === undefined) {
                const targetPath = wbPart.resolveRelTarget(ref.rId);
                throw new XlsxError(
                    'MISSING_SHEET_PART',
                    `Target part for sheet ${JSON.stringify(ref.name)} (${targetPath ?? rel.target}) is missing`,
                    { path: targetPath ?? wbPart.path },
                );
            }

            sheetMetas.push({
                name: ref.name,
                sheetId: ref.sheetId,
                state: ref.state ?? 'visible',
                part: sheetPart,
            });
        }

        return new Workbook(pkg, workbookPart, sheetMetas);
    }

    /** 首次调用时按需解析并缓存 `workbook.xml` 底层 `XmlDocument`。 */
    xmlDocument(): XmlDocument {
        return this.part.xmlDocument();
    }

    /** 按 `<sheets>` 文档顺序返回全部普通工作表。 */
    sheets(): readonly Sheet[] {
        if (this.cachedSheets === undefined) {
            const list: Sheet[] = [];
            for (let i = 0; i < this.sheetMetas.length; i++) {
                const sheet = this.getOrLoadSheet(i);
                if (sheet !== undefined) {
                    list.push(sheet);
                }
            }
            this.cachedSheets = list;
        }
        return this.cachedSheets;
    }

    /** 按工作表名称精确查找工作表。 */
    sheet(name: string): Sheet | undefined {
        const index = this.sheetIndexByName.get(name);
        return index !== undefined ? this.getOrLoadSheet(index) : undefined;
    }

    /** 按 0-based 位置索引获取工作表。 */
    sheetAt(index: number): Sheet | undefined {
        return index >= 0 && index < this.sheetMetas.length
            ? this.getOrLoadSheet(index)
            : undefined;
    }

    /** 按需流式解析并缓存 `sharedStrings.xml`（不含 `sharedStrings` 关系时返回 `undefined`）。 */
    sharedStringsPart(): SharedStringsPart | undefined {
        if (this.sharedStringsLoaded) {
            return this.cachedSharedStrings;
        }
        const sstRel = this.rawPart
            .relationships()
            .find((rel) => isOfficeRelType(rel.type, 'sharedStrings'));
        if (sstRel === undefined) {
            this.sharedStringsLoaded = true;
            return undefined;
        }
        const sstPart = this.rawPart.resolveRel(sstRel.id);
        if (sstPart === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(sstRel.id);
            throw new XlsxError(
                'INVALID_SHARED_STRINGS',
                `Target part for sharedStrings relationship ${JSON.stringify(sstRel.id)} (${targetPath ?? sstRel.target}) is missing`,
                { path: targetPath ?? this.rawPart.path },
            );
        }
        const parsed = parseSharedStringsPart(sstPart);
        this.cachedSharedStrings = parsed;
        this.sharedStringsLoaded = true;
        return parsed;
    }

    /** 便捷返回纯文本共享字符串数组（排除 `<rPh>` 东亚注音；不含 `sharedStrings.xml` 时为空数组）。 */
    sharedStrings(): readonly string[] {
        if (this.cachedSharedStringsPlain !== undefined) {
            return this.cachedSharedStringsPlain;
        }
        const sst = this.sharedStringsPart();
        const plain = sst !== undefined ? sst.si.map(richTextToPlainText) : [];
        this.cachedSharedStringsPlain = plain;
        return plain;
    }

    /** 按需流式解析并缓存 `styles.xml`（不含 `styles` 关系时返回 `undefined`）。 */
    stylesPart(): StylesPart | undefined {
        if (this.stylesLoaded) {
            return this.cachedStyles;
        }
        const stylesRels = this.rawPart
            .relationships()
            .filter((rel) => isOfficeRelType(rel.type, 'styles'));
        const [stylesRel] = stylesRels;
        if (stylesRel === undefined) {
            this.stylesLoaded = true;
            return undefined;
        }
        if (stylesRels.length > 1) {
            throw new XlsxError(
                'INVALID_STYLES',
                `Workbook contains multiple (${stylesRels.length}) styles relationships`,
                { path: this.rawPart.path },
            );
        }
        const part = this.rawPart.resolveRel(stylesRel.id);
        if (part === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(stylesRel.id);
            throw new XlsxError(
                'INVALID_STYLES',
                `Target part for styles relationship ${JSON.stringify(stylesRel.id)} (${targetPath ?? stylesRel.target}) is missing`,
                { path: targetPath ?? this.rawPart.path },
            );
        }
        const parsed = parseStylesPart(part);
        this.cachedStyles = parsed;
        this.stylesLoaded = true;
        return parsed;
    }

    /** 按需流式解析并缓存 `metadata.xml`（不含 `sheetMetadata` 关系时返回 `undefined`）。 */
    metadataPart(): MetadataPart | undefined {
        if (this.metadataLoaded) {
            return this.cachedMetadata;
        }
        const metaRels = this.rawPart
            .relationships()
            .filter((rel) => isOfficeRelType(rel.type, 'sheetMetadata'));
        const [metaRel] = metaRels;
        if (metaRel === undefined) {
            this.metadataLoaded = true;
            return undefined;
        }
        if (metaRels.length > 1) {
            throw new XlsxError(
                'INVALID_METADATA',
                `Workbook contains multiple (${metaRels.length}) sheetMetadata relationships`,
                { path: this.rawPart.path },
            );
        }
        const part = this.rawPart.resolveRel(metaRel.id);
        if (part === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(metaRel.id);
            throw new XlsxError(
                'INVALID_METADATA',
                `Target part for sheetMetadata relationship ${JSON.stringify(metaRel.id)} (${targetPath ?? metaRel.target}) is missing`,
                { path: targetPath ?? this.rawPart.path },
            );
        }
        const parsed = parseMetadataPart(part);
        this.cachedMetadata = parsed;
        this.metadataLoaded = true;
        return parsed;
    }

    /** 按需流式解析并缓存包级核心属性（`docProps/core.xml`；不含 `core-properties` 关系时返回 `undefined`）。 */
    coreProperties(): CoreProperties | undefined {
        return this.rawPackage.coreProperties();
    }

    /** 按需流式解析并缓存包级扩展属性（`docProps/app.xml`；不含 `extended-properties` 关系时返回 `undefined`）。 */
    extendedPropertiesPart(): ExtendedPropertiesPart | undefined {
        if (this.extendedPropertiesLoaded) {
            return this.cachedExtendedProperties;
        }
        const rels = this.rawPackage
            .relationships()
            .filter((rel) => EXTENDED_PROPS_REL_TYPES.has(rel.type));
        const [rel] = rels;
        if (rel === undefined) {
            this.extendedPropertiesLoaded = true;
            return undefined;
        }
        if (rels.length > 1) {
            throw new XlsxError(
                'INVALID_EXTENDED_PROPERTIES',
                `Package contains multiple (${rels.length}) extended-properties relationships`,
            );
        }
        const part = this.rawPackage.resolveRel(rel.id);
        if (part === undefined) {
            const targetPath = this.rawPackage.resolveRelTarget(rel.id);
            throw new XlsxError(
                'INVALID_EXTENDED_PROPERTIES',
                `Target part for extended-properties relationship ${JSON.stringify(rel.id)} (${targetPath ?? rel.target}) is missing`,
                targetPath !== undefined ? { path: targetPath } : undefined,
            );
        }
        const parsed = parseExtendedPropertiesPart(part);
        this.cachedExtendedProperties = parsed;
        this.extendedPropertiesLoaded = true;
        return parsed;
    }

    /** 按需流式解析并缓存包级自定义属性（`docProps/custom.xml`；不含 `custom-properties` 关系时返回 `undefined`）。 */
    customPropertiesPart(): CustomPropertiesPart | undefined {
        if (this.customPropertiesLoaded) {
            return this.cachedCustomProperties;
        }
        const rels = this.rawPackage
            .relationships()
            .filter((rel) => CUSTOM_PROPS_REL_TYPES.has(rel.type));
        const [rel] = rels;
        if (rel === undefined) {
            this.customPropertiesLoaded = true;
            return undefined;
        }
        if (rels.length > 1) {
            throw new XlsxError(
                'INVALID_CUSTOM_PROPERTIES',
                `Package contains multiple (${rels.length}) custom-properties relationships`,
            );
        }
        const part = this.rawPackage.resolveRel(rel.id);
        if (part === undefined) {
            const targetPath = this.rawPackage.resolveRelTarget(rel.id);
            throw new XlsxError(
                'INVALID_CUSTOM_PROPERTIES',
                `Target part for custom-properties relationship ${JSON.stringify(rel.id)} (${targetPath ?? rel.target}) is missing`,
                targetPath !== undefined ? { path: targetPath } : undefined,
            );
        }
        const parsed = parseCustomPropertiesPart(part);
        this.cachedCustomProperties = parsed;
        this.customPropertiesLoaded = true;
        return parsed;
    }

    /** 按 `<sheets>` 顺序按需流式解析并缓存全部图表工作表 Part（`xl/chartsheets/sheet*.xml`）。 */
    chartsheetParts(): readonly ChartsheetPart[] {
        if (this.cachedChartsheets !== undefined) {
            return this.cachedChartsheets;
        }
        const parts: ChartsheetPart[] = [];
        const byPath = new Map<string, ChartsheetPart>();
        for (const ref of this.part.sheets) {
            const rel = this.rawPart.relationship(ref.rId);
            if (rel === undefined || !isOfficeRelType(rel.type, 'chartsheet')) {
                continue;
            }
            const csPart = this.rawPart.resolveRel(ref.rId);
            if (csPart === undefined) {
                const targetPath = this.rawPart.resolveRelTarget(ref.rId);
                throw new XlsxError(
                    'INVALID_CHARTSHEET',
                    `Target part for chartsheet ${JSON.stringify(ref.name)} (${targetPath ?? rel.target}) is missing`,
                    { path: targetPath ?? this.rawPart.path },
                );
            }
            let parsed = byPath.get(csPart.path);
            if (parsed === undefined) {
                parsed = parseChartsheetPart(csPart);
                byPath.set(csPart.path, parsed);
            }
            parts.push(parsed);
        }
        this.cachedChartsheets = parts;
        return parts;
    }

    /** 按需流式解析并缓存图表工作表关联的绘图 Part（`xl/drawings/drawing*.xml`）。 */
    chartsheetDrawingPart(chartsheet: ChartsheetPart): DrawingPart {
        if (this.rawPackage.part(chartsheet.rawPart.path) !== chartsheet.rawPart) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Chartsheet part ${chartsheet.path} does not belong to this workbook`,
                { path: chartsheet.path },
            );
        }
        const ref = chartsheet.drawing;
        const rel = chartsheet.rawPart.relationship(ref.rId);
        if (rel === undefined || !isOfficeRelType(rel.type, 'drawing')) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Drawing relationship ${JSON.stringify(ref.rId)} not found or has unexpected type in ${chartsheet.path}`,
                { path: chartsheet.path },
            );
        }
        const target = chartsheet.rawPart.resolveRel(ref.rId);
        if (target === undefined) {
            const targetPath = chartsheet.rawPart.resolveRelTarget(ref.rId);
            throw new XlsxError(
                'INVALID_DRAWING',
                `Target part for drawing relationship ${JSON.stringify(ref.rId)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? chartsheet.path },
            );
        }
        let parsed = this.drawingCacheByPath.get(target.path);
        if (parsed === undefined) {
            parsed = parseDrawingPart(target);
            this.drawingCacheByPath.set(target.path, parsed);
        }
        return parsed;
    }

    /** 按绘图锚点文档顺序（含组合形状内嵌套图表）按需流式解析并缓存关联的全部图表 Part（`xl/charts/chart*.xml`）。 */
    drawingChartParts(drawing: DrawingPart): readonly ChartPart[] {
        if (this.rawPackage.part(drawing.rawPart.path) !== drawing.rawPart) {
            throw new XlsxError(
                'INVALID_DRAWING',
                `Drawing part ${drawing.path} does not belong to this workbook`,
                { path: drawing.path },
            );
        }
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

    /** 按 `<externalReferences>` 顺序按需流式解析并缓存全部外部链接 Part（`xl/externalLinks/externalLink*.xml`）。 */
    externalLinkParts(): readonly ExternalLinkPart[] {
        if (this.cachedExternalLinks !== undefined) {
            return this.cachedExternalLinks;
        }
        const parts: ExternalLinkPart[] = [];
        const byPath = new Map<string, ExternalLinkPart>();
        for (const ref of this.part.externalReferences) {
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

    /** 按需流式解析并缓存工作簿主题（`xl/theme/theme*.xml`；不含 `theme` 关系时返回 `undefined`）。 */
    themePart(): ThemePart | undefined {
        if (this.themeLoaded) {
            return this.cachedTheme;
        }
        const rels = this.rawPart
            .relationships()
            .filter((rel) => isOfficeRelType(rel.type, 'theme'));
        const [rel] = rels;
        if (rel === undefined) {
            this.themeLoaded = true;
            return undefined;
        }
        if (rels.length > 1) {
            throw new DrawingMlError(
                'INVALID_THEME',
                `Workbook contains multiple (${rels.length}) theme relationships`,
                { path: this.rawPart.path },
            );
        }
        const part = this.rawPart.resolveRel(rel.id);
        if (part === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(rel.id);
            throw new DrawingMlError(
                'INVALID_THEME',
                `Target part for theme relationship ${JSON.stringify(rel.id)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? this.rawPart.path },
            );
        }
        const parsed = parseThemePart(part);
        this.cachedTheme = parsed;
        this.themeLoaded = true;
        return parsed;
    }

    /** 按需流式解析并缓存人员目录（`xl/persons/person.xml`；不含 `person` 关系时返回 `undefined`）。 */
    personsPart(): PersonsPart | undefined {
        if (this.personsLoaded) {
            return this.cachedPersons;
        }
        const rels = this.rawPart.relationships().filter((rel) => rel.type === PERSON_REL_TYPE);
        const [rel] = rels;
        if (rel === undefined) {
            this.personsLoaded = true;
            return undefined;
        }
        if (rels.length > 1) {
            throw new XlsxError(
                'INVALID_PERSONS',
                `Workbook contains multiple (${rels.length}) person relationships`,
                { path: this.rawPart.path },
            );
        }
        const part = this.rawPart.resolveRel(rel.id);
        if (part === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(rel.id);
            throw new XlsxError(
                'INVALID_PERSONS',
                `Target part for person relationship ${JSON.stringify(rel.id)} (${targetPath ?? rel.target}) is missing`,
                { path: targetPath ?? this.rawPart.path },
            );
        }
        const parsed = parsePersonsPart(part);
        this.cachedPersons = parsed;
        this.personsLoaded = true;
        return parsed;
    }

    /** 按需流式解析并缓存 `calcChain.xml`（不含 `calcChain` 关系时返回 `undefined`）。 */
    calcChainPart(): CalcChainPart | undefined {
        if (this.calcChainLoaded) {
            return this.cachedCalcChain;
        }
        const ccRels = this.rawPart
            .relationships()
            .filter((rel) => isOfficeRelType(rel.type, 'calcChain'));
        const [ccRel] = ccRels;
        if (ccRel === undefined) {
            this.calcChainLoaded = true;
            return undefined;
        }
        if (ccRels.length > 1) {
            throw new XlsxError(
                'INVALID_CALC_CHAIN',
                `Workbook contains multiple (${ccRels.length}) calcChain relationships`,
                { path: this.rawPart.path },
            );
        }
        const part = this.rawPart.resolveRel(ccRel.id);
        if (part === undefined) {
            const targetPath = this.rawPart.resolveRelTarget(ccRel.id);
            throw new XlsxError(
                'INVALID_CALC_CHAIN',
                `Target part for calcChain relationship ${JSON.stringify(ccRel.id)} (${targetPath ?? ccRel.target}) is missing`,
                { path: targetPath ?? this.rawPart.path },
            );
        }
        const parsed = parseCalcChainPart(part);
        this.cachedCalcChain = parsed;
        this.calcChainLoaded = true;
        return parsed;
    }

    private getOrLoadSheet(index: number): Sheet | undefined {
        const cached = this.sheetCache[index];
        if (cached !== undefined) {
            return cached;
        }
        const meta = this.sheetMetas[index];
        if (meta === undefined) {
            return undefined;
        }
        const sheet = new Sheet(
            meta.name,
            meta.sheetId,
            meta.state,
            meta.part,
            () => this.sharedStrings(),
            (drawing) => this.drawingChartParts(drawing),
        );
        this.sheetCache[index] = sheet;
        return sheet;
    }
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
 * 同步打开 `.xlsx` / `.xlsm` / `.xltx` 字节流的便捷入口（等价于 `Workbook.open(bytes, options)`）。
 * @public
 */
export function openWorkbook(bytes: Uint8Array, options?: OpenWorkbookOptions): Workbook {
    return Workbook.open(bytes, options);
}
