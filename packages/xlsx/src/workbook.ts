import { openPackage } from '@ooxml-inspector/opc';
import type { OpenPackageOptions, Package, Part } from '@ooxml-inspector/opc';
import { XmlDocument } from '@ooxml-inspector/xml';

import {
    getRelAttr,
    isOfficeRelType,
    isSpreadsheetNode,
    spreadsheetChild,
} from './common/namespace.js';
import { parsePositiveInt, parseXmlBoolean } from './common/xml-attr.js';
import { XlsxError } from './errors.js';
import { parseSharedStrings } from './features/shared-strings/index.js';
import { Sheet } from './sheet.js';
import type { SheetState } from './sheet.js';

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
 * 只读 SpreadsheetML 工作簿模型，内部组合 `@ooxml-inspector/opc` 与 `@ooxml-inspector/xml`。
 * @public
 */
export class Workbook {
    private readonly sheetMetas: readonly SheetMeta[];
    private readonly sheetIndexByName: ReadonlyMap<string, number>;
    private readonly sheetCache: Array<Sheet | undefined>;
    private cachedSheets: readonly Sheet[] | undefined;
    private readonly _sharedStrings: readonly string[];

    /** 是否采用 1904 日期基准（`<workbookPr date1904="1"/>`）。 */
    readonly date1904: boolean;
    /** 底层只读 OPC `Package`。 */
    readonly rawPackage: Package;
    /** `workbook.xml` 的底层 `XmlDocument`。 */
    readonly rawXml: XmlDocument;

    private constructor(
        date1904: boolean,
        rawPackage: Package,
        rawXml: XmlDocument,
        sheetMetas: readonly SheetMeta[],
        sharedStrings: readonly string[],
    ) {
        this.date1904 = date1904;
        this.rawPackage = rawPackage;
        this.rawXml = rawXml;
        this.sheetMetas = sheetMetas;
        this.sheetCache = new Array<Sheet | undefined>(sheetMetas.length);
        this._sharedStrings = sharedStrings;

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

        const wbDoc = XmlDocument.parseBytes(wbPart.bytes());
        if (!isSpreadsheetNode(wbDoc.root, 'workbook')) {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Expected root element <workbook> in ${wbPart.path}, got <${wbDoc.root.name}>`,
                { path: wbPart.path },
            );
        }

        const workbookPr = spreadsheetChild(wbDoc.root, 'workbookPr');
        const date1904 = parseOptionalBoolean(
            workbookPr?.attr('date1904'),
            'date1904',
            wbPart.path,
        );

        const sstRel = wbPart
            .relationships()
            .find((rel) => isOfficeRelType(rel.type, 'sharedStrings'));
        const sstPart = sstRel !== undefined ? wbPart.resolveRel(sstRel.id) : undefined;
        const sharedStrings =
            sstPart !== undefined ? parseSharedStrings(sstPart.bytes(), sstPart.path) : [];

        const sheetsNode = spreadsheetChild(wbDoc.root, 'sheets');
        const sheetMetas: SheetMeta[] = [];

        if (sheetsNode !== undefined) {
            sheetsNode.forEachChild((sheetNode) => {
                if (!isSpreadsheetNode(sheetNode, 'sheet')) {
                    return;
                }
                const name = sheetNode.attr('name');
                const rawSheetId = sheetNode.attr('sheetId');
                const rId = getRelAttr(sheetNode, 'id');

                if (!name || !rawSheetId || !rId) {
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        '<sheet> requires non-empty name, sheetId, and r:id attributes',
                        { path: wbPart.path },
                    );
                }

                const sheetId = parsePositiveInt(rawSheetId);
                if (sheetId === undefined) {
                    throw new XlsxError(
                        'INVALID_WORKBOOK',
                        `Invalid sheetId ${JSON.stringify(rawSheetId)} for sheet ${JSON.stringify(name)}`,
                        { path: wbPart.path },
                    );
                }

                const state = parseSheetState(sheetNode.attr('state'), name, wbPart.path);
                const rel = wbPart.relationship(rId);
                if (rel === undefined) {
                    throw new XlsxError(
                        'MISSING_SHEET_PART',
                        `Relationship ${JSON.stringify(rId)} for sheet ${JSON.stringify(name)} not found`,
                        { path: wbPart.path },
                    );
                }

                // 仅将普通工作表（worksheet）纳入工作表清单，跳过 chartsheet / dialogsheet 等非普通表。
                if (!isOfficeRelType(rel.type, 'worksheet')) {
                    return;
                }

                const sheetPart = wbPart.resolveRel(rId);
                if (sheetPart === undefined) {
                    const targetPath = wbPart.resolveRelTarget(rId);
                    throw new XlsxError(
                        'MISSING_SHEET_PART',
                        `Target part for sheet ${JSON.stringify(name)} (${targetPath ?? rel.target}) is missing`,
                        { path: targetPath ?? wbPart.path },
                    );
                }

                sheetMetas.push({ name, sheetId, state, part: sheetPart });
            });
        }

        return new Workbook(date1904, pkg, wbDoc, sheetMetas, sharedStrings);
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

    /** 返回解析后的共享字符串表（不含 `sharedStrings.xml` 时为空数组）。 */
    sharedStrings(): readonly string[] {
        return this._sharedStrings;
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
            this._sharedStrings,
        );
        this.sheetCache[index] = sheet;
        return sheet;
    }
}

/**
 * 同步打开 `.xlsx` / `.xlsm` / `.xltx` 字节流的便捷入口（等价于 `Workbook.open(bytes, options)`）。
 * @public
 */
export function openWorkbook(bytes: Uint8Array, options?: OpenWorkbookOptions): Workbook {
    return Workbook.open(bytes, options);
}

function parseOptionalBoolean(raw: string | undefined, attrName: string, path: string): boolean {
    if (raw === undefined) {
        return false;
    }
    const parsed = parseXmlBoolean(raw);
    if (parsed !== undefined) {
        return parsed;
    }
    throw new XlsxError(
        'INVALID_WORKBOOK',
        `Invalid boolean value ${JSON.stringify(raw)} for ${attrName}`,
        { path },
    );
}

function parseSheetState(raw: string | undefined, sheetName: string, path: string): SheetState {
    if (raw === undefined || raw === 'visible') {
        return 'visible';
    }
    if (raw === 'hidden' || raw === 'veryHidden') {
        return raw;
    }
    throw new XlsxError(
        'INVALID_WORKBOOK',
        `Invalid sheet state ${JSON.stringify(raw)} for sheet ${JSON.stringify(sheetName)}`,
        { path },
    );
}
