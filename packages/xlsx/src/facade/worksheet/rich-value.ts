import type { Part } from '@ooxml-inspector/opc';
import { isOfficeRelType } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlToken } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import type { RichValue, RichValueKey, RichValueStructure } from '../../parts/rich-values/model.js';
import type { WorkbookParts } from '../workbook/index.js';
import { requireRichValuePart } from '../workbook/rich-values.js';
import { futureMetadataBlocks } from './metadata.js';

const IMAGE_KEY = '_rvRel:LocalImageIdentifier';

/**
 * 富值结构键的有效类型（[MS-XLSX] §2.7.35）。
 * @public
 */
export type RichValueKeyType = NonNullable<RichValueKey['t']>;

/**
 * 结构键与同位置的富值属性。
 * @public
 */
export interface FRichValueProperty {
    /** 结构键名，保留原始大小写。 */
    readonly name: string;
    /** 省略 k.t 时补为 d。 */
    readonly keyType: RichValueKeyType;
    /** 对应 rv.v 的 ST_Xstring 解码结果，不按键类型转换。 */
    readonly rawValue: string;
}

/**
 * 富值回退声明（[MS-XLSX] §2.7.34）。
 * @public
 */
export interface FRichValueFallback {
    /** 省略 fb.t 时补为 n。 */
    readonly type: NonNullable<NonNullable<RichValue['fb']>['t']>;
    /** fb 的文本原文。 */
    readonly value: string;
}

/**
 * 单元格富值。仅在调用 imagePart() 时检查本地图片标识及其关系。
 * @public
 */
export class FRichValue {
    /** 富值在 rdrichvalue.xml 中的零基索引，来自 xlrd:rvb/@i。 */
    readonly index: number;
    /** 结构类型名，如 _localImage、_error。 */
    readonly typeName: string;
    /** 未声明 fb 时为 undefined。 */
    readonly fallback: FRichValueFallback | undefined;
    /** 按结构键的声明顺序排列的属性。 */
    readonly properties: readonly FRichValueProperty[];
    /** 原始富值记录。 */
    readonly partModel: RichValue;
    /** 原始富值结构，保留键类型的省略状态。 */
    readonly structurePartModel: RichValueStructure;

    /** @internal */
    constructor(
        index: number,
        value: RichValue,
        structure: RichValueStructure,
        private readonly dataPath: string,
        private readonly structurePath: string,
        private readonly getRels: WorkbookParts['richValueRels'],
    ) {
        if (value.v.length !== structure.k.length) {
            throw new XlsxError(
                'INVALID_RICH_VALUE',
                `Rich value ${index} has ${value.v.length} values but structure ${value.s} has ${structure.k.length} keys`,
                { path: dataPath },
            );
        }
        this.index = index;
        this.partModel = value;
        this.structurePartModel = structure;
        this.typeName = structure.t;
        this.fallback = value.fb && { type: value.fb.t ?? 'n', value: value.fb.value };
        this.properties = structure.k.map((key, i) => ({
            name: key.n,
            keyType: key.t ?? 'd',
            rawValue: value.v[i] as string,
        }));
    }

    /** 优先精确匹配键名，未命中时忽略大小写返回首个匹配项。 */
    property(name: string): FRichValueProperty | undefined {
        const exact = this.properties.find((p) => p.name === name);
        if (exact) return exact;
        const lower = name.toLowerCase();
        return this.properties.find((p) => p.name.toLowerCase() === lower);
    }

    /**
     * 按需经 richValueRel.xml 解引用内部图片 Part。非 _localImage 富值返回 undefined。
     * 图片标识键名必须精确匹配且显式声明为 i，标识或关系无效时抛出 INVALID_RICH_VALUE。
     */
    imagePart(): Part | undefined {
        if (this.typeName !== '_localImage') return undefined;
        const keys = this.structurePartModel.k;
        const pos = keys.findIndex((key) => key.n === IMAGE_KEY);
        const raw = this.partModel.v[pos];
        if (keys[pos]?.t !== 'i' || raw === undefined) {
            throw new XlsxError(
                'INVALID_RICH_VALUE',
                `Expected integer key ${IMAGE_KEY} on _localImage`,
                { path: this.structurePath },
            );
        }
        const index = parseXmlToken(raw, parseUnsignedInt);
        if (index === undefined) {
            throw new XlsxError(
                'INVALID_RICH_VALUE',
                `Invalid ${IMAGE_KEY} value ${JSON.stringify(raw)}`,
                { path: this.dataPath },
            );
        }

        const rels = requireRichValuePart(this.getRels, 'richValueRel', this.dataPath);
        const entry = rels.rel[index];
        if (!entry) {
            throw new XlsxError(
                'INVALID_RICH_VALUE',
                `Image index ${index} out of bounds (size=${rels.rel.length})`,
                { path: rels.path },
            );
        }
        const { rawPart, path } = rels;
        const { rId } = entry;
        const rel = rawPart.relationship(rId);
        if (!rel || rel.targetMode === 'External' || !isOfficeRelType(rel.type, 'image')) {
            throw new XlsxError(
                'INVALID_RICH_VALUE',
                `Invalid internal image relationship ${JSON.stringify(rId)}`,
                { path },
            );
        }
        const image = rawPart.resolveRel(rId);
        if (!image) {
            throw new XlsxError(
                'INVALID_RICH_VALUE',
                `Missing image for ${JSON.stringify(rId)} in ${path}`,
                { path: rawPart.resolveRelTarget(rId) ?? path },
            );
        }
        return image;
    }
}

/** 工作簿按 rvb.i 共享已成功配对的富值，不缓存解引用失败。 */
export function createRichValueLookup(parts: WorkbookParts) {
    const cache = new Map<number, FRichValue>();
    const getRels = () => parts.richValueRels();
    return (vm: number, cellRef: string, sheetPath: string): FRichValue | undefined => {
        const meta = parts.metadata();
        const blocks = futureMetadataBlocks(meta, 'vm', vm, cellRef, sheetPath);
        if (!blocks.length) return undefined;
        const path = meta?.path ?? sheetPath;
        const rvb = blocks.flatMap((block) => block.extLst).find((ext) => ext.type === 'rvb');
        if (!rvb) {
            throw new XlsxError('INVALID_METADATA', `Missing rvb for XLRICHVALUE at ${cellRef}`, {
                path,
                cellRef,
            });
        }
        const { i } = rvb;
        const cached = cache.get(i);
        if (cached) return cached;

        const data = requireRichValuePart(parts.richValueData, 'rich value data', path);
        const value = data.rv[i];
        if (!value) {
            throw new XlsxError(
                'INVALID_RICH_VALUE',
                `Rich value index i=${i} out of bounds (size=${data.rv.length})`,
                { path: data.path, cellRef },
            );
        }
        const structures = requireRichValuePart(
            parts.richValueStructure,
            'rich value structure',
            data.path,
        );
        const structure = structures.s[value.s];
        if (!structure) {
            throw new XlsxError(
                'INVALID_RICH_VALUE',
                `Structure index s=${value.s} out of bounds (size=${structures.s.length})`,
                { path: structures.path, cellRef },
            );
        }
        const result = new FRichValue(i, value, structure, data.path, structures.path, getRels);
        cache.set(i, result);
        return result;
    };
}
