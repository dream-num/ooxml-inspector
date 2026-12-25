import type { XmlReader } from '@ooxml-inspector/xml';
import { isSpreadsheetNs } from '../../common/namespace.js';
import { XlsxError } from '../../errors.js';
import { readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';
import { readSlicerCaches } from '../shared/slicer-references.js';
import type { SlicerCachesExtension } from '../shared/slicer-references.js';
import {
    type TimelineCachePivotCachesExtension,
    type TimelineCacheRefsExtension,
    readTimelineCacheRefs,
} from '../timelines/references.js';
import {
    type X14PivotCachesExtension,
    type X15PivotCachesExtension,
    readPivotCachesExtension,
} from './pivot-caches.js';
import {
    type X15PivotTableReferencesExtension,
    readPivotTableReferencesExtension,
} from './pivot-table-references.js';
import { readWorkbookPropertyExtension } from './property-extensions.js';
import type {
    WorkbookCompatibilityVersionExtension,
    X14WorkbookPrExtension,
    X15WorkbookPrExtension,
} from './property-extensions.js';

const CALC_FEATURES_URI = '{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}';
const CALC_FEATURES_NS = 'http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures';

/**
 * 工作簿计算时可用的计算特性声明（[MS-XLSX] §2.6.199–200）。
 * 名称保留原始大小写，不能据此判断公式是否使用了对应函数。
 * @public
 */
export interface CalcFeaturesExtension {
    readonly type: 'calcFeatures';
    readonly uri: string;
    readonly features: readonly { readonly name: string }[];
}

/**
 * 工作簿根级扩展，按 type 区分载荷。
 * @public
 */
export type WorkbookExtension =
    | CalcFeaturesExtension
    | X14WorkbookPrExtension
    | X15WorkbookPrExtension
    | WorkbookCompatibilityVersionExtension
    | X14PivotCachesExtension
    | X15PivotCachesExtension
    | X15PivotTableReferencesExtension
    | TimelineCacheRefsExtension
    | TimelineCachePivotCachesExtension
    | SlicerCachesExtension
    | UnknownExtension;

function readFeatures(r: XmlReader, path: string) {
    const features: { name: string }[] = [];
    r.readChildren((child) => {
        if (child.namespace !== CALC_FEATURES_NS || child.name !== 'feature') {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Expected <feature> in <calcFeatures> in ${path}`,
                { path },
            );
        }
        const name = child.attr('name');
        if (name === undefined) {
            throw new XlsxError('INVALID_WORKBOOK', `Missing name on <feature> in ${path}`, {
                path,
            });
        }
        r.readChildren((nested) => {
            throw new XlsxError(
                'INVALID_WORKBOOK',
                `Unexpected <${nested.name}> in <feature> in ${path}`,
                { path },
            );
        });
        features.push({ name });
    });
    if (!features.length) {
        throw new XlsxError('INVALID_WORKBOOK', `Missing <feature> in <calcFeatures> in ${path}`, {
            path,
        });
    }
    return features;
}

export function readWorkbookExtensions(
    r: XmlReader,
    path: string,
    pivotCacheIds: Set<number>,
): readonly WorkbookExtension[] {
    return readExtLst<WorkbookExtension>(
        r,
        isSpreadsheetNs,
        'INVALID_WORKBOOK',
        path,
        (reader, _tag, uri) => {
            if (uri?.toUpperCase() === CALC_FEATURES_URI) {
                const features = readExtensionChild(
                    reader,
                    CALC_FEATURES_NS,
                    'calcFeatures',
                    path,
                    () => readFeatures(reader, path),
                    'INVALID_WORKBOOK',
                );
                return { type: 'calcFeatures', uri, features };
            }
            return (
                readWorkbookPropertyExtension(reader, path, uri) ??
                readPivotCachesExtension(reader, path, uri, pivotCacheIds) ??
                readPivotTableReferencesExtension(reader, path, uri) ??
                readTimelineCacheRefs(reader, path, uri) ??
                readSlicerCaches(reader, path, uri)
            );
        },
    );
}
