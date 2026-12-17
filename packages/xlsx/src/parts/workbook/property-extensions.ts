import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, X15 } from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlBoolean } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtensionChild } from '../shared/ext-lst.js';

const VERSION_NS =
    'http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion';

/**
 * x14 工作簿属性（[MS-XLSX] §2.6.10）。默认图像分辨率的单位为 DPI。
 * @public
 */
export interface X14WorkbookPrExtension {
    readonly type: 'x14WorkbookPr';
    readonly uri: string;
    readonly defaultImageDpi: 96 | 150 | 220 | undefined;
    readonly discardImageEditData: boolean | undefined;
    readonly accuracyVersion: number | undefined;
}

/**
 * x15 工作簿属性（[MS-XLSX] §2.6.117），控制图表数据点属性和标签的跟踪方式。
 * @public
 */
export interface X15WorkbookPrExtension {
    readonly type: 'x15WorkbookPr';
    readonly uri: string;
    readonly chartTrackingRefBase: boolean | undefined;
}

/**
 * 工作簿兼容版本（[MS-XLSX] §2.6.259）。两个版本号均保留省略状态。
 * @public
 */
export interface WorkbookCompatibilityVersionExtension {
    readonly type: 'workbookCompatibilityVersion';
    readonly uri: string;
    readonly setVersion: number | undefined;
    readonly warnBelowVersion: number | undefined;
}

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_WORKBOOK', `${reason} in ${path}`, { path });
}

function imageDpi(raw: string) {
    const dpi = parseUnsignedInt(raw);
    return dpi === 96 || dpi === 150 || dpi === 220 ? dpi : undefined;
}

export function readWorkbookPropertyExtension(
    r: XmlReader,
    path: string,
    uri: string | undefined,
):
    | X14WorkbookPrExtension
    | X15WorkbookPrExtension
    | WorkbookCompatibilityVersionExtension
    | undefined {
    if (!uri) return;
    function readLeaf<T>(ns: string, name: string, parse: (tag: XmlStartTag) => T) {
        return readExtensionChild(
            r,
            ns,
            name,
            path,
            (tag) => {
                const result = parse(tag);
                r.readChildren((child) => {
                    throw invalid(path, `Unexpected <${child.name}> in <${name}>`);
                });
                return result;
            },
            'INVALID_WORKBOOK',
        );
    }
    function optional<T>(tag: XmlStartTag, name: string, parse: (raw: string) => T | undefined) {
        const raw = tag.attr(name);
        if (raw === undefined) return;
        const value = parse(raw);
        if (value === undefined) throw invalid(path, `Invalid ${name} on <${tag.name}>`);
        return value;
    }
    switch (uri.toUpperCase()) {
        case '{79F54976-1DA5-4618-B147-4CDE4B953A38}':
            return readLeaf<X14WorkbookPrExtension>(X14, 'workbookPr', (tag) => ({
                type: 'x14WorkbookPr',
                uri,
                defaultImageDpi: optional(tag, 'defaultImageDpi', imageDpi),
                discardImageEditData: optional(tag, 'discardImageEditData', parseXmlBoolean),
                accuracyVersion: optional(tag, 'accuracyVersion', parseUnsignedInt),
            }));
        case '{140A7094-0E35-4892-8432-C4D2E57EDEB5}':
            return readLeaf<X15WorkbookPrExtension>(X15, 'workbookPr', (tag) => ({
                type: 'x15WorkbookPr',
                uri,
                chartTrackingRefBase: optional(tag, 'chartTrackingRefBase', parseXmlBoolean),
            }));
        case '{D14903EA-33C4-47F7-8F05-3474C54BE107}':
            return readLeaf<WorkbookCompatibilityVersionExtension>(VERSION_NS, 'version', (tag) => {
                const setVersion = optional(tag, 'setVersion', parseUnsignedInt);
                const warnBelowVersion = optional(tag, 'warnBelowVersion', parseUnsignedInt);
                if (
                    setVersion !== undefined &&
                    warnBelowVersion !== undefined &&
                    setVersion < warnBelowVersion
                )
                    throw invalid(path, 'setVersion is less than warnBelowVersion');
                return { type: 'workbookCompatibilityVersion', uri, setVersion, warnBelowVersion };
            });
    }
}
