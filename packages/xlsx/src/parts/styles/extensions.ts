import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { X14, X15, isSpreadsheetNs } from '../../common/namespace.js';
import { parseUnsignedInt } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';
import { readExtLst, readExtensionChild } from '../shared/ext-lst.js';
import type { UnknownExtension } from '../shared/ext-lst.js';

// [MS-XLSX] §2.2.4.9、§2.7.13、§2.7.24。
const SLICER_URI = '{EB79DEF2-80B8-43E5-95BD-54CBDDF9020C}';
const TIMELINE_URI = '{9260A510-F301-46A8-8635-F512D64BE5F5}';

const SLICER_TYPES = [
    'unselectedItemWithData',
    'selectedItemWithData',
    'unselectedItemWithNoData',
    'selectedItemWithNoData',
    'hoveredUnselectedItemWithData',
    'hoveredSelectedItemWithData',
    'hoveredUnselectedItemWithNoData',
    'hoveredSelectedItemWithNoData',
] as const;

const TIMELINE_TYPES = [
    'selectionLabel',
    'timeLevel',
    'periodLabel1',
    'periodLabel2',
    'selectedTimeBlock',
    'unselectedTimeBlock',
    'selectedTimeBlockSpace',
] as const;

/** 样式表根级扩展，按 type 区分样式集合和未知扩展。
 * @public
 */
export type StylesExtension = SlicerStylesExtension | TimelineStylesExtension | UnknownExtension;

/** 切片器默认样式名和自定义样式（[MS-XLSX] §2.6.51）。
 * @public
 */
export interface SlicerStylesExtension {
    readonly type: 'slicerStyles';
    readonly uri: string;
    readonly defaultSlicerStyle: string;
    readonly slicerStyles: readonly SlicerStyle[];
}

/** 自定义切片器样式，name 引用同名表样式。
 * @public
 */
export interface SlicerStyle {
    readonly name: string;
    readonly slicerStyleElements: readonly SlicerStyleElement[] | undefined;
}

/** 切片器项目状态。dxfId 引用 x14:dxfs 中的差量格式。
 * @public
 */
export interface SlicerStyleElement {
    readonly type: (typeof SLICER_TYPES)[number];
    readonly dxfId: number | undefined;
}

/** 时间线默认样式名和自定义样式（[MS-XLSX] §2.6.105）。
 * @public
 */
export interface TimelineStylesExtension {
    readonly type: 'timelineStyles';
    readonly uri: string;
    readonly defaultTimelineStyle: string;
    readonly timelineStyles: readonly TimelineStyle[];
}

/** 自定义时间线样式，name 引用同名表样式。
 * @public
 */
export interface TimelineStyle {
    readonly name: string;
    readonly timelineStyleElements: readonly TimelineStyleElement[] | undefined;
}

/** 时间线部件。dxfId 引用 x15:dxfs 中的差量格式。
 * @public
 */
export interface TimelineStyleElement {
    readonly type: (typeof TIMELINE_TYPES)[number];
    readonly dxfId: number | undefined;
}

function invalid(path: string, reason: string) {
    return new XlsxError('INVALID_STYLES', `${reason} in ${path}`, { path });
}

function requiredName(tag: XmlStartTag, attr: string, path: string) {
    const value = tag.attr(attr);
    if (value === undefined) throw invalid(path, `Missing ${attr} on <${tag.name}>`);
    return value;
}

function readElements<T extends string>(
    r: XmlReader,
    path: string,
    namespace: string,
    style: string,
    types: readonly T[],
) {
    let elements: { type: T; dxfId: number | undefined }[] | undefined;
    r.readChildren((container) => {
        if (elements || container.namespace !== namespace || container.name !== `${style}Elements`)
            throw invalid(path, `Unexpected <${container.name}> inside <${style}>`);
        const items: { type: T; dxfId: number | undefined }[] = [];
        r.readChildren((child) => {
            if (child.namespace !== namespace || child.name !== `${style}Element`)
                throw invalid(path, `Unexpected <${child.name}> inside <${container.name}>`);
            const raw = child.attr('type');
            const type = types.find((value) => value === raw);
            if (!type || items.some((item) => item.type === type))
                throw invalid(path, `Invalid or duplicate type on <${child.name}>`);
            const id = child.attr('dxfId');
            const dxfId = id === undefined ? undefined : parseUnsignedInt(id);
            if (id !== undefined && dxfId === undefined)
                throw invalid(path, `Invalid dxfId on <${child.name}>`);
            r.readChildren((nested) => {
                throw invalid(path, `Unexpected <${nested.name}> inside <${child.name}>`);
            });
            items.push({ type, dxfId });
        });
        if (!items.length) throw invalid(path, `Empty <${container.name}>`);
        elements = items;
    });
    return elements;
}

function readStyles<T>(
    r: XmlReader,
    path: string,
    namespace: string,
    style: string,
    names: Set<string>,
    read: (name: string) => T,
) {
    const styles: T[] = [];
    r.readChildren((child) => {
        if (child.namespace !== namespace || child.name !== style)
            throw invalid(path, `Expected <${style}> in ${namespace}`);
        const name = requiredName(child, 'name', path);
        if (names.has(name)) throw invalid(path, `Duplicate name on <${style}>`);
        names.add(name);
        styles.push(read(name));
    });
    return styles;
}

function readSlicerStyles(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    uri: string,
    names: Set<string>,
): SlicerStylesExtension {
    const defaultSlicerStyle = requiredName(tag, 'defaultSlicerStyle', path);
    const slicerStyles = readStyles(r, path, X14, 'slicerStyle', names, (name) => ({
        name,
        slicerStyleElements: readElements(r, path, X14, 'slicerStyle', SLICER_TYPES),
    }));
    return { type: 'slicerStyles', uri, defaultSlicerStyle, slicerStyles };
}

function readTimelineStyles(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    uri: string,
    names: Set<string>,
): TimelineStylesExtension {
    const defaultTimelineStyle = requiredName(tag, 'defaultTimelineStyle', path);
    const timelineStyles = readStyles(r, path, X15, 'timelineStyle', names, (name) => ({
        name,
        timelineStyleElements: readElements(r, path, X15, 'timelineStyle', TIMELINE_TYPES),
    }));
    return { type: 'timelineStyles', uri, defaultTimelineStyle, timelineStyles };
}

export function readStylesExtensions(r: XmlReader, path: string): readonly StylesExtension[] {
    const slicerNames = new Set<string>();
    const timelineNames = new Set<string>();
    return readExtLst<StylesExtension>(
        r,
        isSpreadsheetNs,
        'INVALID_STYLES',
        path,
        (reader, _tag, uri) => {
            if (!uri) return;
            switch (uri.toUpperCase()) {
                case SLICER_URI:
                    return readExtensionChild(
                        reader,
                        X14,
                        'slicerStyles',
                        path,
                        (tag) => readSlicerStyles(reader, tag, path, uri, slicerNames),
                        'INVALID_STYLES',
                    );
                case TIMELINE_URI:
                    return readExtensionChild(
                        reader,
                        X15,
                        'timelineStyles',
                        path,
                        (tag) => readTimelineStyles(reader, tag, path, uri, timelineNames),
                        'INVALID_STYLES',
                    );
            }
        },
    );
}
