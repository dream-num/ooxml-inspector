import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { UnknownDrawingExtension } from '../common/ext-lst.js';
import {
    DRAWINGML_MAIN_STRICT_NS,
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
} from '../common/namespace.js';
import { parseXmlBoolean, trimXmlWs } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';
import { readBlipEffect } from './blip-effects.js';
import type { DrawingBlipEffect } from './blip-effects.js';
import type { readDrawingFill } from './shape-props.js';

const SVG_NS = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';
const SVG_URI = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main';
const USE_LOCAL_DPI_ID = '28A0092B-C50C-407E-A947-70E740481C1C';
const BLIP_CSTATES = new Set<string>(['email', 'screen', 'print', 'hqprint', 'none']);

/**
 * 图片的压缩设置是否覆盖文档默认值（[MS-ODRAWXML] §2.3.3.42）。
 * @public
 */
export interface DrawingUseLocalDpiExtension {
    readonly type: 'useLocalDpi';
    readonly uri: string;
    /** 省略 val 时保留 undefined，不代入 Schema 默认值 true。 */
    readonly val: boolean | undefined;
}

/** SVG 原图的显式关系，独立于外层图片引用。 @public */
export interface DrawingSvgBlipExtension {
    readonly type: 'svgBlip';
    readonly uri: string;
    readonly embed: string | undefined;
    readonly link: string | undefined;
}

/**
 * `a:blip` 下的扩展条目。
 * @public
 */
export type DrawingBlipExtension =
    | DrawingUseLocalDpiExtension
    | DrawingSvgBlipExtension
    | UnknownDrawingExtension;

/**
 * 图片引用（`<a:blip>`，ECMA-376 Part 1 §20.1.8.13 `CT_Blip`）。
 * @public
 */
export interface DrawingBlip {
    readonly embed: string | undefined;
    readonly link: string | undefined;
    readonly cstate: 'email' | 'screen' | 'print' | 'hqprint' | 'none' | undefined;
    readonly effects: readonly DrawingBlipEffect[];
    readonly extLst: readonly DrawingBlipExtension[];
}

export function readBlip(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
    readFill: typeof readDrawingFill,
): DrawingBlip {
    const relNs = dmlNs === DRAWINGML_MAIN_STRICT_NS ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    const embed = tag.attr('embed', relNs);
    const link = tag.attr('link', relNs);
    const rawCstate = tag.attr('cstate');
    let cstate: DrawingBlip['cstate'];
    if (rawCstate !== undefined) {
        const t = trimXmlWs(rawCstate);
        if (!BLIP_CSTATES.has(t)) {
            throw new DrawingMlError(
                errorCode,
                `Invalid cstate ${JSON.stringify(rawCstate)} on <a:blip> in ${partPath}`,
                { path: partPath },
            );
        }
        cstate = t as DrawingBlip['cstate'];
    }
    const effects: DrawingBlipEffect[] = [];
    let extLst: readonly DrawingBlipExtension[] | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (extLst !== undefined) {
            throw new DrawingMlError(
                errorCode,
                `Unexpected or out-of-order <a:${child.name}> in <a:blip> in ${partPath}`,
                { path: partPath },
            );
        }
        if (child.name !== 'extLst') {
            effects.push(readBlipEffect(r, child, dmlNs, errorCode, partPath, readFill));
            return;
        }
        extLst = readDrawingExtLst<DrawingUseLocalDpiExtension | DrawingSvgBlipExtension>(
            r,
            dmlNs,
            true,
            errorCode,
            partPath,
            (uri) => {
                const key = uri.toUpperCase();
                if (key === SVG_URI) return readSvgBlip(r, uri, errorCode, partPath);
                // [MS-ODRAWXML] §2.3.1.13 带花括号，§3.3 示例未带。
                if (key !== USE_LOCAL_DPI_ID && key !== `{${USE_LOCAL_DPI_ID}}`) return undefined;
                return readUseLocalDpi(r, uri, errorCode, partPath);
            },
        );
    });
    return { embed, link, cstate, effects, extLst: extLst ?? [] };
}

function readUseLocalDpi(
    r: XmlReader,
    uri: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingUseLocalDpiExtension {
    function invalid(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in ${partPath}`, { path: partPath });
    }
    let result: DrawingUseLocalDpiExtension | undefined;
    r.readChildren((child) => {
        if (result !== undefined || child.namespace !== A14_NS || child.name !== 'useLocalDpi') {
            invalid('Expected a single <a14:useLocalDpi> in <a:ext>');
        }
        const raw = child.attr('val');
        const val =
            raw === undefined
                ? undefined
                : parseXmlBoolean(raw, '<a14:useLocalDpi val>', errorCode, partPath);
        r.readChildren(() => invalid('Unexpected child of <a14:useLocalDpi>'));
        result = { type: 'useLocalDpi', uri, val };
    });
    if (result === undefined) invalid('Missing <a14:useLocalDpi> in <a:ext>');
    return result;
}

function readSvgBlip(
    r: XmlReader,
    uri: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingSvgBlipExtension {
    function invalid(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in ${partPath}`, { path: partPath });
    }
    let result: DrawingSvgBlipExtension | undefined;
    r.readChildren((child) => {
        if (result !== undefined || child.namespace !== SVG_NS || child.name !== 'svgBlip')
            invalid('Expected a single <asvg:svgBlip> in <a:ext>');
        // MS-ODRAWXML §5.24 固定引用 Transitional 的关系命名空间。
        const embed = child.attr('embed', OFFICE_REL_NS);
        const link = child.attr('link', OFFICE_REL_NS);
        // PowerPoint 在两个属性都省略或为空串时提示已删除内容。
        if (!embed && !link) invalid('Missing SVG relationship in <asvg:svgBlip>');
        r.readChildren(() => invalid('Unexpected child of <asvg:svgBlip>'));
        result = { type: 'svgBlip', uri, embed, link };
    });
    return result ?? invalid('Missing <asvg:svgBlip> in <a:ext>');
}
