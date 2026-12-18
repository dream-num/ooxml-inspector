import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';

import { readDrawingExtLst } from '../common/ext-lst.js';
import type { DrawingExtension } from '../common/ext-lst.js';
import {
    DRAWINGML_MAIN_STRICT_NS,
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
} from '../common/namespace.js';
import { parseXmlBoolean } from '../common/values.js';
import { DrawingMlError } from '../errors.js';
import type { DrawingMlErrorCode } from '../errors.js';

/**
 * 超链接的声音声明（`a:snd`，ECMA-376 Part 1 §20.1.2.2.32）。
 * @public
 */
export interface DrawingEmbeddedWavAudioFile {
    readonly embed: string;
    readonly name: string | undefined;
}

/**
 * DrawingML 超链接（`CT_Hyperlink`），保留声明，不解析目标。
 * @public
 */
export interface DrawingHyperlink {
    /** 按 Strict 和 Transitional XSD 区分未声明与显式空字符串。 */
    readonly rId: string | undefined;
    readonly invalidUrl: string | undefined;
    readonly action: string | undefined;
    readonly tgtFrame: string | undefined;
    readonly tooltip: string | undefined;
    readonly history: boolean | undefined;
    readonly highlightClick: boolean | undefined;
    readonly endSnd: boolean | undefined;
    readonly snd: DrawingEmbeddedWavAudioFile | undefined;
    readonly extLst: readonly DrawingExtension[];
}

export function readDrawingHyperlink(
    r: XmlReader,
    tag: XmlStartTag,
    dmlNs: string,
    errorCode: DrawingMlErrorCode,
    partPath: string,
): DrawingHyperlink {
    const relNs = dmlNs === DRAWINGML_MAIN_STRICT_NS ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS;
    function invalid(reason: string): never {
        throw new DrawingMlError(errorCode, `${reason} in <a:${tag.name}> in ${partPath}`, {
            path: partPath,
        });
    }
    function booleanAttr(name: string): boolean | undefined {
        const raw = tag.attr(name);
        return raw === undefined
            ? undefined
            : parseXmlBoolean(raw, `<a:${tag.name} ${name}>`, errorCode, partPath);
    }
    let snd: DrawingEmbeddedWavAudioFile | undefined;
    let extLst: readonly DrawingExtension[] | undefined;
    r.readChildren((child) => {
        if (child.namespace !== dmlNs) return;
        if (child.name === 'snd' && snd === undefined && extLst === undefined) {
            const embed = child.attr('embed', relNs);
            if (embed === undefined) invalid('Missing required r:embed on <a:snd>');
            snd = { embed, name: child.attr('name') };
            r.readChildren((nested) => {
                if (nested.namespace === dmlNs) invalid(`Unexpected <a:${nested.name}> in <a:snd>`);
            });
            return;
        }
        if (child.name === 'extLst' && extLst === undefined) {
            extLst = readDrawingExtLst(r, dmlNs, true, errorCode, partPath);
            return;
        }
        invalid(`Unexpected or out-of-order <a:${child.name}>`);
    });
    return {
        rId: tag.attr('id', relNs),
        invalidUrl: tag.attr('invalidUrl'),
        action: tag.attr('action'),
        tgtFrame: tag.attr('tgtFrame'),
        tooltip: tag.attr('tooltip'),
        history: booleanAttr('history'),
        highlightClick: booleanAttr('highlightClick'),
        endSnd: booleanAttr('endSnd'),
        snd,
        extLst: extLst ?? [],
    };
}
