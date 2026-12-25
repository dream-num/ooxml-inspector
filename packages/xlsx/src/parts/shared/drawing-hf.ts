import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    SPREADSHEET_STRICT_NS,
} from '../../common/namespace.js';
import { parseUnsignedInt, parseXmlToken } from '../../common/xml-attr.js';
import { XlsxError } from '../../errors.js';

/**
 * 页眉页脚绘图引用（ECMA-376 Part 1 §18.3.1.37）。形状 ID 的三个字母依次表示
 * 左、中、右（l/c/r），页眉、页脚（h/f），奇数页、偶数页、首页（o/e/f）。
 * @public
 */
export interface DrawingHF {
    readonly rId: string;
    readonly lho: number | undefined;
    readonly lhe: number | undefined;
    readonly lhf: number | undefined;
    readonly cho: number | undefined;
    readonly che: number | undefined;
    readonly chf: number | undefined;
    readonly rho: number | undefined;
    readonly rhe: number | undefined;
    readonly rhf: number | undefined;
    readonly lfo: number | undefined;
    readonly lfe: number | undefined;
    readonly lff: number | undefined;
    readonly cfo: number | undefined;
    readonly cfe: number | undefined;
    readonly cff: number | undefined;
    readonly rfo: number | undefined;
    readonly rfe: number | undefined;
    readonly rff: number | undefined;
}

export function readDrawingHF(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    code: 'INVALID_WORKSHEET' | 'INVALID_CHARTSHEET',
): DrawingHF {
    const invalid = (reason: string) =>
        new XlsxError(code, `${reason} on <drawingHF> in ${path}`, { path });
    const strict = tag.namespace === SPREADSHEET_STRICT_NS;
    const rId = tag.attr('id', strict ? OFFICE_REL_STRICT_NS : OFFICE_REL_NS);
    if (
        rId === undefined ||
        tag.attr('id', strict ? OFFICE_REL_NS : OFFICE_REL_STRICT_NS) !== undefined
    )
        throw invalid('Missing or conflicting r:id');
    function shape(name: string) {
        const raw = tag.attr(name);
        if (raw === undefined) return;
        // 两版 XSD 均接受带负号的零。
        const id = parseXmlToken(raw, (v) => (/^-0+$/.test(v) ? 0 : parseUnsignedInt(v)));
        if (id === undefined) throw invalid(`Invalid ${name}`);
        return id;
    }
    if (r.readSimpleText() !== '') throw invalid('Unexpected content');
    return {
        rId,
        lho: shape('lho'),
        lhe: shape('lhe'),
        lhf: shape('lhf'),
        cho: shape('cho'),
        che: shape('che'),
        chf: shape('chf'),
        rho: shape('rho'),
        rhe: shape('rhe'),
        rhf: shape('rhf'),
        lfo: shape('lfo'),
        lfe: shape('lfe'),
        lff: shape('lff'),
        cfo: shape('cfo'),
        cfe: shape('cfe'),
        cff: shape('cff'),
        rfo: shape('rfo'),
        rfe: shape('rfe'),
        rff: shape('rff'),
    };
}
