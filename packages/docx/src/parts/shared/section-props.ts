import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    parseDecimalNumber,
    parseOnOff,
    parseSignedTwipsMeasure,
    parseTwipsMeasure,
} from '../../common/xml-attr.js';
import {
    type EndnoteProperties,
    type FootnoteProperties,
    readEndnoteProperties,
    readFootnoteProperties,
} from './note-props.js';
import { NUMBER_FORMATS, type NumberFormat } from './number-format.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    oneOf,
    optional,
    readOnOff,
    required,
} from './reader.js';
import { type TrackChange, readSnapshot, readTrackChange } from './track-change.js';

const ORDER = [
    'footnotePr',
    'endnotePr',
    'type',
    'pgSz',
    'pgMar',
    'paperSrc',
    'pgBorders',
    'lnNumType',
    'pgNumType',
    'cols',
    'formProt',
    'vAlign',
    'noEndnote',
    'titlePg',
    'textDirection',
    'bidi',
    'rtlGutter',
    'docGrid',
    'printerSettings',
    'sectPrChange',
];

interface HeaderFooterReference {
    readonly type: 'default' | 'first' | 'even';
    readonly rId: string;
}

interface SectionColumn {
    readonly w: number | string | undefined;
    readonly space: number | string | undefined;
}

/**
 * 正文末尾或段落属性内的 w:sectPr。两类引用各自按文档顺序保留，不去重或解引用。
 * @public
 */
export interface SectionProperties {
    /** 旧节属性可整体省略，不能包含页眉页脚引用。 */
    readonly sectPrChange?: TrackChange & {
        readonly sectPr:
            | Omit<SectionProperties, 'headerReferences' | 'footerReferences' | 'sectPrChange'>
            | undefined;
    };
    readonly headerReferences: readonly HeaderFooterReference[];
    readonly footerReferences: readonly HeaderFooterReference[];
    readonly footnotePr?: FootnoteProperties;
    readonly endnotePr?: EndnoteProperties;
    /** 空元素保留对象，不补全起始页别。 */
    readonly type:
        | {
              readonly val:
                  | 'nextPage'
                  | 'nextColumn'
                  | 'continuous'
                  | 'evenPage'
                  | 'oddPage'
                  | undefined;
          }
        | undefined;
    readonly pgSz:
        | {
              readonly w: number | string | undefined;
              readonly h: number | string | undefined;
              readonly orient: 'portrait' | 'landscape' | undefined;
              readonly code: number | string | undefined;
          }
        | undefined;
    readonly pgMar:
        | {
              readonly top: number | string;
              readonly right: number | string;
              readonly bottom: number | string;
              readonly left: number | string;
              readonly header: number | string;
              readonly footer: number | string;
              readonly gutter: number | string;
          }
        | undefined;
    readonly pgNumType:
        | {
              readonly fmt: NumberFormat | undefined;
              readonly start: number | string | undefined;
              readonly chapStyle: number | string | undefined;
              readonly chapSep: 'hyphen' | 'period' | 'colon' | 'emDash' | 'enDash' | undefined;
          }
        | undefined;
    readonly cols:
        | {
              readonly num: number | string | undefined;
              readonly space: number | string | undefined;
              readonly equalWidth: boolean | undefined;
              readonly sep: boolean | undefined;
              readonly columns: readonly SectionColumn[];
          }
        | undefined;
    readonly titlePg: boolean | undefined;
    readonly docGrid:
        | {
              readonly type: 'default' | 'lines' | 'linesAndChars' | 'snapToChars' | undefined;
              /** 行距，以 1/20 磅计。 */
              readonly linePitch: number | string | undefined;
              /** 字符间距差值的 4096 倍。 */
              readonly charSpace: number | string | undefined;
          }
        | undefined;
}

function readColumns(r: XmlReader, host: WordHost, tag: XmlStartTag) {
    const columns: SectionColumn[] = [];
    const cols = {
        num: optional(host, tag, 'num', parseDecimalNumber),
        space: optional(host, tag, 'space', parseTwipsMeasure),
        equalWidth: optional(host, tag, 'equalWidth', parseOnOff),
        sep: optional(host, tag, 'sep', parseOnOff),
        columns,
    };
    r.readChildren((child) => {
        if (child.namespace !== host.ns) return;
        if (child.name !== 'col' || columns.length >= 45)
            invalid(host, `Unexpected <w:${child.name}> in <w:cols>`);
        columns.push({
            w: optional(host, child, 'w', parseTwipsMeasure),
            space: optional(host, child, 'space', parseTwipsMeasure),
        });
    });
    return cols;
}

export function readSectionProperties(r: XmlReader, host: WordHost): SectionProperties {
    return readProperties(r, host, 'CT_SectPr');
}

function readProperties(
    r: XmlReader,
    host: WordHost,
    kind: 'CT_SectPr' | 'CT_SectPrBase',
): SectionProperties {
    const headerReferences: HeaderFooterReference[] = [];
    const footerReferences: HeaderFooterReference[] = [];
    const props: Mutable<SectionProperties> = {
        headerReferences,
        footerReferences,
        type: undefined,
        pgSz: undefined,
        pgMar: undefined,
        pgNumType: undefined,
        cols: undefined,
        titlePg: undefined,
        docGrid: undefined,
    };
    let last = -1;
    r.readChildren((tag) => {
        if (tag.namespace !== host.ns) return;
        const name = tag.name;
        if (name === 'headerReference' || name === 'footerReference') {
            if (
                kind === 'CT_SectPrBase' ||
                last >= 0 ||
                headerReferences.length + footerReferences.length >= 6
            )
                invalid(host, `Unexpected <w:${name}> in <w:sectPr>`);
            const type = required(host, tag, 'type', oneOf(['default', 'first', 'even']));
            const rId = tag.attr('id', host.relNs);
            if (rId === undefined) invalid(host, `Missing r:id on <w:${name}>`);
            const refs = name === 'headerReference' ? headerReferences : footerReferences;
            refs.push({ type, rId });
            return;
        }
        if (name === 'footnote' || name === 'endnote')
            invalid(host, `Unexpected <w:${name}> in <w:sectPr>`);
        const index = ORDER.indexOf(name);
        if (index < 0) return;
        if (index <= last) invalid(host, `Duplicate or out-of-order <w:${name}> in <w:sectPr>`);
        last = index;
        switch (name) {
            case 'sectPrChange':
                if (kind === 'CT_SectPrBase') invalid(host, 'Nested <w:sectPrChange>');
                props.sectPrChange = {
                    ...readTrackChange(host, tag),
                    sectPr: readSnapshot(r, host, 'sectPr', () => {
                        const { headerReferences, footerReferences, ...base } = readProperties(
                            r,
                            host,
                            'CT_SectPrBase',
                        );
                        return base;
                    }),
                };
                break;
            case 'footnotePr':
                props.footnotePr = readFootnoteProperties(r, host, 'sectPr');
                break;
            case 'endnotePr':
                props.endnotePr = readEndnoteProperties(r, host, 'sectPr');
                break;
            case 'type':
                props.type = {
                    val: optional(
                        host,
                        tag,
                        'val',
                        oneOf(['nextPage', 'nextColumn', 'continuous', 'evenPage', 'oddPage']),
                    ),
                };
                break;
            case 'pgSz':
                props.pgSz = {
                    w: optional(host, tag, 'w', parseTwipsMeasure),
                    h: optional(host, tag, 'h', parseTwipsMeasure),
                    orient: optional(host, tag, 'orient', oneOf(['portrait', 'landscape'])),
                    code: optional(host, tag, 'code', parseDecimalNumber),
                };
                break;
            case 'pgMar':
                props.pgMar = {
                    top: required(host, tag, 'top', parseSignedTwipsMeasure),
                    right: required(host, tag, 'right', parseTwipsMeasure),
                    bottom: required(host, tag, 'bottom', parseSignedTwipsMeasure),
                    left: required(host, tag, 'left', parseTwipsMeasure),
                    header: required(host, tag, 'header', parseTwipsMeasure),
                    footer: required(host, tag, 'footer', parseTwipsMeasure),
                    gutter: required(host, tag, 'gutter', parseTwipsMeasure),
                };
                break;
            case 'pgNumType':
                props.pgNumType = {
                    fmt: optional(host, tag, 'fmt', oneOf(NUMBER_FORMATS)),
                    start: optional(host, tag, 'start', parseDecimalNumber),
                    chapStyle: optional(host, tag, 'chapStyle', parseDecimalNumber),
                    chapSep: optional(
                        host,
                        tag,
                        'chapSep',
                        oneOf(['hyphen', 'period', 'colon', 'emDash', 'enDash']),
                    ),
                };
                break;
            case 'cols':
                props.cols = readColumns(r, host, tag);
                break;
            case 'titlePg':
                props.titlePg = readOnOff(host, tag);
                break;
            case 'docGrid':
                props.docGrid = {
                    type: optional(
                        host,
                        tag,
                        'type',
                        oneOf(['default', 'lines', 'linesAndChars', 'snapToChars']),
                    ),
                    linePitch: optional(host, tag, 'linePitch', parseDecimalNumber),
                    charSpace: optional(host, tag, 'charSpace', parseDecimalNumber),
                };
                break;
        }
    });
    return props;
}
