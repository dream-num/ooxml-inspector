import type { XmlReader } from '@ooxml-inspector/xml';
import { parseHexColor, parseHpsMeasure, parseSignedTwipsMeasure } from '../../common/xml-attr.js';
import { type Shading, type ThemeAttributes, readShading, readTheme } from './color.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    oneOf,
    optional,
    readOnOff,
    required,
} from './reader.js';
import {
    type TrackChange,
    readEmptyTrackChange,
    readSnapshot,
    readTrackChange,
} from './track-change.js';

const HIGHLIGHTS = [
    'black',
    'blue',
    'cyan',
    'green',
    'magenta',
    'red',
    'yellow',
    'white',
    'darkBlue',
    'darkCyan',
    'darkGreen',
    'darkMagenta',
    'darkRed',
    'darkYellow',
    'darkGray',
    'lightGray',
    'none',
] as const;
const UNDERLINES = [
    'single',
    'words',
    'double',
    'thick',
    'dotted',
    'dottedHeavy',
    'dash',
    'dashedHeavy',
    'dashLong',
    'dashLongHeavy',
    'dotDash',
    'dashDotHeavy',
    'dotDotDash',
    'dashDotDotHeavy',
    'wave',
    'wavyHeavy',
    'wavyDouble',
    'none',
] as const;

/**
 * 文本片段的直接属性。开关省略为 undefined，显式关闭为 false。
 * @public
 */
export interface RunProperties {
    readonly rPrChange?: TrackChange & { readonly rPr: Omit<RunProperties, 'rPrChange'> };
    readonly rStyle: string | undefined;
    readonly rFonts:
        | {
              readonly ascii: string | undefined;
              readonly hAnsi: string | undefined;
              readonly eastAsia: string | undefined;
              readonly cs: string | undefined;
              readonly hint: 'default' | 'eastAsia' | 'cs' | undefined;
          }
        | undefined;
    readonly b: boolean | undefined;
    readonly bCs: boolean | undefined;
    readonly i: boolean | undefined;
    readonly iCs: boolean | undefined;
    readonly caps: boolean | undefined;
    readonly smallCaps: boolean | undefined;
    readonly strike: boolean | undefined;
    readonly dstrike: boolean | undefined;
    readonly vanish: boolean | undefined;
    readonly noProof: boolean | undefined;
    readonly color: (ThemeAttributes & { readonly val: string }) | undefined;
    /** 字符间距，无后缀时以 twip 计。 */
    readonly spacing: number | string | undefined;
    /** 字号，无后缀时以半磅计。 */
    readonly sz: number | string | undefined;
    readonly szCs: number | string | undefined;
    readonly highlight: (typeof HIGHLIGHTS)[number] | undefined;
    readonly u:
        | (ThemeAttributes & {
              readonly val: (typeof UNDERLINES)[number] | undefined;
              readonly color: string | undefined;
          })
        | undefined;
    readonly shd: Shading | undefined;
    readonly vertAlign: 'baseline' | 'superscript' | 'subscript' | undefined;
}

/** 段落标记的字符属性与修订，旧属性仍允许四种段落标记修订。 @public */
export interface ParagraphRunProperties extends RunProperties {
    readonly ins?: TrackChange;
    readonly del?: TrackChange;
    readonly moveFrom?: TrackChange;
    readonly moveTo?: TrackChange;
    readonly rPrChange?: TrackChange & { readonly rPr: Omit<ParagraphRunProperties, 'rPrChange'> };
}

const MARK_CHANGES = ['ins', 'del', 'moveFrom', 'moveTo'];

/** EG_RPrBase 为无序选择，单个已建模属性不可重复。 */
export function readRunProperties(r: XmlReader, host: WordHost): RunProperties {
    return readProperties(r, host, 'CT_RPr', false);
}

export function readParagraphRunProperties(r: XmlReader, host: WordHost): ParagraphRunProperties {
    return readProperties(r, host, 'CT_ParaRPr', false);
}

function readProperties(
    r: XmlReader,
    host: WordHost,
    kind: 'CT_RPr' | 'CT_ParaRPr',
    original: boolean,
): ParagraphRunProperties {
    const props: Mutable<ParagraphRunProperties> = {
        rStyle: undefined,
        rFonts: undefined,
        b: undefined,
        bCs: undefined,
        i: undefined,
        iCs: undefined,
        caps: undefined,
        smallCaps: undefined,
        strike: undefined,
        dstrike: undefined,
        vanish: undefined,
        noProof: undefined,
        color: undefined,
        spacing: undefined,
        sz: undefined,
        szCs: undefined,
        highlight: undefined,
        u: undefined,
        shd: undefined,
        vertAlign: undefined,
    };
    let lastMark = -1;
    r.readChildren((tag) => {
        if (tag.namespace !== host.ns) return;
        const name = tag.name;
        if (props.rPrChange) invalid(host, `Unexpected <w:${name}> after <w:rPrChange>`);
        if (name === 'rPrChange') {
            if (original) invalid(host, 'Nested <w:rPrChange>');
            props.rPrChange = {
                ...readTrackChange(host, tag),
                rPr: readSnapshot(r, host, 'rPr', () => readProperties(r, host, kind, true)),
            };
            return;
        }
        if (name === 'ins' || name === 'del' || name === 'moveFrom' || name === 'moveTo') {
            const index = MARK_CHANGES.indexOf(name);
            if (kind !== 'CT_ParaRPr' || index <= lastMark)
                invalid(host, `Unexpected <w:${name}> in <w:rPr>`);
            lastMark = index;
            props[name] = readEmptyTrackChange(r, host, tag);
            return;
        }
        lastMark = MARK_CHANGES.length;
        if (Object.hasOwn(props, name) && props[name as keyof RunProperties] !== undefined) {
            invalid(host, `Duplicate <w:${name}> in <w:rPr>`);
        }
        switch (name) {
            case 'rStyle':
                props.rStyle = required(host, tag, 'val', String);
                break;
            case 'rFonts':
                props.rFonts = {
                    ascii: tag.attr('ascii', host.ns),
                    hAnsi: tag.attr('hAnsi', host.ns),
                    eastAsia: tag.attr('eastAsia', host.ns),
                    cs: tag.attr('cs', host.ns),
                    hint: optional(host, tag, 'hint', oneOf(['default', 'eastAsia', 'cs'])),
                };
                break;
            case 'b':
            case 'bCs':
            case 'i':
            case 'iCs':
            case 'caps':
            case 'smallCaps':
            case 'strike':
            case 'dstrike':
            case 'vanish':
            case 'noProof':
                props[name] = readOnOff(host, tag);
                break;
            case 'color':
                props.color = {
                    val: required(host, tag, 'val', parseHexColor),
                    ...readTheme(host, tag),
                };
                break;
            case 'spacing':
                props.spacing = required(host, tag, 'val', parseSignedTwipsMeasure);
                break;
            case 'sz':
            case 'szCs':
                props[name] = required(host, tag, 'val', parseHpsMeasure);
                break;
            case 'highlight':
                props.highlight = required(host, tag, 'val', oneOf(HIGHLIGHTS));
                break;
            case 'u':
                props.u = {
                    val: optional(host, tag, 'val', oneOf(UNDERLINES)),
                    color: optional(host, tag, 'color', parseHexColor),
                    ...readTheme(host, tag),
                };
                break;
            case 'shd':
                props.shd = readShading(host, tag);
                break;
            case 'vertAlign':
                props.vertAlign = required(
                    host,
                    tag,
                    'val',
                    oneOf(['baseline', 'superscript', 'subscript']),
                );
                break;
        }
    });
    return props;
}
