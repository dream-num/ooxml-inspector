import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import {
    parseDecimalNumber,
    parseOnOff,
    parseSignedTwipsMeasure,
    parseTwipsMeasure,
} from '../../common/xml-attr.js';
import { type Border, readBorder } from './border.js';
import { type Shading, readShading } from './color.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    isAlternateContent,
    oneOf,
    optional,
    readOnOff,
    readSequence,
    required,
} from './reader.js';
import { type ParagraphRunProperties, readParagraphRunProperties } from './run-props.js';
import { type SectionProperties, readSectionProperties } from './section-props.js';
import { type TrackChange, readSnapshot, readTrackChange } from './track-change.js';

const ALIGNMENTS = [
    'start',
    'center',
    'end',
    'both',
    'mediumKashida',
    'distribute',
    'numTab',
    'highKashida',
    'lowKashida',
    'thaiDistribute',
    'left',
    'right',
] as const;
const TAB_ALIGNMENTS = [
    'clear',
    'start',
    'center',
    'end',
    'decimal',
    'bar',
    'num',
    'left',
    'right',
] as const;
const TAB_LEADERS = ['none', 'dot', 'hyphen', 'underscore', 'heavy', 'middleDot'] as const;
const SIDES = ['top', 'left', 'bottom', 'right', 'between', 'bar'] as const;

interface TabStop {
    readonly val: (typeof TAB_ALIGNMENTS)[number];
    readonly pos: number | string;
    readonly leader: (typeof TAB_LEADERS)[number] | undefined;
}

/**
 * 段落的局部声明。保留编号引用、制表位顺序和段落标记属性，不解析样式。
 * @public
 */
export interface ParagraphProperties {
    readonly pStyle: string | undefined;
    readonly keepNext: boolean | undefined;
    readonly keepLines: boolean | undefined;
    readonly pageBreakBefore: boolean | undefined;
    readonly widowControl: boolean | undefined;
    readonly numPr:
        | {
              readonly ilvl: number | string | undefined;
              readonly numId: number | string | undefined;
          }
        | undefined;
    readonly suppressLineNumbers: boolean | undefined;
    readonly pBdr: { readonly [K in (typeof SIDES)[number]]: Border | undefined } | undefined;
    readonly shd: Shading | undefined;
    readonly tabs: readonly TabStop[] | undefined;
    readonly spacing:
        | {
              readonly before: number | string | undefined;
              readonly after: number | string | undefined;
              /** 保留原始数值，单位取决于 lineRule。 */
              readonly line: number | string | undefined;
              readonly lineRule: 'auto' | 'atLeast' | 'exact' | undefined;
              readonly beforeAutospacing: boolean | undefined;
              readonly afterAutospacing: boolean | undefined;
          }
        | undefined;
    readonly ind:
        | {
              readonly left: number | string | undefined;
              readonly right: number | string | undefined;
              readonly start: number | string | undefined;
              readonly end: number | string | undefined;
              readonly hanging: number | string | undefined;
              readonly firstLine: number | string | undefined;
          }
        | undefined;
    readonly jc: (typeof ALIGNMENTS)[number] | undefined;
    readonly outlineLvl: number | string | undefined;
    /** 段落标记的属性。 */
    readonly rPr: ParagraphRunProperties | undefined;
    readonly pPrChange?: TrackChange & {
        readonly pPr: Omit<ParagraphProperties, 'rPr' | 'sectPr' | 'pPrChange'>;
    };
    /** 由本段结束的节的属性。 */
    readonly sectPr: SectionProperties | undefined;
}

function readNumbering(r: XmlReader, host: WordHost) {
    let ilvl: number | string | undefined;
    let numId: number | string | undefined;
    readSequence(r, host, 'numPr', ['ilvl', 'numId', 'numberingChange', 'ins'], (tag) => {
        if (tag.name === 'ilvl') ilvl = required(host, tag, 'val', parseDecimalNumber);
        if (tag.name === 'numId') numId = required(host, tag, 'val', parseDecimalNumber);
        if (tag.name === 'numberingChange' && host.isStrict)
            invalid(host, 'Unexpected <w:numberingChange> in Strict <w:numPr>');
    });
    return { ilvl, numId };
}

function readBorders(r: XmlReader, host: WordHost) {
    const borders: Record<(typeof SIDES)[number], Border | undefined> = {
        top: undefined,
        left: undefined,
        bottom: undefined,
        right: undefined,
        between: undefined,
        bar: undefined,
    };
    readSequence(r, host, 'pBdr', SIDES, (tag) => {
        borders[tag.name as keyof typeof borders] = readBorder(host, tag);
    });
    return borders;
}

// Transitional 额外允许物理方向 left / right。
function alignment<T extends string>(values: readonly T[]) {
    const parse = oneOf(values);
    return (raw: string, isStrict: boolean) =>
        isStrict && (raw === 'left' || raw === 'right') ? undefined : parse(raw, isStrict);
}

export const parseJustification = alignment(ALIGNMENTS);

function readTabs(r: XmlReader, host: WordHost): readonly TabStop[] {
    const tabs: TabStop[] = [];
    let hasAlternateContent = false;
    r.readChildren((tag) => {
        if (tag.namespace !== host.ns) {
            if (isAlternateContent(tag)) {
                hasAlternateContent = true;
            }
            return;
        }
        if (tag.name !== 'tab') invalid(host, `Unexpected <w:${tag.name}> in <w:tabs>`);
        tabs.push({
            val: required(host, tag, 'val', alignment(TAB_ALIGNMENTS)),
            pos: required(host, tag, 'pos', parseSignedTwipsMeasure),
            leader: optional(host, tag, 'leader', oneOf(TAB_LEADERS)),
        });
    });
    if (!tabs.length && !hasAlternateContent) invalid(host, 'Missing <w:tab> in <w:tabs>');
    return tabs;
}

function readIndentation(host: WordHost, tag: XmlStartTag) {
    if (
        host.isStrict &&
        (tag.attr('left', host.ns) !== undefined || tag.attr('right', host.ns) !== undefined)
    ) {
        invalid(host, 'Unexpected w:left or w:right on Strict <w:ind>');
    }
    return {
        left: optional(host, tag, 'left', parseSignedTwipsMeasure),
        right: optional(host, tag, 'right', parseSignedTwipsMeasure),
        start: optional(host, tag, 'start', parseSignedTwipsMeasure),
        end: optional(host, tag, 'end', parseSignedTwipsMeasure),
        hanging: optional(host, tag, 'hanging', parseTwipsMeasure),
        firstLine: optional(host, tag, 'firstLine', parseTwipsMeasure),
    };
}

const ORDER = [
    'pStyle',
    'keepNext',
    'keepLines',
    'pageBreakBefore',
    'framePr',
    'widowControl',
    'numPr',
    'suppressLineNumbers',
    'pBdr',
    'shd',
    'tabs',
    'suppressAutoHyphens',
    'kinsoku',
    'wordWrap',
    'overflowPunct',
    'topLinePunct',
    'autoSpaceDE',
    'autoSpaceDN',
    'bidi',
    'adjustRightInd',
    'snapToGrid',
    'spacing',
    'ind',
    'contextualSpacing',
    'mirrorIndents',
    'suppressOverlap',
    'jc',
    'textDirection',
    'textAlignment',
    'textboxTightWrap',
    'outlineLvl',
    'divId',
    'cnfStyle',
    'rPr',
    'sectPr',
    'pPrChange',
];

export function readParagraphProperties(
    r: XmlReader,
    host: WordHost,
    kind: 'CT_PPr' | 'CT_PPrGeneral' | 'CT_PPrBase' = 'CT_PPr',
): ParagraphProperties {
    const props: Mutable<ParagraphProperties> = {
        pStyle: undefined,
        keepNext: undefined,
        keepLines: undefined,
        pageBreakBefore: undefined,
        widowControl: undefined,
        numPr: undefined,
        suppressLineNumbers: undefined,
        pBdr: undefined,
        shd: undefined,
        tabs: undefined,
        spacing: undefined,
        ind: undefined,
        jc: undefined,
        outlineLvl: undefined,
        rPr: undefined,
        sectPr: undefined,
    };
    readSequence(r, host, 'pPr', ORDER, (tag) => {
        const name = tag.name;
        if (kind !== 'CT_PPr' && (name === 'rPr' || name === 'sectPr'))
            invalid(host, `Unexpected <w:${name}> in ${kind}`);
        switch (name) {
            case 'pStyle':
                props.pStyle = required(host, tag, 'val', String);
                break;
            case 'keepNext':
            case 'keepLines':
            case 'pageBreakBefore':
            case 'widowControl':
            case 'suppressLineNumbers':
                props[name] = readOnOff(host, tag);
                break;
            case 'numPr':
                props.numPr = readNumbering(r, host);
                break;
            case 'pBdr':
                props.pBdr = readBorders(r, host);
                break;
            case 'shd':
                props.shd = readShading(host, tag);
                break;
            case 'tabs':
                props.tabs = readTabs(r, host);
                break;
            case 'spacing':
                props.spacing = {
                    before: optional(host, tag, 'before', parseTwipsMeasure),
                    after: optional(host, tag, 'after', parseTwipsMeasure),
                    line: optional(host, tag, 'line', parseSignedTwipsMeasure),
                    lineRule: optional(host, tag, 'lineRule', oneOf(['auto', 'exact', 'atLeast'])),
                    beforeAutospacing: optional(host, tag, 'beforeAutospacing', parseOnOff),
                    afterAutospacing: optional(host, tag, 'afterAutospacing', parseOnOff),
                };
                break;
            case 'ind':
                props.ind = readIndentation(host, tag);
                break;
            case 'jc':
                props.jc = required(host, tag, 'val', parseJustification);
                break;
            case 'outlineLvl':
                props.outlineLvl = required(host, tag, 'val', parseDecimalNumber);
                break;
            case 'sectPr':
                props.sectPr = readSectionProperties(r, host);
                break;
            case 'rPr':
                props.rPr = readParagraphRunProperties(r, host);
                break;
            case 'pPrChange':
                if (kind === 'CT_PPrBase') invalid(host, 'Nested <w:pPrChange>');
                props.pPrChange = {
                    ...readTrackChange(host, tag),
                    pPr: readSnapshot(r, host, 'pPr', () => {
                        const { rPr, sectPr, ...base } = readParagraphProperties(
                            r,
                            host,
                            'CT_PPrBase',
                        );
                        return base;
                    }),
                };
                break;
        }
    });
    return props;
}
