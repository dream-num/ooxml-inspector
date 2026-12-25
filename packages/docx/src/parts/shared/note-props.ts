import type { XmlReader } from '@ooxml-inspector/xml';
import { parseDecimalId, parseDecimalNumber } from '../../common/xml-attr.js';
import { NUMBER_FORMATS, type NumberFormat } from './number-format.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    oneOf,
    readEmpty,
    readSequence,
    required,
} from './reader.js';

const ENDNOTE_POSITIONS = ['sectEnd', 'docEnd'] as const;
const FOOTNOTE_POSITIONS = ['pageBottom', 'beneathText', ...ENDNOTE_POSITIONS] as const;
const RESTARTS = ['continuous', 'eachSect', 'eachPage'] as const;

/** ST_FtnPos。脚注位置。 @public */
export type FootnotePosition = (typeof FOOTNOTE_POSITIONS)[number];
/** ST_EdnPos。尾注位置。 @public */
export type EndnotePosition = (typeof ENDNOTE_POSITIONS)[number];
/** ST_RestartNumber。脚注或尾注的编号重启方式。 @public */
export type NoteNumberRestart = (typeof RESTARTS)[number];

interface NoteProperties<Position> {
    readonly pos?: Position;
    readonly numFmt?: NumberFormat;
    /** w:numFmt 上的可选 w:format，保留空串。 */
    readonly format?: string;
    readonly numStart?: number | string;
    readonly numRestart?: NoteNumberRestart;
}

/** 节级 w:footnotePr，不补全文档级设置。 @public */
export type FootnoteProperties = NoteProperties<FootnotePosition>;
/** 节级 w:endnotePr，不补全文档级设置。 @public */
export type EndnoteProperties = NoteProperties<EndnotePosition>;

/** 文档级 w:footnotePr。 @public */
export interface DocumentFootnoteProperties extends FootnoteProperties {
    /** 按顺序保留至多三条特殊脚注引用，未声明时省略。 */
    readonly footnotes?: readonly string[];
}

/** 文档级 w:endnotePr。 @public */
export interface DocumentEndnoteProperties extends EndnoteProperties {
    /** 按顺序保留至多三条特殊尾注引用，未声明时省略。 */
    readonly endnotes?: readonly string[];
}

const ORDER = ['pos', 'numFmt', 'numStart', 'numRestart'];

function readProperties<T extends FootnotePosition>(
    r: XmlReader,
    host: WordHost,
    item: 'footnote' | 'endnote',
    positions: readonly T[],
    scope: 'settings' | 'sectPr',
) {
    const props: Mutable<NoteProperties<T>> = {};
    const refs: string[] = [];
    const parent = `${item}Pr`;
    readSequence(
        r,
        host,
        parent,
        scope === 'settings' ? [...ORDER, item] : ORDER,
        (tag) => {
            switch (tag.name) {
                case 'pos':
                    props.pos = required(host, tag, 'val', oneOf(positions));
                    break;
                case 'numFmt': {
                    props.numFmt = required(host, tag, 'val', oneOf(NUMBER_FORMATS));
                    const format = tag.attr('format', host.ns);
                    if (format !== undefined) props.format = format;
                    break;
                }
                case 'numStart':
                    props.numStart = required(host, tag, 'val', parseDecimalNumber);
                    break;
                case 'numRestart':
                    props.numRestart = required(host, tag, 'val', oneOf(RESTARTS));
                    break;
                case item:
                    if (refs.length >= 3) invalid(host, `Too many <w:${item}> in <w:${parent}>`);
                    if (
                        tag.attrs().some((attr) => attr.namespace === host.ns && attr.name !== 'id')
                    )
                        invalid(host, `Unexpected attribute on <w:${item}> in <w:${parent}>`);
                    refs.push(required(host, tag, 'id', parseDecimalId));
                    break;
            }
            readEmpty(r, host, tag.name);
        },
        { complete: true, repeatable: [item] },
    );
    return { props, refs };
}

export function readFootnoteProperties(
    r: XmlReader,
    host: WordHost,
    scope: 'settings' | 'sectPr',
): DocumentFootnoteProperties {
    const { props, refs } = readProperties(r, host, 'footnote', FOOTNOTE_POSITIONS, scope);
    return refs.length ? { ...props, footnotes: refs } : props;
}

export function readEndnoteProperties(
    r: XmlReader,
    host: WordHost,
    scope: 'settings' | 'sectPr',
): DocumentEndnoteProperties {
    const { props, refs } = readProperties(r, host, 'endnote', ENDNOTE_POSITIONS, scope);
    return refs.length ? { ...props, endnotes: refs } : props;
}
