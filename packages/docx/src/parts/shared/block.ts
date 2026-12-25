import type { XmlReader } from '@ooxml-inspector/xml';
import type { CommentRangeMarker } from './comment-markup.js';
import { type Paragraph, readParagraph } from './paragraph.js';
import {
    RUN_LEVEL_ELEMENTS,
    type WordHost,
    invalid,
    isAlternateContent,
    isMath,
} from './reader.js';
import {
    type MoveRangeMarker,
    type RunTrackChange,
    readRunLevelMarkup,
} from './run-track-change.js';
import { type SdtBlock, readSdt } from './sdt.js';
import { type SectionProperties, readSectionProperties } from './section-props.js';
import { type TableCellProperties, readTableCellProperties } from './table-props.js';
import { type Table, readTable } from './table.js';

/**
 * 块级容器中的直属段落。
 * @public
 */
export interface ParagraphBlock {
    readonly type: 'paragraph';
    readonly paragraph: Paragraph;
}

/**
 * 块级容器中的直属表格。
 * @public
 */
export interface TableBlock {
    readonly type: 'table';
    readonly table: Table;
}

/**
 * 正文、单元格、页眉页脚、批注、脚注、尾注与文本框共享的块级内容，保留原始嵌套层级。
 * @public
 */
export type BodyBlock =
    | ParagraphBlock
    | TableBlock
    | SdtBlock
    | CommentRangeMarker
    | MoveRangeMarker
    | RunTrackChange;

type StoryContainer = 'hdr' | 'ftr' | 'comment' | 'footnote' | 'endnote' | 'txbxContent';

interface Blocks {
    readonly blocks: readonly BodyBlock[];
}

export function readBlockContainer(
    r: XmlReader,
    host: WordHost,
    parent: 'body',
): Blocks & { readonly sectPr: SectionProperties | undefined };
export function readBlockContainer(
    r: XmlReader,
    host: WordHost,
    parent: 'tc',
    depth: number,
): Blocks & { readonly tcPr: TableCellProperties | undefined };
export function readBlockContainer(
    r: XmlReader,
    host: WordHost,
    parent: 'sdtContent',
    depth: number,
): Blocks;
export function readBlockContainer(r: XmlReader, host: WordHost, parent: StoryContainer): Blocks;
/** 块级 sdtContent 使用 EG_ContentBlockContent，其余宿主使用 EG_BlockLevelElts。 */
export function readBlockContainer(
    r: XmlReader,
    host: WordHost,
    parent: 'body' | 'tc' | 'sdtContent' | StoryContainer,
    depth = host.tableDepth ?? 0,
): Blocks & {
    readonly sectPr?: SectionProperties | undefined;
    readonly tcPr?: TableCellProperties | undefined;
} {
    const blocks: BodyBlock[] = [];
    let sectPr: SectionProperties | undefined;
    let tcPr: TableCellProperties | undefined;
    let hasContent = false;
    let hasAlternateContent = false;
    r.readChildren((tag) => {
        const name = tag.name;
        const math = isMath(host, tag);
        if (tag.namespace !== host.ns && !math) {
            if (isAlternateContent(tag)) hasAlternateContent = true;
            return;
        }
        if (sectPr !== undefined)
            invalid(host, `Unexpected <${math ? 'm' : 'w'}:${name}> after final <w:sectPr>`);
        if (parent === 'body' && name === 'sectPr') {
            sectPr = readSectionProperties(r, host);
            return;
        }
        if (parent === 'tc' && name === 'tcPr') {
            if (tcPr !== undefined || hasContent)
                invalid(host, 'Duplicate or out-of-order <w:tcPr> in <w:tc>');
            tcPr = readTableCellProperties(r, host);
            return;
        }
        hasContent = true;
        if (math || name === 'customXml' || (name === 'altChunk' && parent !== 'sdtContent'))
            return;
        if (name === 'p')
            blocks.push({ type: 'paragraph', paragraph: readParagraph(r, host, tag) });
        else if (name === 'tbl')
            blocks.push({
                type: 'table',
                table: readTable(r, { ...host, tableDepth: depth + 1 }, depth + 1),
            });
        else if (name === 'sdt')
            blocks.push(
                readSdt(
                    r,
                    host,
                    (nested) => readBlockContainer(r, nested, 'sdtContent', depth).blocks,
                ),
            );
        else if (RUN_LEVEL_ELEMENTS.has(name)) {
            const item = readRunLevelMarkup(r, host, tag);
            if (item) blocks.push(item);
        } else invalid(host, `Unexpected <w:${name}> in <w:${parent}>`);
    });
    if (parent === 'tc') {
        if (!hasContent && !hasAlternateContent) invalid(host, 'Missing block content in <w:tc>');
        return { tcPr, blocks };
    }
    return parent === 'body' ? { blocks, sectPr } : { blocks };
}
