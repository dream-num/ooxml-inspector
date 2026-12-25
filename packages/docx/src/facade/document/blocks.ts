import {
    DRAWINGML_CHART_EX_NS,
    DRAWINGML_CHART_NS,
    DRAWINGML_CHART_STRICT_NS,
    DRAWINGML_MAIN_NS,
    DRAWINGML_MAIN_STRICT_NS,
} from '@ooxml-inspector/drawingml';
import {
    OFFICE_REL_NS,
    OFFICE_REL_STRICT_NS,
    PIC_NS,
    PIC_STRICT_NS,
    WORD_NS,
    WORD_STRICT_NS,
    WP_NS,
    WP_STRICT_NS,
} from '../../common/namespace.js';
import type { BodyBlock } from '../../parts/shared/block.js';
import type { Paragraph, ParagraphContent } from '../../parts/shared/paragraph.js';
import type { RunContent } from '../../parts/shared/run.js';
import type { Table, TableCell, TableRow } from '../../parts/shared/table.js';

const chartExNamespaces = [
    DRAWINGML_CHART_EX_NS,
    'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex',
];
const transitionalNamespaces = new Set([
    WORD_NS,
    WP_NS,
    DRAWINGML_MAIN_NS,
    PIC_NS,
    DRAWINGML_CHART_NS,
    OFFICE_REL_NS,
    ...chartExNamespaces,
]);
const strictNamespaces = new Set([
    WORD_STRICT_NS,
    WP_STRICT_NS,
    DRAWINGML_MAIN_STRICT_NS,
    PIC_STRICT_NS,
    DRAWINGML_CHART_STRICT_NS,
    OFFICE_REL_STRICT_NS,
    ...chartExNamespaces,
]);

function inlineText(
    content: readonly (ParagraphContent | RunContent)[],
    supported: ReadonlySet<string>,
): string {
    let text = '';
    for (const item of content) {
        switch (item.type) {
            case 'run':
                text += inlineText(item.run.content, supported);
                break;
            case 'hyperlink':
            case 'simpleField':
                text += inlineText(item.content, supported);
                break;
            case 'alternateContent': {
                const { choices, fallback } = item.alternateContent;
                const branch =
                    choices.find(({ requiresNamespaces }) =>
                        requiresNamespaces.every((ns) => supported.has(ns)),
                    ) ?? fallback;
                if (branch) text += inlineText(branch.content, supported);
                break;
            }
            case 'text':
                text += item.text;
                break;
            case 'tab':
                text += '\t';
                break;
            case 'break':
            case 'carriageReturn':
                text += '\n';
                break;
            case 'noBreakHyphen':
                text += '-';
                break;
        }
    }
    return text;
}

/** 正文或单元格内的直属块。 @public */
export type FBodyBlock = FParagraph | FTable;

export function wrapBlocks(blocks: readonly BodyBlock[], strict: boolean): readonly FBodyBlock[] {
    const result: FBodyBlock[] = [];
    for (const block of blocks) {
        if (block.type === 'paragraph') result.push(new FParagraph(block.paragraph, strict));
        else if (block.type === 'table') result.push(new FTable(block.table, strict));
    }
    return result;
}

/** 段落的直接样式标识与行内文本。 @public */
export class FParagraph {
    readonly kind = 'paragraph' as const;
    /** 仅取 pPr.pStyle，不解析默认样式或继承。 */
    readonly styleId: string | undefined;

    /** @internal */
    constructor(
        readonly partModel: Paragraph,
        private readonly strict: boolean,
    ) {
        this.styleId = partModel.pPr?.pStyle;
    }

    /** 展开片段内的生效兼容分支，保留域结果文本，跳过指令、符号、软连字符和绘图。 */
    text(): string {
        return inlineText(
            this.partModel.content,
            this.strict ? strictNamespaces : transitionalNamespaces,
        );
    }
}

/** 表格，按声明保留行与单元格层级。 @public */
export class FTable {
    readonly kind = 'table' as const;
    private cachedRows?: readonly FTableRow[];

    /** @internal */
    constructor(
        readonly partModel: Table,
        private readonly strict: boolean,
    ) {}

    /** 按文档顺序返回直属行。 */
    rows(): readonly FTableRow[] {
        this.cachedRows ??= this.partModel.rows.map((row) => new FTableRow(row, this.strict));
        return this.cachedRows;
    }
}

/** 表格行。 @public */
export class FTableRow {
    private cachedCells?: readonly FTableCell[];

    /** @internal */
    constructor(
        readonly partModel: TableRow,
        private readonly strict: boolean,
    ) {}

    /** 按文档顺序返回直属单元格，不拆分合并单元格。 */
    cells(): readonly FTableCell[] {
        this.cachedCells ??= this.partModel.cells.map((cell) => new FTableCell(cell, this.strict));
        return this.cachedCells;
    }
}

/** 单元格及其直属内容。 @public */
export class FTableCell {
    /** 跨列数省略时为 1，显式声明保留原值，包括超出安全整数范围的字符串。 */
    readonly gridSpan: number | string;
    private cachedBlocks?: readonly FBodyBlock[];

    /** @internal */
    constructor(
        readonly partModel: TableCell,
        private readonly strict: boolean,
    ) {
        this.gridSpan = partModel.tcPr?.gridSpan ?? 1;
    }

    /** 按文档顺序返回直属段落与嵌套表格。 */
    blocks(): readonly FBodyBlock[] {
        this.cachedBlocks ??= wrapBlocks(this.partModel.blocks, this.strict);
        return this.cachedBlocks;
    }

    /** 以换行符连接直属段落文本，跳过嵌套表格。 */
    text(): string {
        return this.blocks()
            .filter((block) => block.kind === 'paragraph')
            .map((p) => p.text())
            .join('\n');
    }
}
