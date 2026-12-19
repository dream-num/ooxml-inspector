import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { parseCellRef } from '../../common/cell-ref.js';
import type { PartParseContext } from '../../common/part-base.js';
import { XlsxError } from '../../errors.js';
import { readViewChildren, viewAttributes } from '../shared/custom-views.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import type { SheetState } from '../workbook/index.js';
import { type AutoFilter, readAutoFilter } from './auto-filter.js';
import { type HeaderFooter, readHeaderFooter } from './header-footer.js';
import { type PageBreaks, readPageBreaks } from './page-breaks.js';
import { type PageMargins, type PageSetup, readPageMargins, readPageSetup } from './page-setup.js';
import { type PrintOptions, readPrintOptions } from './print-options.js';
import {
    type Pane,
    type Selection,
    type SheetViewType,
    readPane,
    readSelection,
} from './sheet-views.js';

/**
 * 工作表自定义视图（ECMA-376 Part 1 §18.3.1.25）。
 * @public
 */
export interface CustomSheetView {
    readonly guid: string;
    readonly scale: number | undefined;
    readonly colorId: number | undefined;
    readonly showPageBreaks: boolean | undefined;
    readonly showFormulas: boolean | undefined;
    readonly showGridLines: boolean | undefined;
    readonly showRowCol: boolean | undefined;
    readonly outlineSymbols: boolean | undefined;
    readonly zeroValues: boolean | undefined;
    readonly fitToPage: boolean | undefined;
    readonly printArea: boolean | undefined;
    readonly filter: boolean | undefined;
    readonly showAutoFilter: boolean | undefined;
    readonly hiddenRows: boolean | undefined;
    readonly hiddenColumns: boolean | undefined;
    readonly state: SheetState | undefined;
    readonly filterUnique: boolean | undefined;
    readonly view: SheetViewType | undefined;
    readonly showRuler: boolean | undefined;
    readonly topLeftCell: string | undefined;
    readonly pane: Pane | undefined;
    readonly selection: Selection | undefined;
    readonly rowBreaks: PageBreaks | undefined;
    readonly colBreaks: PageBreaks | undefined;
    readonly pageMargins: PageMargins | undefined;
    readonly printOptions: PrintOptions | undefined;
    readonly pageSetup: PageSetup | undefined;
    readonly headerFooter: HeaderFooter | undefined;
    readonly autoFilter: AutoFilter | undefined;
    readonly extLst: readonly UnknownExtension[];
}

const childOrder = [
    'pane',
    'selection',
    'rowBreaks',
    'colBreaks',
    'pageMargins',
    'printOptions',
    'pageSetup',
    'headerFooter',
    'autoFilter',
    'extLst',
];

export function readCustomSheetView(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
    ctx?: PartParseContext,
): CustomSheetView {
    const a = viewAttributes(tag, path, 'worksheet');
    const topLeftCell = tag.attr('topLeftCell');
    if (topLeftCell !== undefined && !parseCellRef(topLeftCell)) {
        throw new XlsxError(
            'INVALID_CELL_REF',
            `Invalid topLeftCell on <customSheetView> in ${path}`,
            { path, cellRef: topLeftCell },
        );
    }
    let pane: Pane | undefined;
    let selection: Selection | undefined;
    let rowBreaks: PageBreaks | undefined;
    let colBreaks: PageBreaks | undefined;
    let pageMargins: PageMargins | undefined;
    let printOptions: PrintOptions | undefined;
    let pageSetup: PageSetup | undefined;
    let headerFooter: HeaderFooter | undefined;
    let autoFilter: AutoFilter | undefined;
    let extLst: readonly UnknownExtension[] = [];
    readViewChildren(r, tag, path, 'worksheet', childOrder, (child) => {
        switch (child.name) {
            case 'pane':
                pane = readPane(child, path);
                break;
            case 'selection':
                selection = readSelection(child, path);
                break;
            case 'rowBreaks':
                rowBreaks = readPageBreaks(r, child, path, child.name);
                break;
            case 'colBreaks':
                colBreaks = readPageBreaks(r, child, path, child.name);
                break;
            case 'pageMargins':
                pageMargins = readPageMargins(child, path);
                break;
            case 'printOptions':
                printOptions = readPrintOptions(child, path);
                break;
            case 'pageSetup':
                pageSetup = readPageSetup(child, path);
                break;
            case 'headerFooter':
                headerFooter = readHeaderFooter(r, child, path);
                break;
            case 'autoFilter':
                autoFilter = readAutoFilter(r, child, path, 'INVALID_WORKSHEET', ctx);
                break;
            case 'extLst':
                extLst = readExtLst(r, (ns) => ns === tag.namespace, 'INVALID_WORKSHEET', path);
                break;
        }
    });
    return {
        guid: a.guid,
        scale: a.uint('scale'),
        colorId: a.uint('colorId'),
        showPageBreaks: a.flag('showPageBreaks'),
        showFormulas: a.flag('showFormulas'),
        showGridLines: a.flag('showGridLines'),
        showRowCol: a.flag('showRowCol'),
        outlineSymbols: a.flag('outlineSymbols'),
        zeroValues: a.flag('zeroValues'),
        fitToPage: a.flag('fitToPage'),
        printArea: a.flag('printArea'),
        filter: a.flag('filter'),
        showAutoFilter: a.flag('showAutoFilter'),
        hiddenRows: a.flag('hiddenRows'),
        hiddenColumns: a.flag('hiddenColumns'),
        state: a.state(),
        filterUnique: a.flag('filterUnique'),
        view: a.choice('view', ['normal', 'pageBreakPreview', 'pageLayout']),
        showRuler: a.flag('showRuler'),
        topLeftCell,
        pane,
        selection,
        rowBreaks,
        colBreaks,
        pageMargins,
        printOptions,
        pageSetup,
        headerFooter,
        autoFilter,
        extLst,
    };
}
