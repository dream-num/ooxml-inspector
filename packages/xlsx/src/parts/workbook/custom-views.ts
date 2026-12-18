import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { decodeXstring } from '../../common/text.js';
import { readViewChildren, viewAttributes } from '../shared/custom-views.js';
import { type UnknownExtension, readExtLst } from '../shared/ext-lst.js';
import type { WorkbookObjects } from './index.js';

/**
 * 工作簿自定义视图（ECMA-376 Part 1 §18.2.3）。activeSheetId 保留工作表 ID。
 * @public
 */
export interface CustomWorkbookView {
    readonly name: string;
    readonly guid: string;
    readonly autoUpdate: boolean | undefined;
    readonly mergeInterval: number | undefined;
    readonly changesSavedWin: boolean | undefined;
    readonly onlySync: boolean | undefined;
    readonly personalView: boolean | undefined;
    readonly includePrintSettings: boolean | undefined;
    readonly includeHiddenRowCol: boolean | undefined;
    readonly maximized: boolean | undefined;
    readonly minimized: boolean | undefined;
    readonly showHorizontalScroll: boolean | undefined;
    readonly showVerticalScroll: boolean | undefined;
    readonly showSheetTabs: boolean | undefined;
    readonly xWindow: number | undefined;
    readonly yWindow: number | undefined;
    readonly windowWidth: number | undefined;
    readonly windowHeight: number | undefined;
    readonly tabRatio: number | undefined;
    readonly activeSheetId: number;
    readonly showFormulaBar: boolean | undefined;
    readonly showStatusbar: boolean | undefined;
    readonly showComments: 'commNone' | 'commIndicator' | 'commIndAndComment' | undefined;
    readonly showObjects: WorkbookObjects | undefined;
    readonly extLst: readonly UnknownExtension[];
}

export function readCustomWorkbookView(
    r: XmlReader,
    tag: XmlStartTag,
    path: string,
): CustomWorkbookView {
    const a = viewAttributes(tag, path, 'workbook');
    const name = tag.attr('name') ?? a.invalid('name');
    const activeSheetId = a.uint('activeSheetId') ?? a.invalid('activeSheetId');
    let extLst: readonly UnknownExtension[] = [];
    readViewChildren(r, tag, path, 'workbook', ['extLst'], () => {
        extLst = readExtLst(r, (ns) => ns === tag.namespace, 'INVALID_WORKBOOK', path);
    });
    return {
        name: decodeXstring(name),
        guid: a.guid,
        activeSheetId,
        autoUpdate: a.flag('autoUpdate'),
        mergeInterval: a.uint('mergeInterval'),
        changesSavedWin: a.flag('changesSavedWin'),
        onlySync: a.flag('onlySync'),
        personalView: a.flag('personalView'),
        includePrintSettings: a.flag('includePrintSettings'),
        includeHiddenRowCol: a.flag('includeHiddenRowCol'),
        maximized: a.flag('maximized'),
        minimized: a.flag('minimized'),
        showHorizontalScroll: a.flag('showHorizontalScroll'),
        showVerticalScroll: a.flag('showVerticalScroll'),
        showSheetTabs: a.flag('showSheetTabs'),
        xWindow: a.int('xWindow'),
        yWindow: a.int('yWindow'),
        // MS-OI29500 §2.1.566 允许省略窗口尺寸。
        windowWidth: a.uint('windowWidth'),
        windowHeight: a.uint('windowHeight'),
        tabRatio: a.uint('tabRatio'),
        showFormulaBar: a.flag('showFormulaBar'),
        showStatusbar: a.flag('showStatusbar'),
        showComments: a.choice('showComments', ['commNone', 'commIndicator', 'commIndAndComment']),
        showObjects: a.choice('showObjects', ['all', 'placeholders', 'none']),
        extLst,
    };
}
