import type { XmlStartTag } from '@ooxml-inspector/xml';

import { decodeXstring } from '../../common/text.js';
import {
    parseSignedInt,
    parseUnsignedByte,
    parseUnsignedInt,
    parseXmlBoolean,
} from '../../common/xml-attr.js';

import { optional, required } from '../shared/pivot-attributes.js';
function oneOf<const T extends string>(...values: T[]) {
    return (raw: string) => values.find((value) => value === raw);
}

const axis = oneOf('axisRow', 'axisCol', 'axisPage', 'axisValues');
const sort = oneOf('manual', 'ascending', 'descending');
const itemType = oneOf(
    'data',
    'default',
    'sum',
    'countA',
    'avg',
    'max',
    'min',
    'product',
    'count',
    'stdDev',
    'stdDevP',
    'var',
    'varP',
    'grand',
    'blank',
);
const subtotal = oneOf(
    'average',
    'count',
    'countNums',
    'max',
    'min',
    'product',
    'stdDev',
    'stdDevp',
    'sum',
    'var',
    'varp',
);
const showDataAs = oneOf(
    'normal',
    'difference',
    'percent',
    'percentDiff',
    'runTotal',
    'percentOfRow',
    'percentOfCol',
    'percentOfTotal',
    'index',
);

export function readTableAttributes(tag: XmlStartTag, path: string) {
    return {
        grandTotalCaption: optional(tag, path, 'grandTotalCaption', decodeXstring),
        errorCaption: optional(tag, path, 'errorCaption', decodeXstring),
        missingCaption: optional(tag, path, 'missingCaption', decodeXstring),
        pageStyle: optional(tag, path, 'pageStyle', decodeXstring),
        pivotTableStyle: optional(tag, path, 'pivotTableStyle', decodeXstring),
        vacatedStyle: optional(tag, path, 'vacatedStyle', decodeXstring),
        tag: optional(tag, path, 'tag', decodeXstring),
        rowHeaderCaption: optional(tag, path, 'rowHeaderCaption', decodeXstring),
        colHeaderCaption: optional(tag, path, 'colHeaderCaption', decodeXstring),
        dataPosition: optional(tag, path, 'dataPosition', parseUnsignedInt),
        autoFormatId: optional(tag, path, 'autoFormatId', parseUnsignedInt),
        pageWrap: optional(tag, path, 'pageWrap', parseUnsignedInt),
        indent: optional(tag, path, 'indent', parseUnsignedInt),
        chartFormat: optional(tag, path, 'chartFormat', parseUnsignedInt),
        updatedVersion: optional(tag, path, 'updatedVersion', parseUnsignedByte),
        minRefreshableVersion: optional(tag, path, 'minRefreshableVersion', parseUnsignedByte),
        createdVersion: optional(tag, path, 'createdVersion', parseUnsignedByte),
        dataOnRows: optional(tag, path, 'dataOnRows', parseXmlBoolean),
        applyNumberFormats: optional(tag, path, 'applyNumberFormats', parseXmlBoolean),
        applyBorderFormats: optional(tag, path, 'applyBorderFormats', parseXmlBoolean),
        applyFontFormats: optional(tag, path, 'applyFontFormats', parseXmlBoolean),
        applyPatternFormats: optional(tag, path, 'applyPatternFormats', parseXmlBoolean),
        applyAlignmentFormats: optional(tag, path, 'applyAlignmentFormats', parseXmlBoolean),
        applyWidthHeightFormats: optional(tag, path, 'applyWidthHeightFormats', parseXmlBoolean),
        showError: optional(tag, path, 'showError', parseXmlBoolean),
        showMissing: optional(tag, path, 'showMissing', parseXmlBoolean),
        asteriskTotals: optional(tag, path, 'asteriskTotals', parseXmlBoolean),
        showItems: optional(tag, path, 'showItems', parseXmlBoolean),
        editData: optional(tag, path, 'editData', parseXmlBoolean),
        disableFieldList: optional(tag, path, 'disableFieldList', parseXmlBoolean),
        showCalcMbrs: optional(tag, path, 'showCalcMbrs', parseXmlBoolean),
        visualTotals: optional(tag, path, 'visualTotals', parseXmlBoolean),
        showMultipleLabel: optional(tag, path, 'showMultipleLabel', parseXmlBoolean),
        showDataDropDown: optional(tag, path, 'showDataDropDown', parseXmlBoolean),
        showDrill: optional(tag, path, 'showDrill', parseXmlBoolean),
        printDrill: optional(tag, path, 'printDrill', parseXmlBoolean),
        showMemberPropertyTips: optional(tag, path, 'showMemberPropertyTips', parseXmlBoolean),
        showDataTips: optional(tag, path, 'showDataTips', parseXmlBoolean),
        enableWizard: optional(tag, path, 'enableWizard', parseXmlBoolean),
        enableDrill: optional(tag, path, 'enableDrill', parseXmlBoolean),
        enableFieldProperties: optional(tag, path, 'enableFieldProperties', parseXmlBoolean),
        preserveFormatting: optional(tag, path, 'preserveFormatting', parseXmlBoolean),
        useAutoFormatting: optional(tag, path, 'useAutoFormatting', parseXmlBoolean),
        pageOverThenDown: optional(tag, path, 'pageOverThenDown', parseXmlBoolean),
        subtotalHiddenItems: optional(tag, path, 'subtotalHiddenItems', parseXmlBoolean),
        rowGrandTotals: optional(tag, path, 'rowGrandTotals', parseXmlBoolean),
        colGrandTotals: optional(tag, path, 'colGrandTotals', parseXmlBoolean),
        fieldPrintTitles: optional(tag, path, 'fieldPrintTitles', parseXmlBoolean),
        itemPrintTitles: optional(tag, path, 'itemPrintTitles', parseXmlBoolean),
        mergeItem: optional(tag, path, 'mergeItem', parseXmlBoolean),
        showDropZones: optional(tag, path, 'showDropZones', parseXmlBoolean),
        showEmptyRow: optional(tag, path, 'showEmptyRow', parseXmlBoolean),
        showEmptyCol: optional(tag, path, 'showEmptyCol', parseXmlBoolean),
        showHeaders: optional(tag, path, 'showHeaders', parseXmlBoolean),
        compact: optional(tag, path, 'compact', parseXmlBoolean),
        outline: optional(tag, path, 'outline', parseXmlBoolean),
        outlineData: optional(tag, path, 'outlineData', parseXmlBoolean),
        compactData: optional(tag, path, 'compactData', parseXmlBoolean),
        published: optional(tag, path, 'published', parseXmlBoolean),
        gridDropZones: optional(tag, path, 'gridDropZones', parseXmlBoolean),
        immersive: optional(tag, path, 'immersive', parseXmlBoolean),
        multipleFieldFilters: optional(tag, path, 'multipleFieldFilters', parseXmlBoolean),
        fieldListSortAscending: optional(tag, path, 'fieldListSortAscending', parseXmlBoolean),
        mdxSubqueries: optional(tag, path, 'mdxSubqueries', parseXmlBoolean),
        customListSort: optional(tag, path, 'customListSort', parseXmlBoolean),
    };
}

export function readFieldAttributes(tag: XmlStartTag, path: string) {
    return {
        name: optional(tag, path, 'name', decodeXstring),
        subtotalCaption: optional(tag, path, 'subtotalCaption', decodeXstring),
        uniqueMemberProperty: optional(tag, path, 'uniqueMemberProperty', decodeXstring),
        axis: optional(tag, path, 'axis', axis),
        sortType: optional(tag, path, 'sortType', sort),
        numFmtId: optional(tag, path, 'numFmtId', parseUnsignedInt),
        itemPageCount: optional(tag, path, 'itemPageCount', parseUnsignedInt),
        rankBy: optional(tag, path, 'rankBy', parseUnsignedInt),
        dataField: optional(tag, path, 'dataField', parseXmlBoolean),
        showDropDowns: optional(tag, path, 'showDropDowns', parseXmlBoolean),
        hiddenLevel: optional(tag, path, 'hiddenLevel', parseXmlBoolean),
        compact: optional(tag, path, 'compact', parseXmlBoolean),
        allDrilled: optional(tag, path, 'allDrilled', parseXmlBoolean),
        outline: optional(tag, path, 'outline', parseXmlBoolean),
        subtotalTop: optional(tag, path, 'subtotalTop', parseXmlBoolean),
        dragToRow: optional(tag, path, 'dragToRow', parseXmlBoolean),
        dragToCol: optional(tag, path, 'dragToCol', parseXmlBoolean),
        multipleItemSelectionAllowed: optional(
            tag,
            path,
            'multipleItemSelectionAllowed',
            parseXmlBoolean,
        ),
        dragToPage: optional(tag, path, 'dragToPage', parseXmlBoolean),
        dragToData: optional(tag, path, 'dragToData', parseXmlBoolean),
        dragOff: optional(tag, path, 'dragOff', parseXmlBoolean),
        showAll: optional(tag, path, 'showAll', parseXmlBoolean),
        insertBlankRow: optional(tag, path, 'insertBlankRow', parseXmlBoolean),
        serverField: optional(tag, path, 'serverField', parseXmlBoolean),
        insertPageBreak: optional(tag, path, 'insertPageBreak', parseXmlBoolean),
        autoShow: optional(tag, path, 'autoShow', parseXmlBoolean),
        topAutoShow: optional(tag, path, 'topAutoShow', parseXmlBoolean),
        hideNewItems: optional(tag, path, 'hideNewItems', parseXmlBoolean),
        measureFilter: optional(tag, path, 'measureFilter', parseXmlBoolean),
        includeNewItemsInFilter: optional(tag, path, 'includeNewItemsInFilter', parseXmlBoolean),
        dataSourceSort: optional(tag, path, 'dataSourceSort', parseXmlBoolean),
        nonAutoSortDefault: optional(tag, path, 'nonAutoSortDefault', parseXmlBoolean),
        defaultSubtotal: optional(tag, path, 'defaultSubtotal', parseXmlBoolean),
        sumSubtotal: optional(tag, path, 'sumSubtotal', parseXmlBoolean),
        countASubtotal: optional(tag, path, 'countASubtotal', parseXmlBoolean),
        avgSubtotal: optional(tag, path, 'avgSubtotal', parseXmlBoolean),
        maxSubtotal: optional(tag, path, 'maxSubtotal', parseXmlBoolean),
        minSubtotal: optional(tag, path, 'minSubtotal', parseXmlBoolean),
        productSubtotal: optional(tag, path, 'productSubtotal', parseXmlBoolean),
        countSubtotal: optional(tag, path, 'countSubtotal', parseXmlBoolean),
        stdDevSubtotal: optional(tag, path, 'stdDevSubtotal', parseXmlBoolean),
        stdDevPSubtotal: optional(tag, path, 'stdDevPSubtotal', parseXmlBoolean),
        varSubtotal: optional(tag, path, 'varSubtotal', parseXmlBoolean),
        varPSubtotal: optional(tag, path, 'varPSubtotal', parseXmlBoolean),
        showPropCell: optional(tag, path, 'showPropCell', parseXmlBoolean),
        showPropTip: optional(tag, path, 'showPropTip', parseXmlBoolean),
        showPropAsCaption: optional(tag, path, 'showPropAsCaption', parseXmlBoolean),
        defaultAttributeDrillState: optional(
            tag,
            path,
            'defaultAttributeDrillState',
            parseXmlBoolean,
        ),
    };
}

export function readFieldItem(tag: XmlStartTag, path: string) {
    return {
        n: optional(tag, path, 'n', decodeXstring),
        t: optional(tag, path, 't', itemType),
        h: optional(tag, path, 'h', parseXmlBoolean),
        s: optional(tag, path, 's', parseXmlBoolean),
        sd: optional(tag, path, 'sd', parseXmlBoolean),
        f: optional(tag, path, 'f', parseXmlBoolean),
        m: optional(tag, path, 'm', parseXmlBoolean),
        c: optional(tag, path, 'c', parseXmlBoolean),
        d: optional(tag, path, 'd', parseXmlBoolean),
        e: optional(tag, path, 'e', parseXmlBoolean),
        x: optional(tag, path, 'x', parseUnsignedInt),
    };
}

export function readAxisField(tag: XmlStartTag, path: string) {
    return {
        x: required(tag, path, 'x', parseSignedInt),
    };
}

export function readAxisIndex(tag: XmlStartTag, path: string) {
    return { v: optional(tag, path, 'v', parseSignedInt) };
}

export function readAxisItemAttributes(tag: XmlStartTag, path: string) {
    return {
        t: optional(tag, path, 't', itemType),
        r: optional(tag, path, 'r', parseUnsignedInt),
        i: optional(tag, path, 'i', parseUnsignedInt),
    };
}

export function readPageAttributes(tag: XmlStartTag, path: string) {
    return {
        fld: required(tag, path, 'fld', parseSignedInt),
        hier: optional(tag, path, 'hier', parseSignedInt),
        item: optional(tag, path, 'item', parseUnsignedInt),
        name: optional(tag, path, 'name', decodeXstring),
        cap: optional(tag, path, 'cap', decodeXstring),
    };
}

export function readDataAttributes(tag: XmlStartTag, path: string) {
    return {
        name: optional(tag, path, 'name', decodeXstring),
        fld: required(tag, path, 'fld', parseUnsignedInt),
        baseItem: optional(tag, path, 'baseItem', parseUnsignedInt),
        numFmtId: optional(tag, path, 'numFmtId', parseUnsignedInt),
        baseField: optional(tag, path, 'baseField', parseSignedInt),
        subtotal: optional(tag, path, 'subtotal', subtotal),
        showDataAs: optional(tag, path, 'showDataAs', showDataAs),
    };
}

export function readStyle(tag: XmlStartTag, path: string) {
    return {
        name: optional(tag, path, 'name', String),
        showRowHeaders: optional(tag, path, 'showRowHeaders', parseXmlBoolean),
        showColHeaders: optional(tag, path, 'showColHeaders', parseXmlBoolean),
        showRowStripes: optional(tag, path, 'showRowStripes', parseXmlBoolean),
        showColStripes: optional(tag, path, 'showColStripes', parseXmlBoolean),
        showLastColumn: optional(tag, path, 'showLastColumn', parseXmlBoolean),
    };
}
