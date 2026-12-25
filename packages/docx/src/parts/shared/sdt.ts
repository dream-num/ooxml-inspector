import type { XmlReader, XmlStartTag } from '@ooxml-inspector/xml';
import { W14_NS } from '../../common/namespace.js';
import {
    parseDateTime,
    parseDecimalId,
    parseOnOff,
    parseShortHex,
    parseUnsignedDecimalNumber,
} from '../../common/xml-attr.js';
import type { BodyBlock } from './block.js';
import type { ParagraphContent } from './paragraph.js';
import {
    type Mutable,
    type WordHost,
    invalid,
    oneOf,
    optional,
    readEmpty,
    readOnOff,
    readSequence,
    required,
} from './reader.js';
import { type RunProperties, readRunProperties } from './run-props.js';
import type { Table, TableRow } from './table.js';

/** 映射声明，不执行 XPath 或连接数据项。 @public */
export interface SdtDataBinding {
    readonly prefixMappings: string | undefined;
    readonly xpath: string;
    readonly storeItemID: string | undefined;
}

/** 下拉列表或组合框中的一项。 @public */
export interface SdtListItem {
    readonly displayText: string | undefined;
    readonly value: string | undefined;
}

/** 复选框符号，val 保留四位十六进制。 @public */
export interface SdtCheckboxSymbol {
    readonly font: string | undefined;
    readonly val: string | undefined;
}

const calendars = [
    'gregorian',
    'gregorianUs',
    'gregorianMeFrench',
    'gregorianArabic',
    'hijri',
    'hebrew',
    'taiwan',
    'japan',
    'thai',
    'korea',
    'saka',
    'gregorianXlitEnglish',
    'gregorianXlitFrench',
    'none',
] as const;

/** 日期控件，区分空的格式选项和省略的元素。 @public */
export interface SdtDate {
    readonly type: 'date';
    readonly fullDate: string | undefined;
    readonly dateFormat?: string;
    readonly lid?: string;
    readonly storeMappedDataAs?: { readonly val: 'text' | 'date' | 'dateTime' | undefined };
    readonly calendar?: { readonly val: (typeof calendars)[number] | undefined };
}

/** 文档部件引用或部件库选择。 @public */
export interface SdtDocPart {
    readonly type: 'docPartObj' | 'docPartList';
    readonly docPartGallery?: string;
    readonly docPartCategory?: string;
    readonly docPartUnique?: boolean;
}

/** w14:checkbox，不补默认字体或符号。 @public */
export interface SdtCheckbox {
    readonly type: 'checkbox';
    readonly checked?: boolean | undefined;
    readonly checkedState?: SdtCheckboxSymbol;
    readonly uncheckedState?: SdtCheckboxSymbol;
}

/** 显式声明的控件类型及其参数。 @public */
export type SdtControl =
    | { readonly type: 'richText' | 'picture' | 'group' | 'bibliography' | 'citation' | 'equation' }
    | { readonly type: 'text'; readonly multiLine: boolean | undefined }
    | {
          readonly type: 'dropDownList' | 'comboBox';
          readonly lastValue: string | undefined;
          readonly listItems: readonly SdtListItem[];
      }
    | SdtDate
    | SdtDocPart
    | SdtCheckbox;

/** w:sdtPr 的直接声明。编号保留符号和前导零。 @public */
export interface SdtProperties {
    readonly rPr?: RunProperties;
    readonly alias?: string;
    readonly tag?: string;
    readonly id?: string;
    /** 空锁定元素与放行的非法值均保留 undefined，后者另记诊断。 */
    readonly lock?: 'sdtLocked' | 'contentLocked' | 'sdtContentLocked' | 'unlocked' | undefined;
    readonly placeholder?: { readonly docPart: string };
    readonly temporary?: boolean;
    readonly showingPlcHdr?: boolean;
    readonly dataBinding?: SdtDataBinding;
    readonly label?: string;
    readonly tabIndex?: number | string;
    readonly control?: SdtControl;
}

/** 结束字符的附加属性，允许多组。 @public */
export interface SdtEndProperties {
    readonly rPr: readonly RunProperties[];
}

interface Sdt<T> {
    readonly type: 'sdt';
    readonly sdtPr: SdtProperties | undefined;
    readonly sdtEndPr: SdtEndProperties | undefined;
    /** 省略时为 undefined，显式空内容保留空容器。 */
    readonly sdtContent: T | undefined;
}

/** 块级内容控件。 @public */
export type SdtBlock = Sdt<readonly BodyBlock[]>;
/** 行内内容控件。 @public */
export type SdtRun = Sdt<readonly ParagraphContent[]>;
/** 行级内容控件，index 为直属行与控件合并序列中的零基位置。 @public */
export interface SdtRow extends Sdt<Pick<Table, 'rows' | 'sdtRows'>> {
    readonly index: number;
}
/** 单元格级内容控件，index 为直属单元格与控件合并序列中的零基位置。 @public */
export interface SdtCell extends Sdt<Pick<TableRow, 'cells' | 'sdtCells'>> {
    readonly index: number;
}

const complete = { complete: true };
const lockValue = oneOf(['sdtLocked', 'contentLocked', 'sdtContentLocked', 'unlocked']);

function readDate(r: XmlReader, host: WordHost, tag: XmlStartTag): SdtDate {
    const result: Mutable<SdtDate> = {
        type: 'date',
        fullDate: optional(host, tag, 'fullDate', parseDateTime),
    };
    readSequence(
        r,
        host,
        'date',
        ['dateFormat', 'lid', 'storeMappedDataAs', 'calendar'],
        (child) => {
            switch (child.name) {
                case 'dateFormat':
                case 'lid':
                    result[child.name] = required(host, child, 'val', String);
                    break;
                case 'storeMappedDataAs':
                    result.storeMappedDataAs = {
                        val: optional(host, child, 'val', oneOf(['text', 'date', 'dateTime'])),
                    };
                    break;
                case 'calendar':
                    result.calendar = { val: optional(host, child, 'val', oneOf(calendars)) };
                    break;
            }
            readEmpty(r, host, child.name);
        },
        complete,
    );
    return result;
}

function readCheckbox(r: XmlReader, host: WordHost): SdtCheckbox {
    const result: Mutable<SdtCheckbox> = { type: 'checkbox' };
    const extension = { ...host, ns: W14_NS, isStrict: true };
    readSequence(
        r,
        extension,
        'checkbox',
        ['checked', 'checkedState', 'uncheckedState'],
        (child) => {
            if (child.name === 'checked')
                result.checked = optional(extension, child, 'val', parseOnOff);
            else if (child.name === 'checkedState' || child.name === 'uncheckedState') {
                result[child.name] = {
                    font: child.attr('font', W14_NS),
                    val: optional(extension, child, 'val', parseShortHex),
                };
            }
            readEmpty(r, extension, child.name);
        },
        complete,
    );
    return result;
}

function readControl(r: XmlReader, host: WordHost, tag: XmlStartTag): SdtControl {
    if (tag.namespace === W14_NS) return readCheckbox(r, host);
    const type = tag.name;
    switch (type) {
        case 'date':
            return readDate(r, host, tag);
        case 'dropDownList':
        case 'comboBox': {
            const lastValue = tag.attr('lastValue', host.ns);
            const listItems: SdtListItem[] = [];
            readSequence(
                r,
                host,
                type,
                ['listItem'],
                (child) => {
                    listItems.push({
                        displayText: child.attr('displayText', host.ns),
                        value: child.attr('value', host.ns),
                    });
                    readEmpty(r, host, child.name);
                },
                { complete: true, repeatable: ['listItem'] },
            );
            return { type, lastValue, listItems };
        }
        case 'docPartList':
        case 'docPartObj': {
            const result: Mutable<SdtDocPart> = { type };
            readSequence(
                r,
                host,
                type,
                ['docPartGallery', 'docPartCategory', 'docPartUnique'],
                (child) => {
                    if (child.name === 'docPartGallery' || child.name === 'docPartCategory')
                        result[child.name] = required(host, child, 'val', String);
                    else result.docPartUnique = readOnOff(host, child);
                    readEmpty(r, host, child.name);
                },
                complete,
            );
            return result;
        }
        case 'text': {
            const multiLine = optional(host, tag, 'multiLine', parseOnOff);
            readEmpty(r, host, type);
            return { type, multiLine };
        }
        case 'richText':
        case 'picture':
        case 'group':
        case 'bibliography':
        case 'citation':
        case 'equation':
            readEmpty(r, host, type);
            return { type };
        default:
            invalid(host, `Unexpected <w:${type}> in <w:sdtPr>`);
    }
}

const propertyOrder = [
    'rPr',
    'alias',
    'tag',
    'id',
    'lock',
    'placeholder',
    'temporary',
    'showingPlcHdr',
    'dataBinding',
    'label',
    'tabIndex',
];

function readProperties(r: XmlReader, host: WordHost): SdtProperties {
    const result: Mutable<SdtProperties> = {};
    let last = -1;
    r.readChildren((tag) => {
        const name = tag.name;
        if (tag.namespace !== host.ns && !(tag.namespace === W14_NS && name === 'checkbox')) return;
        const index = propertyOrder.indexOf(name);
        if (result.control || (index >= 0 && index <= last))
            invalid(host, `Duplicate or out-of-order <${name}> in <w:sdtPr>`);
        last = index;
        switch (name) {
            case 'rPr':
                result.rPr = readRunProperties(r, host);
                return;
            case 'alias':
            case 'tag':
                result[name] = required(host, tag, 'val', String);
                break;
            case 'id':
            case 'label':
                result[name] = required(host, tag, 'val', parseDecimalId);
                break;
            case 'tabIndex':
                result.tabIndex = required(host, tag, 'val', parseUnsignedDecimalNumber);
                break;
            case 'lock': {
                const rawValue = tag.attr('val', host.ns);
                result.lock =
                    rawValue === undefined ? undefined : lockValue(rawValue, host.isStrict);
                if (rawValue !== undefined && result.lock === undefined) {
                    if (host.isStrict) invalid(host, 'Invalid w:val on <w:lock>');
                    host.ctx.warn('INVALID_VALUE', 'Invalid w:val on <w:lock>', {
                        element: 'lock',
                        attribute: 'val',
                        rawValue,
                    });
                }
                break;
            }
            case 'placeholder': {
                let docPart: string | undefined;
                readSequence(
                    r,
                    host,
                    name,
                    ['docPart'],
                    (child) => {
                        docPart = required(host, child, 'val', String);
                        readEmpty(r, host, child.name);
                    },
                    complete,
                );
                if (docPart === undefined) invalid(host, 'Missing <w:docPart> in <w:placeholder>');
                result.placeholder = { docPart };
                return;
            }
            case 'temporary':
            case 'showingPlcHdr':
                result[name] = readOnOff(host, tag);
                break;
            case 'dataBinding':
                result.dataBinding = {
                    prefixMappings: tag.attr('prefixMappings', host.ns),
                    xpath: required(host, tag, 'xpath', String),
                    storeItemID: tag.attr('storeItemID', host.ns),
                };
                break;
            default:
                result.control = readControl(r, host, tag);
                return;
        }
        readEmpty(r, host, name);
    });
    return result;
}

/** 四种控件共用同一序列与沿当前路径累计的深度，内容由所在层级读取。 */
export function readSdt<T>(
    r: XmlReader,
    host: WordHost,
    readContent: (nested: WordHost) => T,
): Sdt<T> {
    const sdtDepth = (host.sdtDepth ?? 0) + 1;
    if (sdtDepth > 32) invalid(host, 'Content control nesting exceeds 32 levels');
    let sdtPr: SdtProperties | undefined;
    let sdtEndPr: SdtEndProperties | undefined;
    let sdtContent: T | undefined;
    readSequence(
        r,
        host,
        'sdt',
        ['sdtPr', 'sdtEndPr', 'sdtContent'],
        (tag) => {
            if (tag.name === 'sdtPr') sdtPr = readProperties(r, host);
            else if (tag.name === 'sdtEndPr') {
                const rPr: RunProperties[] = [];
                readSequence(
                    r,
                    host,
                    tag.name,
                    ['rPr'],
                    () => rPr.push(readRunProperties(r, host)),
                    { complete: true, repeatable: ['rPr'] },
                );
                sdtEndPr = { rPr };
            } else sdtContent = readContent({ ...host, sdtDepth });
        },
        complete,
    );
    return { type: 'sdt', sdtPr, sdtEndPr, sdtContent };
}
